#!/usr/bin/env python3
"""
multi_bot_mass_ban.py

Mass-ban using multiple bot tokens in parallel. Each bot processes its slice of IDs.

Requirements:
  pip install aiohttp openpyxl

Usage (example):
  python multi_bot_mass_ban.py --file to_ban.xlsx --tokens "token1,token2,token3,token4" --channel @mychannel \
      --per-bot-rps 5 --per-bot-concurrency 8 --retries 4

Notes:
 - File first column (A) used by default.
 - Each token must be added as admin to the channel with ban rights.
 - Start with low --per-bot-rps and increase carefully.
"""

import argparse, asyncio, os, json, csv, hashlib, ssl
from datetime import datetime
from typing import List
import aiohttp
from openpyxl import load_workbook

try:
    import certifi
except ImportError:
    certifi = None

def read_ids_from_xlsx(path: str, column: str = 'A') -> List[int]:
    wb = load_workbook(filename=path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    from openpyxl.utils import column_index_from_string
    idx = column_index_from_string(column)
    ids = []
    for row in ws.iter_rows(min_col=idx, max_col=idx, values_only=True):
        v = row[0]
        if v is None:
            continue
        try:
            uid = int(v)
            if uid > 0:
                ids.append(uid)
        except Exception:
            s = str(v).strip()
            digits = ''.join(ch for ch in s if ch.isdigit())
            if digits:
                try:
                    uid = int(digits)
                    if uid > 0:
                        ids.append(uid)
                except:
                    pass
    return ids

def token_hash(token: str) -> str:
    return hashlib.sha1(token.encode()).hexdigest()[:10]


def build_ssl_context(ca_file: str | None, insecure_no_verify: bool):
    if insecure_no_verify:
        return False
    if ca_file:
        return ssl.create_default_context(cafile=ca_file)
    if certifi is not None:
        return ssl.create_default_context(cafile=certifi.where())
    return ssl.create_default_context()

class TokenBucket:
    def __init__(self, rate: float, capacity: float = None):
        self.rate = float(max(0.01, rate))
        self.capacity = float(capacity if capacity and capacity>0 else self.rate)
        self.tokens = float(self.capacity)
        self.last = asyncio.get_event_loop().time()
        self._lock = asyncio.Lock()

    async def consume(self, amount: float = 1.0):
        async with self._lock:
            while True:
                now = asyncio.get_event_loop().time()
                elapsed = now - self.last
                self.last = now
                self.tokens = min(self.capacity, self.tokens + elapsed * self.rate)
                if self.tokens >= amount:
                    self.tokens -= amount
                    return
                need = (amount - self.tokens) / max(1e-6, self.rate)
                await asyncio.sleep(min(need, 1.0))

    def set_rate(self, new_rate: float):
        self.rate = float(max(0.01, new_rate))
        self.capacity = max(1.0, self.rate)
        self.tokens = min(self.tokens, self.capacity)

class BotWorker:
    def __init__(self, token: str, channel: str, ids: List[int],
                 per_bot_concurrency: int = 8, per_bot_rps: float = 5.0,
                 retries: int = 3, batch_delay: float = 0.0, progress_dir: str = '.',
                 ssl_context=None, insecure_no_verify: bool = False):
        self.token = token
        self.channel = channel
        self.ids = ids
        self.concurrency = max(1, per_bot_concurrency)
        self.semaphore = asyncio.Semaphore(self.concurrency)
        self.retries = retries
        self.batch_delay = batch_delay
        self.bucket = TokenBucket(rate=per_bot_rps, capacity=max(1.0, per_bot_rps))
        self.session = None  
        self.progress_dir = progress_dir
        self.ssl_context = ssl_context
        self.insecure_no_verify = insecure_no_verify
        self.results = {} 
        self.progress_file = os.path.join(progress_dir, f'progress_{token_hash(token)}.json')
        if os.path.exists(self.progress_file):
            try:
                with open(self.progress_file, 'r', encoding='utf-8') as f:
                    st = json.load(f)
                    self.results.update(st.get('results', {}))
                    saved_rate = st.get('rate')
                    if saved_rate:
                        self.bucket.set_rate(saved_rate)
                print(f"[{token_hash(self.token)}] Loaded progress {len(self.results)} entries")
            except Exception as e:
                print(f"[{token_hash(self.token)}] Failed to load progress: {e}")

    def should_skip_user(self, user_id: int) -> bool:
        rec = self.results.get(str(user_id))
        if not rec:
            return False
        return rec.get('status') in {'banned', 'invalid_user'}

    async def save_progress(self):
        tmp = self.progress_file + '.tmp'
        payload = {'ts': datetime.utcnow().isoformat(), 'results': self.results, 'rate': self.bucket.rate}
        with open(tmp, 'w', encoding='utf-8') as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        os.replace(tmp, self.progress_file)

    async def probe_api(self):
        url = f'https://api.telegram.org/bot{self.token}/getMe'
        try:
            async with self.session.get(url, timeout=30) as resp:
                status = resp.status
                text = await resp.text()
        except aiohttp.ClientConnectorCertificateError as e:
            msg = (
                f"[{token_hash(self.token)}] TLS certificate verification failed while connecting to Telegram: {e}. "
                "If your network injects its own certificate, rerun with --insecure-no-verify "
                "or provide the proxy/root CA via --ca-file."
            )
            raise RuntimeError(msg) from e
        except Exception as e:
            raise RuntimeError(
                f"[{token_hash(self.token)}] Failed to reach Telegram API during startup probe: {e!r}"
            ) from e

        if status == 401:
            raise RuntimeError(f"[{token_hash(self.token)}] Telegram rejected the bot token during startup probe.")
        if status >= 400:
            preview = text[:200].replace('\n', ' ')
            raise RuntimeError(
                f"[{token_hash(self.token)}] Telegram API probe failed with HTTP {status}: {preview}"
            )

    async def _ban_api(self, user_id: int) -> dict:
        """
        Perform banChatMember call via Bot API. Return dict with keys:
        ok (bool), status_code, json (parsed), error (text)
        """
        url = f'https://api.telegram.org/bot{self.token}/banChatMember'
        data = {'chat_id': self.channel, 'user_id': user_id}
        try:
            async with self.session.post(url, data=data, timeout=30) as resp:
                status = resp.status
                try:
                    j = await resp.json()
                except Exception:
                    j = None
                text = await resp.text()
                return {'ok': (j.get('ok') if isinstance(j, dict) else False), 'status': status, 'json': j, 'text': text}
        except Exception as e:
            return {'ok': False, 'status': None, 'json': None, 'text': repr(e)}

    async def ban_one(self, user_id: int):
        if self.should_skip_user(user_id):
            return
        async with self.semaphore:
            attempt = 0
            while attempt < self.retries:
                attempt += 1
                await self.bucket.consume(1.0)
                ts = datetime.utcnow().isoformat()
                res = await self._ban_api(user_id)
                if res['ok']:
                    self.results[str(user_id)] = {'status': 'banned', 'attempts': attempt, 'error': None, 'ts': ts}
                    await self.save_progress()
                    if self.batch_delay:
                        await asyncio.sleep(self.batch_delay)
                    self.bucket.set_rate(self.bucket.rate * 1.02 + 0.01)
                    return
                status = res['status']
                j = res['json']
                text = res['text'] or ''
                retry_after = None
                if j and isinstance(j, dict):
                    p = j.get('parameters') or {}
                    retry_after = p.get('retry_after') or j.get('retry_after')
                if status == 429 or (retry_after is not None):
                    try:
                        wait = int(retry_after) if retry_after else 10
                    except:
                        wait = 10
                    wait = max(1, wait) + 2
                    old = self.bucket.rate
                    new_rate = max(0.1, self.bucket.rate * 0.4)
                    self.bucket.set_rate(new_rate)
                    print(f"[{token_hash(self.token)}] 429/FloodWait for uid {user_id}. wait {wait}s. rate {old:.2f}->{new_rate:.2f}")
                    self.results[str(user_id)] = {'status':'floodwait','attempts':attempt,'error':f'FloodWait {wait}s','ts':ts}
                    await self.save_progress()
                    await asyncio.sleep(wait)
                    continue
                if status == 400 and j and isinstance(j, dict):
                    desc = j.get('description','').lower()
                    if 'not enough rights' in desc or 'chat_admin_required' in desc or 'participants' in desc and 'administrator' in desc:
                        print(f"[{token_hash(self.token)}] ChatAdminRequired or permission error: {desc}")
                        self.results[str(user_id)] = {'status':'error','attempts':attempt,'error':desc,'ts':ts}
                        await self.save_progress()
                        raise RuntimeError("ChatAdminRequired or insufficient rights for bot " + token_hash(self.token))
                if status in (400,404) and j and isinstance(j, dict):
                    desc = j.get('description','')
                    if 'user not found' in desc.lower() or 'user id invalid' in desc.lower() or 'user not participant' in desc.lower():
                        self.results[str(user_id)] = {'status':'invalid_user','attempts':attempt,'error':desc,'ts':ts}
                        await self.save_progress()
                        return
                print(f"[{token_hash(self.token)}] RPC error for {user_id}: status={status} text={text[:120]} (attempt {attempt})")
                self.results[str(user_id)] = {'status':'rpc_error','attempts':attempt,'error':text[:200],'ts':ts}
                await self.save_progress()
                await asyncio.sleep(min(5, 1 + attempt))
            self.results[str(user_id)] = {'status':'failed','attempts':self.retries,'error':'max_retries','ts':datetime.utcnow().isoformat()}
            await self.save_progress()

    async def run(self):
        conn = aiohttp.TCPConnector(limit_per_host=100, ssl=self.ssl_context)
        timeout = aiohttp.ClientTimeout(total=60)
        async with aiohttp.ClientSession(connector=conn, timeout=timeout) as session:
            self.session = session
            await self.probe_api()
            to_process = [uid for uid in self.ids if not self.should_skip_user(uid)]
            print(f"[{token_hash(self.token)}] Starting. total={len(self.ids)}, remaining={len(to_process)}, concurrency={self.concurrency}, rate={self.bucket.rate:.2f}")
            tasks = []
            batch = 200
            for i in range(0, len(to_process), batch):
                chunk = to_process[i:i+batch]
                for uid in chunk:
                    tasks.append(asyncio.create_task(self.ban_one(uid)))
                if tasks:
                    await asyncio.gather(*tasks)
                    tasks = []
                await asyncio.sleep(0.02)
            await self.save_progress()
            print(f"[{token_hash(self.token)}] Finished. processed entries: {len(self.results)}")

async def coordinator(file_path: str, tokens: List[str], channel: str,
                      per_bot_rps: float, per_bot_concurrency: int, retries: int,
                      batch_delay: float, out_csv: str, progress_dir: str,
                      ca_file: str | None, insecure_no_verify: bool):
    ids = read_ids_from_xlsx(file_path, column='A')
    if not ids:
        print("No IDs found in file.")
        return
    ssl_context = build_ssl_context(ca_file, insecure_no_verify)
    n = len(tokens)
    slices = []
    base = len(ids) // n
    rem = len(ids) % n
    start = 0
    for i in range(n):
        length = base + (1 if i < rem else 0)
        sl = ids[start:start+length]
        slices.append(sl)
        start += length

    workers = []
    for tok, sl in zip(tokens, slices):
        w = BotWorker(
            tok.strip(), channel, sl, per_bot_concurrency, per_bot_rps, retries,
            batch_delay, progress_dir, ssl_context, insecure_no_verify
        )
        workers.append(w)

    await asyncio.gather(*(w.run() for w in workers))

    print("Aggregating results...")
    combined = {}
    for w in workers:
        for uid, rec in w.results.items():
            combined[uid] = rec
    with open(out_csv, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        writer.writerow(['id','status','attempts','error','ts','token_hash'])
        for uid in ids:
            rec = combined.get(str(uid), {})
            token_h = None
            for w in workers:
                if str(uid) in w.results:
                    token_h = token_hash(w.token)
                    break
            writer.writerow([uid, rec.get('status','not_processed'), rec.get('attempts',''), rec.get('error',''), rec.get('ts',''), token_h])
    print("Results saved to", out_csv)

def parse_args():
    p = argparse.ArgumentParser(description='Multi-bot mass ban from xlsx, split across tokens.')
    p.add_argument('--file', required=True)
    p.add_argument('--tokens', required=True, help='Comma-separated bot tokens (quote as single arg)')
    p.add_argument('--channel', required=True, help='@channel or numeric id (e.g. -100123456...)')
    p.add_argument('--per-bot-rps', type=float, default=5.0)
    p.add_argument('--per-bot-concurrency', type=int, default=8)
    p.add_argument('--retries', type=int, default=3)
    p.add_argument('--batch-delay', type=float, default=0.0)
    p.add_argument('--out', default='multi_ban_results.csv')
    p.add_argument('--progress-dir', default='.')
    p.add_argument('--ca-file', default=None, help='Custom PEM bundle for TLS verification')
    p.add_argument('--insecure-no-verify', action='store_true', help='Disable TLS certificate verification')
    return p.parse_args()

if __name__ == '__main__':
    args = parse_args()
    tokens = [t.strip() for t in args.tokens.split(',') if t.strip()]
    if not tokens:
        print("No tokens provided.")
        raise SystemExit(1)
    print(f"Starting multi-bot ban with {len(tokens)} tokens. Make sure each bot is admin in the channel with ban rights.")
    asyncio.run(
        coordinator(
            args.file, tokens, args.channel, args.per_bot_rps, args.per_bot_concurrency,
            args.retries, args.batch_delay, args.out, args.progress_dir,
            args.ca_file, args.insecure_no_verify
        )
    )
