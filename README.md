# Telegram Cleaner

`multi_bot_mass_ban.py` mass-bans Telegram users from an Excel file by splitting the workload across multiple bot tokens.

## Requirements

- Python 3.11+
- Bots must already be admins in the target channel/chat with ban rights
- Packages:

```powershell
pip install aiohttp openpyxl certifi
```

`certifi` is recommended because some Windows setups fail TLS validation against `api.telegram.org` when traffic goes through a proxy or antivirus certificate injector.

## Input File

- The script reads the first worksheet
- Column `A` is used by default
- Every valid positive integer in that column is treated as a Telegram user ID

## Basic Usage

```powershell
python multi_bot_mass_ban.py --file to_ban.xlsx --tokens "token1,token2,token3" --channel "@mychannel"
```

## Recommended Usage

```powershell
python multi_bot_mass_ban.py ^
  --file to_ban.xlsx ^
  --tokens "token1,token2,token3,token4" ^
  --channel "@mychannel" ^
  --per-bot-rps 10 ^
  --per-bot-concurrency 6 ^
  --retries 3 ^
  --batch-delay 0.05
```

## TLS / Certificate Problems

If you see errors like:

```text
ClientConnectorCertificateError
CERTIFICATE_VERIFY_FAILED
self-signed certificate in certificate chain
```

your local network is likely inserting its own certificate. Use one of these options:

1. Preferred: provide your local root/proxy CA bundle in PEM format

```powershell
python multi_bot_mass_ban.py ... --ca-file path\to\root-ca.pem
```

2. Fallback: disable TLS verification

```powershell
python multi_bot_mass_ban.py ... --insecure-no-verify
```

`--insecure-no-verify` should only be used if you understand the tradeoff and cannot provide the correct CA bundle.

## Resume Behavior

The script writes per-bot progress files:

- `progress_<token_hash>.json`

On restart:

- `banned` and `invalid_user` entries are skipped
- `rpc_error`, `failed`, and `floodwait` entries are retried

## Output

- `multi_ban_results.csv` aggregated results
- `progress_<token_hash>.json` per-bot progress state

## Arguments

- `--file` path to `.xlsx`
- `--tokens` comma-separated bot tokens
- `--channel` `@channel` or numeric chat ID
- `--per-bot-rps` requests per second per bot
- `--per-bot-concurrency` concurrent requests per bot
- `--retries` retries per user
- `--batch-delay` optional sleep after successful ban
- `--out` output CSV path
- `--progress-dir` directory for progress JSON files
- `--ca-file` custom PEM bundle for TLS verification
- `--insecure-no-verify` disable TLS verification

## Notes

- The script performs a startup probe against Telegram before processing IDs
- If a token is invalid, the script fails fast instead of producing per-user RPC noise
- Start with conservative rate limits and scale carefully
