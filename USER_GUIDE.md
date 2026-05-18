# How to run zerodha-holdings

## What you need

- Python 3.9+ ([download](https://www.python.org/downloads/) if you don't have it)
- A Zerodha account with TOTP 2FA (Google Authenticator / Authy / 1Password style)

## One-time setup

```bash
cd zerodha-holdings
python3 -m venv .venv
source .venv/bin/activate           # Windows: .venv\Scripts\activate
pip install -r requirements.txt
playwright install chromium
```

Verify it works (no credentials needed):

```bash
python with_playwright.py --check
```

You should see `Environment OK — ready for a real run.`

## Every-day run

```bash
source .venv/bin/activate           # if not already active
python with_playwright.py
```

You'll be asked three things:

1. **Client ID** — e.g. `AB1234`
2. **Password** — won't show as you type (normal)
3. **TOTP** — either:
   - paste your 2FA seed (the long string from setup), or
   - type the live 6-digit code

A browser pops up, logs you in, downloads holdings, closes. Your
table prints in the terminal.

## Save the data

```bash
python with_playwright.py --save
```

Writes raw `.xlsx` + parsed `.json` to `./out/`.

## Common errors

| Error | Fix |
|---|---|
| `command not found: python3` | Install Python from python.org |
| `No module named playwright` | Forgot to run `source .venv/bin/activate` |
| `Chromium launch failed` | Run `playwright install chromium`. On Linux also `sudo playwright install-deps` |
| `TOTP input never appeared` | Wrong Client ID or password |
| `Login did not progress past TOTP` | Code expired — use the seed option (faster) |
| `requires additional verification` | Log into Console manually in a regular browser once, then re-run |
| `Did not land on /portfolio/holdings` | Cloudflare challenge — same fix as above |

## Other flags

```bash
python with_playwright.py --headless    # invisible browser (more likely to be flagged)
python with_playwright.py --check       # validate environment, no creds
```

That's it. Ignore `with_agent_browser_experimental.py` — it doesn't
work reliably.
