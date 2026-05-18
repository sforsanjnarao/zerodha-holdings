# zerodha-holdings

Standalone CLI to log into Zerodha Console, download the holdings XLSX,
parse it, and print a table to your terminal.

> 📖 **First time here?** Read [USER_GUIDE.md](USER_GUIDE.md) — it
> walks through everything from scratch with expected output examples
> at every step. This README is the terse technical reference.

Nothing is read from disk except the script itself. Credentials are
prompted for at runtime and held in memory only for the duration of
the run.

| Script | Driver | Status |
|---|---|---|
| `with_playwright.py` | Python Playwright | **Recommended.** Tested end-to-end. |
| `with_agent_browser_experimental.py` | [`agent-browser`](https://github.com/vercel-labs/agent-browser) Rust CLI | **Experimental.** Login works, download capture is unreliable. See top of file for details. |

## Requirements

- Python **3.9+** (tested on 3.13)
- macOS / Linux / Windows
- A Zerodha account with TOTP-based 2FA enabled

## Setup

```bash
cd zerodha-holdings
python3 -m venv .venv
source .venv/bin/activate              # Windows: .venv\Scripts\activate
pip install -r requirements.txt
playwright install chromium
```

On Linux you may also need:

```bash
playwright install-deps                # requires sudo
```

## Verify the install

Before entering real credentials, run the environment check. This launches
Chromium, reaches the Kite login page, and prints what it found — no
credentials prompted:

```bash
python with_playwright.py --check
```

Expected output:

```
Environment check
  Python:   3.13.x
  Platform: Darwin 23.x.x (arm64)
  ✓ Chromium 130.0.6723.x launched
    → UA will be: Mozilla/5.0 (Macintosh; …) Chrome/130.0.0.0 …
  ✓ Reached https://kite.zerodha.com (title: 'Kite - Zerodha's online trading platform')

Environment OK — ready for a real run.
```

If this fails, the error message tells you what's missing (Chromium not
installed, network blocked, etc.).

## Run

```bash
python with_playwright.py              # interactive, headed
python with_playwright.py --headless   # invisible (more likely to be CF-flagged)
python with_playwright.py --save       # also write raw .xlsx + parsed JSON to ./out/
```

You will be prompted for:

1. **Client ID** — your Zerodha user ID (e.g. `AB1234`).
2. **Password** — masked input (terminal doesn't echo).
3. **TOTP** — pick one:
   - paste your base32 TOTP secret (the long string from the 2FA QR code);
     the script generates the 6-digit code itself, **or**
   - type the live 6-digit code from your authenticator app.

## Output

A pretty table to stdout, sorted by absolute unrealised P&L. Two
sections (Equity + Mutual Funds).

Pass `--save` to also write to `./out/`:

- `zerodha-holdings-<clientId>-<YYYY-MM-DD>.xlsx` — the raw download
- `zerodha-holdings-<clientId>-<YYYY-MM-DD>.json` — the parsed structure

`out/` is gitignored.

## Anti-bot notes

Cloudflare sits in front of `console.zerodha.com` and uses a behavioural
model (mouse / scroll / dwell events) to score session risk. A clean
goto + click with zero interaction in between trips the challenge page
mid-session and the download fails with a redirect to
`/kite/login?next=…`.

The script applies the following sequence to keep behavioural signals
visible:

- User-Agent built at runtime from the actual Chromium version
  Playwright shipped + the host OS (avoids the "hardcoded UA aged into
  a fingerprint" problem)
- `en-IN` locale + `Asia/Kolkata` timezone, viewport 1366×768
- staggered mouse moves with multi-step interpolation so each move
  fires several `mousemove` events
- wheel scroll down ~220 px, partial back up ~110 px
- focus the date input, press `Escape`
- remove the "Gold" and "Silver" filter chips if present
- ~300–500 ms dwell between every action
- credentials and TOTP are typed key-by-key with 80–110 ms delay
  (not pasted in a single `fill()` call)

For an extra layer of evasion, install `playwright-stealth`. The script
auto-detects it:

```bash
pip install playwright-stealth
```

## Troubleshooting

| Symptom | Likely cause | Fix |
|---|---|---|
| `playwright._impl._errors.Error` on launch | Chromium not installed | `playwright install chromium` |
| Linux: `libnss3` or similar missing | System deps not installed | `sudo playwright install-deps` |
| `TOTP input never appeared` | Wrong client id or password | Re-run, re-enter |
| `Login did not progress past TOTP` | Code expired in transit (one-shot mode) or clock skew | Use the seed mode |
| `requires additional verification (challenge page)` | Account flagged for extra checks | Log in once via a real browser to clear it |
| `Did not land on /portfolio/holdings` | Cloudflare challenge | Log in via a real browser, solve the challenge, then re-run |
| `Downloaded file is only N bytes` | The download was an HTML error page | Usually the same CF challenge issue |
| `Holdings XLSX … 'Client ID' label not found` | Zerodha changed the XLSX layout | Open `out/zerodha-debug-*.xlsx` (auto-saved on parse failure) and inspect |
| Account legitimately has no holdings | Not an error, just the truth | — |

## Security

- Credentials are held in process memory only. Nothing is written to disk
  unless you pass `--save` (which writes the XLSX + parsed JSON to
  `./out/`, not credentials).
- Do **not** run `with_*` scripts with `--verbose` and share the output —
  earlier versions echoed every keystroke. The current version masks
  `keyboard type` commands but always inspect any log you share.
- The script never makes network calls to anywhere other than
  `kite.zerodha.com` and `console.zerodha.com`. You can verify by
  grepping for URLs: `grep -rEn 'https?://' *.py`.

## Files

```
zerodha-holdings/
├── README.md
├── requirements.txt
├── .gitignore
├── common.py                              # creds prompt, XLSX parser, table renderer
├── with_playwright.py                     # main variant
└── with_agent_browser_experimental.py     # experimental, see header
```

## Sharing

Plain Python; no external service calls beyond Zerodha itself. Share
the folder freely. To turn it into its own git repo:

```bash
cd zerodha-holdings
git init && git add . && git commit -m "Initial commit"
```

Recipients run setup → `--check` → real run.

## Limitations

- Selectors are hardcoded — if Zerodha renames CSS classes, the script breaks.
- Tested only with retail individual accounts, not partner/HUF accounts.
- Reads `/portfolio/holdings` only — does not pull MTF positions,
  derivatives, currency, or commodities.
- TOTP only — does not handle email or SMS 2FA flows.
