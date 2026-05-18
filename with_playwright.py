"""Standalone Zerodha holdings fetcher — Playwright variant.

Login → /portfolio/holdings → simulate human activity → download XLSX
→ parse → print.

Run:
    python with_playwright.py            # headed, default
    python with_playwright.py --headless # invisible (more likely to be flagged)
    python with_playwright.py --save     # write raw .xlsx + parsed .json to ./out/
    python with_playwright.py --check    # env validation only, no creds prompted
"""
from __future__ import annotations

import argparse
import platform
import sys
from pathlib import Path

from playwright.sync_api import (
    Browser,
    BrowserContext,
    Page,
    TimeoutError as PWTimeout,
    sync_playwright,
)

from common import (
    Credentials,
    HoldingsReport,
    parse_holdings_xlsx,
    prompt_credentials,
    render_report,
    save_artifacts,
    console,
)

KITE_LOGIN_URL = "https://kite.zerodha.com"
CONSOLE_URL = "https://console.zerodha.com"
HOLDINGS_URL = "https://console.zerodha.com/portfolio/holdings"

# Selectors for Kite login + Zerodha Console holdings, locked from the
# DOM as of mid-2026. Keep all selectors in this single dict so a
# Zerodha rename-of-class only touches one spot.
SEL = {
    "USERID": "input#userid, input[name='user_id']",
    "PASSWORD": "input[type='password']",
    "LOGIN_SUBMIT": "button[type='submit']",
    "TOTP": "input[type='tel'], input[type='number'], input#totp, input[label*='totp' i]",
    "HOLDINGS_DATE_INPUT": "input[name='date'].mx-input",
    "HOLDINGS_SUBMIT_ARROW": "form button[type='submit'].btn-blue",
    "HOLDINGS_DOWNLOAD_XLSX": (
        "div.download-holdings-link a[data-balloon*='Download complete results as Excel']"
    ),
}

def _build_user_agent(chromium_version: str) -> str:
    """Synthesize a realistic User-Agent that matches the actual host
    OS + the actual Chromium version Playwright shipped.

    A hardcoded UA ages badly — Chrome 130 looks current today but in 6
    months it'll be a stale fingerprint Cloudflare can flag. Pulling
    `browser.version` at runtime keeps the major-version field accurate
    for the lifetime of the installed Playwright build.
    """
    major = chromium_version.split(".")[0] if chromium_version else "130"
    sys_name = platform.system()
    if sys_name == "Darwin":
        platform_part = "Macintosh; Intel Mac OS X 10_15_7"
    elif sys_name == "Linux":
        platform_part = "X11; Linux x86_64"
    else:  # Windows + fallback
        platform_part = "Windows NT 10.0; Win64; x64"
    return (
        f"Mozilla/5.0 ({platform_part}) AppleWebKit/537.36 "
        f"(KHTML, like Gecko) Chrome/{major}.0.0.0 Safari/537.36"
    )


# ---------------------------------------------------------------------
# Stealth (optional)
# ---------------------------------------------------------------------

def _try_apply_stealth(context: BrowserContext) -> str:
    """Best-effort apply playwright-stealth tweaks. Returns description.

    If playwright-stealth isn't installed, we still proceed — the Cloudflare
    bypass on console.zerodha.com is empirically driven by behavioural
    signals (mouse, scroll, dwell), not the static `navigator.webdriver`
    fingerprint. Stealth is belt-and-suspenders.
    """
    try:
        from playwright_stealth import Stealth  # type: ignore
        Stealth().apply_stealth_sync(context)
        return "playwright-stealth applied"
    except ImportError:
        return "playwright-stealth not installed (skipped; pip install playwright-stealth for extra evasion)"
    except Exception as e:
        return f"playwright-stealth failed ({e}); proceeding without"


# ---------------------------------------------------------------------
# Login
# ---------------------------------------------------------------------

def login_zerodha(browser: Browser, creds: Credentials, headless: bool, user_agent: str) -> tuple[BrowserContext, Page]:
    """Kite login → Console SSO.

    Two-step Zerodha login:
      1. user id + password → click submit
      2. TOTP — Zerodha auto-submits when the 6th digit lands
    Then we navigate to console.zerodha.com to establish the cross-host
    SSO cookies for /portfolio/holdings.
    """
    context = browser.new_context(
        user_agent=user_agent,
        viewport={"width": 1366, "height": 768},
        locale="en-IN",
        timezone_id="Asia/Kolkata",
        # Indian retail accounts overwhelmingly run light-mode at this density.
        device_scale_factor=2,
    )
    stealth_status = _try_apply_stealth(context)
    console.print(f"  [dim]{stealth_status}[/dim]")

    page = context.new_page()
    console.print("[bold]Step 1[/bold] — Kite login")
    page.goto(KITE_LOGIN_URL, wait_until="domcontentloaded", timeout=30_000)

    # Type slowly. The fill() shortcut sets value via JS and fires a single
    # input event — looks identical to a curl-with-cookies request. Human
    # typing fires keydown/keyup per character.
    page.locator(SEL["USERID"]).first.click()
    page.keyboard.type(creds.client_id, delay=90)
    page.locator(SEL["PASSWORD"]).first.click()
    page.keyboard.type(creds.password, delay=110)
    page.wait_for_timeout(400)
    page.locator(SEL["LOGIN_SUBMIT"]).first.click()

    console.print("[bold]Step 2[/bold] — TOTP")
    totp_input = page.wait_for_selector(SEL["TOTP"], timeout=15_000)
    if totp_input is None:
        raise RuntimeError("TOTP input never appeared — likely wrong client id / password")
    code = creds.current_totp()
    # Zerodha auto-submits when the 6th digit lands. Type with realistic
    # delay so the auto-submit isn't tripped on a curl-speed paste.
    totp_input.click()
    page.keyboard.type(code, delay=80)

    try:
        page.wait_for_url(lambda u: "/login" not in u, timeout=15_000)
    except PWTimeout:
        raise RuntimeError(
            "Login did not progress past TOTP — wrong code? Time-skewed clock? "
            "Try again, and if using a one-shot code, type it within 30s."
        )

    current = page.url
    if "/challenge" in current:
        raise RuntimeError(
            "Zerodha requires additional verification (challenge page) — "
            "log in once via a real browser to clear it, then re-run."
        )

    console.print(f"  [dim]logged in → {current}[/dim]")
    console.print("[bold]Step 3[/bold] — Console SSO")
    page.goto(CONSOLE_URL, wait_until="load", timeout=15_000)
    page.wait_for_timeout(1500)
    console_cookies = [c for c in context.cookies() if "console" in c["domain"]]
    if not console_cookies:
        # Fallback: hit the Kite Connect SSO URL directly to seed
        # console.zerodha.com cookies when the plain navigate doesn't.
        page.goto(
            "https://kite.zerodha.com/connect/login?v=3&api_key=console",
            wait_until="load",
            timeout=15_000,
        )
        page.wait_for_timeout(1500)
        console_cookies = [c for c in context.cookies() if "console" in c["domain"]]
    if not console_cookies:
        raise RuntimeError(
            "Could not establish console.zerodha.com session — SSO didn't seed any cookies"
        )
    console.print(f"  [dim]{len(console_cookies)} console cookie(s) established[/dim]")
    return context, page


# ---------------------------------------------------------------------
# Human-activity simulation
# ---------------------------------------------------------------------
# Cloudflare's behavioural model in front of console.zerodha.com scores
# sessions on mouse / keyboard / scroll event volume. A clean goto +
# click with zero interaction in between trips the challenge page and
# the download redirects to /kite/login. The sequence below fires
# enough real events to drop the bot score below the challenge cutoff.

def simulate_human_activity(page: Page) -> None:
    console.print("  [dim]firing CF-friendly behavioural signals…[/dim]")

    # 1. Staggered mouse moves. `steps` matters: each move with steps=N
    #    fires ~N mousemove events along the path, which is what CF's
    #    behavioural model actually measures.
    try:
        page.mouse.move(400, 200, steps=10)
        page.wait_for_timeout(350)
        page.mouse.move(620, 380, steps=12)
        page.wait_for_timeout(400)
        page.mouse.move(300, 500, steps=8)
        page.wait_for_timeout(300)
    except Exception:
        pass

    # 2. Wheel scroll — down then partial back up. Looks like skimming.
    try:
        page.mouse.wheel(0, 220)
        page.wait_for_timeout(500)
        page.mouse.wheel(0, -110)
        page.wait_for_timeout(400)
    except Exception:
        pass

    # 3. Focus the date input + Escape — fires real focus + keypress events.
    date_input = page.locator(SEL["HOLDINGS_DATE_INPUT"]).first
    try:
        if date_input.is_visible(timeout=1000):
            date_input.click(timeout=2000)
            page.wait_for_timeout(400)
            page.keyboard.press("Escape")
            page.wait_for_timeout(300)
    except Exception:
        pass

    # 4. Remove Gold + Silver chips. Done via page.evaluate so we match by
    #    normalized text — vue-tags-input wraps the label in nested spans.
    removed: list[str] = []
    for chip in ("Gold", "Silver"):
        ok = False
        try:
            ok = page.evaluate(
                """(label) => {
                    const candidates = Array.from(document.querySelectorAll(
                        "li.ti-tag, [class*='chip'], [class*='tag'], [class*='pill']"
                    ));
                    for (const c of candidates) {
                        const raw = c.innerText || c.textContent || "";
                        const lbl = raw.replace(/[×✕✖]/g, "").trim();
                        if (lbl !== label) continue;
                        const close =
                            c.querySelector(".ti-icon-close") ||
                            c.querySelector("[class*='close']") ||
                            c.querySelector("[class*='remove']") ||
                            c.querySelector("button") ||
                            c.querySelector("[role='button']") ||
                            c.querySelector("svg") ||
                            c.querySelector("i");
                        if (close instanceof HTMLElement) { close.click(); return true; }
                        c.click(); return true;
                    }
                    return false;
                }""",
                chip,
            )
        except Exception:
            ok = False
        if ok:
            removed.append(chip)
        page.wait_for_timeout(450)
    if removed:
        console.print(f"  [dim]removed chips: {', '.join(removed)}[/dim]")


# ---------------------------------------------------------------------
# Holdings download
# ---------------------------------------------------------------------

def download_holdings_xlsx(page: Page) -> bytes:
    """Navigate to /portfolio/holdings, refresh the table, capture XLSX."""
    console.print("[bold]Step 4[/bold] — Holdings page")
    page.goto(HOLDINGS_URL, wait_until="domcontentloaded", timeout=30_000)

    # Defend against CF redirect / SSO bounce. URL must actually be /portfolio/holdings.
    deadline_ms = 30_000
    waited = 0
    while page.url.rsplit("?", 1)[0].rsplit("#", 1)[0] != HOLDINGS_URL and waited < deadline_ms:
        page.wait_for_timeout(1000)
        waited += 1000
        if waited == 10_000 or waited == 20_000:
            console.print(f"  [yellow]not on holdings yet ({page.url}) — retry goto[/yellow]")
            try:
                page.goto(HOLDINGS_URL, wait_until="domcontentloaded", timeout=20_000)
            except Exception:
                pass
    if page.url.rsplit("?", 1)[0].rsplit("#", 1)[0] != HOLDINGS_URL:
        raise RuntimeError(
            f"Did not land on /portfolio/holdings within 30s (last URL: {page.url}). "
            "Likely CF challenge — solve once in a real browser, then re-run."
        )
    page.wait_for_timeout(1500)

    simulate_human_activity(page)

    # Click the blue arrow → re-submit the form so the table re-renders with
    # our chip changes applied.
    console.print("  [dim]clicking blue arrow to refresh table…[/dim]")
    arrow = page.locator(SEL["HOLDINGS_SUBMIT_ARROW"]).first
    try:
        if arrow.is_visible(timeout=8_000):
            arrow.click(timeout=5_000)
            page.wait_for_timeout(1500)
    except Exception as e:
        console.print(f"  [yellow]arrow click failed ({e}) — proceeding[/yellow]")

    # Race: XLSX link visible OR empty-holdings markers OR timeout
    console.print("  [dim]waiting for XLSX link…[/dim]")
    try:
        verdict = page.wait_for_function(
            """(sel) => {
                const link = document.querySelector(sel);
                if (link) {
                    const rect = link.getBoundingClientRect();
                    const cs = window.getComputedStyle(link);
                    if (rect.width > 0 && rect.height > 0 &&
                        cs.visibility !== 'hidden' && cs.display !== 'none') {
                        return 'xlsx';
                    }
                }
                const body = (document.body && document.body.innerText) || '';
                if (/Report'?s empty|No holdings|transfer your holdings|0\\s+results/i.test(body)) {
                    return 'empty';
                }
                return false;
            }""",
            arg=SEL["HOLDINGS_DOWNLOAD_XLSX"],
            timeout=20_000,
        ).json_value()
    except PWTimeout:
        verdict = "timeout"

    if verdict == "empty":
        raise RuntimeError("Account legitimately has no holdings (empty state)")

    if verdict != "xlsx":
        shot = Path("/tmp") / f"zerodha-holdings-fail-{int(page.url.__hash__())}.png"
        try:
            page.screenshot(path=str(shot), full_page=True)
            console.print(f"  [red]neither XLSX link nor empty marker visible — saved {shot}[/red]")
        except Exception:
            pass
        raise RuntimeError(
            "Holdings page rendered neither the XLSX link nor an empty-state marker — "
            "likely CF challenge or layout regression."
        )

    # Capture the download by clicking the XLSX link.
    console.print("[bold]Step 5[/bold] — Downloading XLSX")
    link = page.locator(SEL["HOLDINGS_DOWNLOAD_XLSX"]).first
    with page.expect_download(timeout=30_000) as dl_info:
        link.click()
    download = dl_info.value
    path = download.path()
    if path is None:
        raise RuntimeError("Download completed but path is None — browser closed too early?")
    data = Path(path).read_bytes()

    # 4 KB floor — genuine holdings XLSX is 15-25 KB. Anything smaller is
    # almost certainly an HTML error page served with an .xlsx
    # Content-Disposition (a Cloudflare challenge response).
    if len(data) < 4 * 1024:
        raise RuntimeError(
            f"Downloaded file is only {len(data)} bytes — likely an HTML error "
            "page served with .xlsx Content-Disposition (Zerodha sometimes does this on CF challenge)"
        )
    console.print(f"  [dim]captured {len(data):,} bytes[/dim]")
    return data


# ---------------------------------------------------------------------
# Entry
# ---------------------------------------------------------------------

def run_check() -> int:
    """Sanity-check the local environment: Python version, Playwright
    install, Chromium launch, network reachability to kite.zerodha.com.

    No credentials are prompted. Safe to share with recipients to verify
    their setup before they enter real creds.
    """
    console.print("[bold]Environment check[/bold]")
    console.print(f"  Python:   {sys.version.split()[0]}")
    console.print(f"  Platform: {platform.system()} {platform.release()} ({platform.machine()})")

    try:
        with sync_playwright() as pw:
            try:
                browser = pw.chromium.launch(headless=True)
            except Exception as e:
                console.print(f"  [red]✗ Chromium launch failed:[/red] {e}")
                console.print(
                    "  [dim]hint: run `playwright install chromium` "
                    "(and on Linux: `playwright install-deps`)[/dim]"
                )
                return 1
            chromium_version = browser.version
            ua = _build_user_agent(chromium_version)
            console.print(f"  [green]✓[/green] Chromium {chromium_version} launched")
            console.print(f"  [dim]  → UA will be: {ua}[/dim]")

            ctx = browser.new_context(user_agent=ua, viewport={"width": 1366, "height": 768})
            page = ctx.new_page()
            try:
                page.goto(KITE_LOGIN_URL, wait_until="domcontentloaded", timeout=15_000)
                title = page.title()
                console.print(f"  [green]✓[/green] Reached {KITE_LOGIN_URL} (title: {title!r})")
            except Exception as e:
                console.print(f"  [red]✗ Network reach failed:[/red] {e}")
                browser.close()
                return 1
            browser.close()
    except Exception as e:
        console.print(f"  [red]✗ Playwright runtime failed:[/red] {e}")
        return 1

    console.print("\n[bold green]Environment OK — ready for a real run.[/bold green]")
    return 0


def main() -> int:
    p = argparse.ArgumentParser(description="Standalone Zerodha holdings fetcher (Playwright)")
    p.add_argument("--headless", action="store_true", help="Run browser headless")
    p.add_argument("--save", action="store_true", help="Save raw .xlsx + parsed JSON to ./out/")
    p.add_argument(
        "--check",
        action="store_true",
        help="Verify Python + Playwright + Chromium + network reachability. Does not prompt for credentials.",
    )
    args = p.parse_args()

    if args.check:
        return run_check()

    creds = prompt_credentials()

    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            headless=args.headless,
            # Don't ship --disable-blink-features=AutomationControlled — that
            # very flag is itself a CDP signal on modern CF. The default
            # Playwright chromium build is fine when paired with the
            # behavioural signals below.
            args=["--disable-features=Translate", "--no-default-browser-check"],
        )
        user_agent = _build_user_agent(browser.version)
        try:
            context, page = login_zerodha(
                browser, creds, headless=args.headless, user_agent=user_agent
            )
            xlsx_bytes = download_holdings_xlsx(page)
        except Exception as e:
            console.print(f"\n[bold red]Failed:[/bold red] {e}")
            return 1
        finally:
            try:
                browser.close()
            except Exception:
                pass

    try:
        report: HoldingsReport = parse_holdings_xlsx(xlsx_bytes)
    except Exception as e:
        # Persist the raw XLSX so the layout can be inspected after a
        # failure. Otherwise the bytes vanish with the process.
        out = Path("out")
        out.mkdir(parents=True, exist_ok=True)
        dump = out / f"zerodha-debug-{int(__import__('time').time())}.xlsx"
        dump.write_bytes(xlsx_bytes)
        console.print(f"\n[bold red]XLSX parse failed:[/bold red] {e}")
        console.print(f"  [dim]raw download saved to {dump} for inspection[/dim]")
        return 2

    render_report(report)
    if args.save:
        save_artifacts(report, xlsx_bytes, Path("out"))
    return 0


if __name__ == "__main__":
    sys.exit(main())
