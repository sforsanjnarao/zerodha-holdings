"""Standalone Zerodha holdings fetcher — agent-browser variant.

⚠️ EXPERIMENTAL — DOWNLOAD CAPTURE IS UNRELIABLE ⚠️

Drives the Rust `agent-browser` CLI (https://github.com/vercel-labs/agent-browser)
which spawns Chrome for Testing under the hood.

Known limitation:
    agent-browser's CLI does not expose a first-class download primitive
    (like Playwright's `page.expect_download()`). We work around this by
    clicking the link and scanning the filesystem for new .xlsx files.
    This fails when Chrome for Testing's automation profile silently
    suppresses downloads or saves them to an internal path our scan
    doesn't cover.

    For reliable download capture, use `with_playwright.py` instead.

This script is kept around as:
    - a demo of driving a non-Playwright browser tool
    - a starting point if someone wants to add CDP-level download
      capture (~100 lines of websocket-client code to call
      `Browser.setDownloadBehavior` over the Chrome DevTools Protocol)

Login + navigation work correctly; only the final download capture is
the sticky part.

Run:
    python with_agent_browser_experimental.py
    python with_agent_browser_experimental.py --save
    python with_agent_browser_experimental.py --verbose
"""
from __future__ import annotations

import argparse
import shlex
import shutil
import subprocess
import sys
import textwrap
import time
from pathlib import Path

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

SEL = {
    "USERID": "input#userid",
    "PASSWORD": "input[type='password']",
    "LOGIN_SUBMIT": "button[type='submit']",
    "TOTP": "input[type='number'], input[type='tel'], input#totp",
    "HOLDINGS_DATE_INPUT": "input[name='date'].mx-input",
    "HOLDINGS_SUBMIT_ARROW": "form button[type='submit'].btn-blue",
    "HOLDINGS_DOWNLOAD_XLSX": (
        "div.download-holdings-link a[data-balloon*='Download complete results as Excel']"
    ),
}


# ---------------------------------------------------------------------
# agent-browser shell wrapper
# ---------------------------------------------------------------------

class AgentBrowser:
    """Thin wrapper around the `agent-browser` CLI.

    Each method shells out; the CLI maintains its own daemon-backed session
    between calls, so this stays cheap.
    """

    def __init__(self, verbose: bool = False) -> None:
        bin_path = shutil.which("agent-browser")
        if not bin_path:
            console.print(
                "[bold red]agent-browser not found on PATH.[/bold red]\n"
                "Install with: [cyan]npm install -g agent-browser && agent-browser install[/cyan]"
            )
            sys.exit(127)
        self.bin = bin_path
        self.verbose = verbose

    def _run(self, args: list[str], stdin: str | None = None, timeout: int = 60) -> str:
        cmd = [self.bin, *args]
        if self.verbose:
            # Mask single-character "keyboard type X" invocations so
            # passwords and TOTP codes don't leak to the terminal.
            if len(args) >= 3 and args[0] == "keyboard" and args[1] == "type":
                disp = [self.bin, "keyboard", "type", "*"]
            else:
                disp = cmd
            # Escape literal "[" so rich doesn't treat attribute
            # selectors like [data-balloon='...'] as markup tags.
            shown = " ".join(shlex.quote(a) for a in disp).replace("[", r"\[")
            console.print(f"  [dim]$ {shown}[/dim]", markup=True)
        try:
            res = subprocess.run(
                cmd,
                input=stdin,
                capture_output=True,
                text=True,
                timeout=timeout,
            )
        except subprocess.TimeoutExpired:
            raise RuntimeError(f"agent-browser timeout: {' '.join(cmd)}")
        if res.returncode != 0:
            raise RuntimeError(
                f"agent-browser failed (exit {res.returncode}): "
                f"{' '.join(cmd)}\nstderr: {res.stderr.strip()}"
            )
        return res.stdout.strip()

    # --- High-level helpers ------------------------------------------------

    def open(self, url: str) -> None:
        self._run(["open", url])

    def goto(self, url: str) -> None:
        # Same effect as `open` but explicitly navigates in the current session
        self._run(["open", url])

    def fill(self, selector: str, value: str) -> None:
        self._run(["fill", selector, value])

    def type_at(self, text: str, delay_ms: int = 80) -> None:
        """Type at current focus with realistic per-key delay."""
        # agent-browser's keyboard type doesn't expose a delay flag, so we
        # send one char at a time with a sleep between.
        for ch in text:
            self._run(["keyboard", "type", ch])
            time.sleep(delay_ms / 1000.0)

    def click(self, selector: str) -> None:
        self._run(["click", selector])

    def focus(self, selector: str) -> None:
        self._run(["focus", selector])

    def press(self, key: str) -> None:
        self._run(["press", key])

    def mouse_move(self, x: int, y: int) -> None:
        self._run(["mouse", "move", str(x), str(y)])

    def mouse_wheel(self, dy: int) -> None:
        self._run(["mouse", "wheel", str(dy)])

    def wait_ms(self, ms: int) -> None:
        self._run(["wait", str(ms)])

    def wait_for_selector(self, selector: str, timeout_ms: int = 15_000) -> None:
        # agent-browser `wait <selector>` waits for visibility
        self._run(["wait", selector], timeout=timeout_ms // 1000 + 5)

    def wait_for_fn(self, js_expr: str, timeout_ms: int = 15_000) -> None:
        self._run(
            ["wait", "--fn", js_expr],
            timeout=timeout_ms // 1000 + 5,
        )

    def wait_for_no_login(self, timeout_ms: int = 15_000) -> str:
        """Wait until URL is no longer a /login page.

        Tolerates the case where login already completed before this was
        called (which happens with the agent-browser CLI because each
        subprocess takes 100-300ms and Zerodha auto-submits on the 6th
        TOTP digit — so by the time we read the URL it may already be
        on /dashboard).
        """
        deadline = time.time() + timeout_ms / 1000.0
        last = ""
        while time.time() < deadline:
            last = self.get_url()
            if last and "about:blank" not in last and "/login" not in last:
                return last
            time.sleep(0.5)
        raise RuntimeError(
            f"URL still on /login after {timeout_ms}ms (last: {last!r})"
        )

    def get_url(self) -> str:
        return self._run(["get", "url"])

    def is_visible(self, selector: str) -> bool:
        try:
            out = self._run(["is", "visible", selector])
        except RuntimeError:
            return False
        return out.lower().strip() in ("true", "1", "yes")

    def eval_js(self, js: str, timeout: int = 30) -> str:
        """Run JS and return stdout. Pipe via stdin so long expressions work."""
        return self._run(["eval", "--stdin"], stdin=js, timeout=timeout)

    def close(self) -> None:
        try:
            self._run(["close"])
        except Exception:
            pass


# ---------------------------------------------------------------------
# Flow
# ---------------------------------------------------------------------

def login(ab: AgentBrowser, creds: Credentials) -> None:
    console.print("[bold]Step 1[/bold] — Kite login")
    ab.open(KITE_LOGIN_URL)
    ab.wait_for_selector(SEL["USERID"], timeout_ms=15_000)

    ab.focus(SEL["USERID"])
    ab.type_at(creds.client_id, delay_ms=90)
    ab.focus(SEL["PASSWORD"])
    ab.type_at(creds.password, delay_ms=110)
    ab.wait_ms(400)
    ab.click(SEL["LOGIN_SUBMIT"])

    console.print("[bold]Step 2[/bold] — TOTP")
    ab.wait_for_selector(SEL["TOTP"], timeout_ms=15_000)
    code = creds.current_totp()
    ab.focus(SEL["TOTP"])
    ab.type_at(code, delay_ms=80)

    # Zerodha auto-submits when the 6th digit lands. Wait for the URL to
    # leave /login — works whether the redirect already happened (CLI
    # latency) or is still in flight.
    url = ab.wait_for_no_login(timeout_ms=15_000)
    if "/challenge" in url:
        raise RuntimeError(
            "Zerodha requires additional verification (challenge page). "
            "Log in once via a real browser to clear it, then re-run."
        )

    console.print("[bold]Step 3[/bold] — Console SSO")
    ab.open(CONSOLE_URL)
    ab.wait_ms(1500)


def simulate_human_activity(ab: AgentBrowser) -> None:
    """Mouse moves, scroll, focus + Escape, chip removal.

    Cloudflare scores sessions by mouse/keyboard/scroll event volume.
    A clean goto + click trips the challenge page; this sequence keeps
    the bot-score below the cutoff.
    """
    console.print("  [dim]firing CF-friendly behavioural signals…[/dim]")
    # agent-browser doesn't take a `steps` count on mouse move; the daemon
    # interpolates the path itself. We still issue three moves so the
    # cumulative event count matches the Playwright variant.
    for (x, y) in ((400, 200), (620, 380), (300, 500)):
        try:
            ab.mouse_move(x, y)
        except Exception:
            pass
        ab.wait_ms(350)

    try:
        ab.mouse_wheel(220)
        ab.wait_ms(500)
        ab.mouse_wheel(-110)
        ab.wait_ms(400)
    except Exception:
        pass

    if ab.is_visible(SEL["HOLDINGS_DATE_INPUT"]):
        ab.click(SEL["HOLDINGS_DATE_INPUT"])
        ab.wait_ms(400)
        ab.press("Escape")
        ab.wait_ms(300)

    # Chip removal — single eval that walks the chip DOM and clicks the
    # close icon for "Gold" then "Silver" if present.
    chip_js = textwrap.dedent("""
        (function() {
            const labels = ['Gold', 'Silver'];
            const removed = [];
            for (const label of labels) {
                const candidates = Array.from(document.querySelectorAll(
                    "li.ti-tag, [class*='chip'], [class*='tag'], [class*='pill']"
                ));
                for (const c of candidates) {
                    const raw = c.innerText || c.textContent || '';
                    const lbl = raw.replace(/[×✕✖]/g, '').trim();
                    if (lbl !== label) continue;
                    const close =
                        c.querySelector('.ti-icon-close') ||
                        c.querySelector("[class*='close']") ||
                        c.querySelector("[class*='remove']") ||
                        c.querySelector('button') ||
                        c.querySelector("[role='button']") ||
                        c.querySelector('svg') ||
                        c.querySelector('i');
                    if (close instanceof HTMLElement) { close.click(); removed.push(label); break; }
                }
            }
            return removed.join(',');
        })()
    """)
    try:
        out = ab.eval_js(chip_js)
        if out:
            console.print(f"  [dim]removed chips: {out}[/dim]")
    except Exception:
        pass
    ab.wait_ms(450)


def _default_downloads_dir() -> Path:
    """Best-effort guess at where Chrome for Testing writes downloads.

    Chrome inherits the OS default ($HOME/Downloads on macOS / Linux,
    %USERPROFILE%\\Downloads on Windows) unless overridden in the
    profile. agent-browser sometimes uses an isolated profile that
    overrides this — see `_search_dirs_for_recent_xlsx` for fallback.
    """
    return Path.home() / "Downloads"


def _candidate_dirs() -> list[Path]:
    """Locations to scan for the downloaded XLSX when the configured
    downloads dir comes up empty. Order matters — first hit wins.
    """
    home = Path.home()
    return [
        home / "Downloads",
        Path.cwd(),
        home / "Desktop",
        home / "Documents",
        Path("/tmp"),
        # Chrome for Testing profile locations (where the OS-default
        # downloads dir might be overridden by an automation profile)
        home / "Library" / "Application Support" / "Google"
        / "Chrome for Testing" / "Default" / "Downloads",
        home / ".cache" / "agent-browser",
        home / "Library" / "Caches" / "agent-browser",
    ]


def _scan_for_recent_xlsx(since_ts: float, exclude: set[str]) -> list[Path]:
    """Find any .xlsx file modified after `since_ts` in common locations.

    Only scans the top level of each dir to keep this fast — recursive
    walks of /tmp or home can take seconds.
    """
    found: list[Path] = []
    for d in _candidate_dirs():
        if not d.is_dir():
            continue
        try:
            for p in d.glob("*.xlsx"):
                try:
                    if p.stat().st_mtime > since_ts and p.name not in exclude:
                        found.append(p)
                except OSError:
                    continue
        except (PermissionError, OSError):
            continue
    return sorted(found, key=lambda p: p.stat().st_mtime, reverse=True)


def download_holdings_via_click(ab: AgentBrowser, downloads_dir: Path) -> bytes:
    """Navigate, simulate activity, click the XLSX link, read the file
    from the browser's downloads directory.

    Watch-the-Downloads-folder strategy because:
      - JavaScript `fetch(link.href)` runs without the right Sec-Fetch /
        Referer headers and gets redirected to the Zerodha login page
        (we tried; it returns 6.8 KB of login HTML, not the XLSX)
      - agent-browser CLI has no `expect_download` primitive like
        Playwright does
    A real `<a>` click triggers a proper browser navigation which Chrome
    handles as a file download.
    """
    console.print("[bold]Step 4[/bold] — Holdings page")
    ab.open(HOLDINGS_URL)
    ab.wait_ms(1500)

    deadline = time.time() + 30
    while time.time() < deadline:
        url = ab.get_url()
        path = url.split("?", 1)[0].split("#", 1)[0]
        if path == HOLDINGS_URL:
            break
        time.sleep(1.0)
    else:
        raise RuntimeError(
            f"Did not land on /portfolio/holdings within 30s (last URL: {ab.get_url()}). "
            "Likely CF challenge — solve once in a real browser first."
        )

    simulate_human_activity(ab)

    console.print("  [dim]clicking blue arrow…[/dim]")
    if ab.is_visible(SEL["HOLDINGS_SUBMIT_ARROW"]):
        ab.click(SEL["HOLDINGS_SUBMIT_ARROW"])
        ab.wait_ms(1500)

    console.print("  [dim]waiting for XLSX link…[/dim]")
    wait_js = (
        "(() => { "
        f"const l = document.querySelector(\"{SEL['HOLDINGS_DOWNLOAD_XLSX']}\"); "
        "if (!l) return false; "
        "const r = l.getBoundingClientRect(); "
        "const cs = window.getComputedStyle(l); "
        "return r.width > 0 && r.height > 0 && cs.visibility !== 'hidden' && cs.display !== 'none'; "
        "})()"
    )
    try:
        ab.wait_for_fn(wait_js, timeout_ms=20_000)
    except Exception:
        empty_check = (
            "/Report'?s empty|No holdings|transfer your holdings|0\\s+results/i"
            ".test(document.body.innerText || '')"
        )
        try:
            r = ab.eval_js(f"({empty_check}) ? 'empty' : 'unknown'")
        except Exception:
            r = "unknown"
        if "empty" in r:
            raise RuntimeError("Account legitimately has no holdings (empty state)")
        raise RuntimeError(
            "XLSX link did not appear within 20s — likely CF challenge or layout regression"
        )

    console.print(f"[bold]Step 5[/bold] — clicking link, watching for download")

    # Snapshot existing files so we only consider new arrivals. Track
    # mtimes too — Chrome may overwrite an existing file (same name,
    # new mtime), in which case the name-set check alone would miss it.
    existing_mtimes: dict[Path, float] = {}
    for d in _candidate_dirs():
        if d.is_dir():
            try:
                for p in d.glob("*.xlsx"):
                    try:
                        existing_mtimes[p] = p.stat().st_mtime
                    except OSError:
                        continue
            except (PermissionError, OSError):
                pass

    click_ts = time.time()

    # Try the DOM-level click first. `element.click()` via eval calls the
    # element's click() method, which for an <a> with href triggers a
    # real navigation. Some Chrome builds reject CDP-dispatched clicks
    # for downloads (isTrusted=false), so this is more reliable.
    click_js = (
        f"(() => {{ const l = document.querySelector(\"{SEL['HOLDINGS_DOWNLOAD_XLSX']}\");"
        " if (l) { l.click(); return 'clicked'; } return 'not found'; })()"
    )
    click_result = ab.eval_js(click_js)
    console.print(f"  [dim]click via eval: {click_result}[/dim]")

    # Also fire the CDP-level click as a belt-and-suspenders. One of
    # these two paths normally works.
    try:
        ab.click(SEL["HOLDINGS_DOWNLOAD_XLSX"])
    except Exception:
        pass

    def _find_new_xlsx() -> Path | None:
        """Return any *.xlsx with mtime > click_ts that's either new or
        has been overwritten since we snapshotted."""
        candidates: list[Path] = []
        for d in _candidate_dirs():
            if not d.is_dir():
                continue
            try:
                for p in d.glob("*.xlsx"):
                    try:
                        m = p.stat().st_mtime
                    except OSError:
                        continue
                    # New file, OR existing file that's been overwritten
                    if m > click_ts and m > existing_mtimes.get(p, 0):
                        # Skip .crdownload-in-progress
                        if not (p.parent / f"{p.name}.crdownload").exists():
                            candidates.append(p)
            except (PermissionError, OSError):
                continue
        if not candidates:
            return None
        # Prefer "holdings" in name; else newest
        holdings = [p for p in candidates if "holdings" in p.name.lower()]
        pool = holdings or candidates
        return max(pool, key=lambda p: p.stat().st_mtime)

    new_path: Path | None = None
    deadline = time.time() + 30
    scanned_other_dirs_msg = False
    while time.time() < deadline and new_path is None:
        new_path = _find_new_xlsx()
        if new_path is None and time.time() - click_ts > 10 and not scanned_other_dirs_msg:
            console.print(
                f"  [yellow]still nothing in {downloads_dir} — scanning other locations…[/yellow]"
            )
            scanned_other_dirs_msg = True
        time.sleep(0.5)

    if new_path is not None and new_path.parent != downloads_dir:
        console.print(
            f"  [green]found at:[/green] {new_path}\n"
            f"  [dim]next time pass --downloads-dir '{new_path.parent}' to skip the scan[/dim]"
        )

    if new_path is None:
        raise RuntimeError(
            f"No new .xlsx file appeared anywhere within 30s. Possible causes:\n"
            "  1. Chrome blocked the download (popup blocker / no-user-gesture)\n"
            "  2. Chrome for Testing saves to an exotic path not in our scan list\n"
            "  3. The click didn't actually fire on the <a> tag\n"
            "Try: run with --verbose, and check Chrome's chrome://downloads/ tab\n"
            "to see where it tried to save the file."
        )

    data = new_path.read_bytes()
    console.print(f"  [dim]captured {len(data):,} bytes from {new_path}[/dim]")

    if len(data) < 4 * 1024:
        raise RuntimeError(
            f"Downloaded file is only {len(data)} bytes — likely an HTML error page"
        )

    return data


# ---------------------------------------------------------------------
# Entry
# ---------------------------------------------------------------------

def main() -> int:
    p = argparse.ArgumentParser(
        description="Standalone Zerodha holdings fetcher (agent-browser CLI)"
    )
    p.add_argument("--save", action="store_true", help="Save raw .xlsx + parsed JSON to ./out/")
    p.add_argument("--verbose", action="store_true", help="Echo every agent-browser invocation")
    p.add_argument(
        "--downloads-dir",
        default=str(_default_downloads_dir()),
        help="Where Chrome saves the XLSX (default: ~/Downloads)",
    )
    args = p.parse_args()

    creds = prompt_credentials()

    ab = AgentBrowser(verbose=args.verbose)
    try:
        login(ab, creds)
        xlsx_bytes = download_holdings_via_click(ab, Path(args.downloads_dir))
    except Exception as e:
        console.print(f"\n[bold red]Failed:[/bold red] {e}")
        ab.close()
        return 1
    finally:
        ab.close()

    try:
        report: HoldingsReport = parse_holdings_xlsx(xlsx_bytes)
    except Exception as e:
        out = Path("out")
        out.mkdir(parents=True, exist_ok=True)
        dump = out / f"zerodha-debug-{int(time.time())}.xlsx"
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
