"""Shared helpers for both Zerodha holdings scripts.

Credentials are prompted for interactively at runtime — nothing is
read from disk. The XLSX layout below is locked to the format Zerodha
Console emits on /portfolio/holdings as of mid-2026.
"""
from __future__ import annotations

import getpass
import io
import json
import re
import sys
from dataclasses import dataclass, asdict, field
from pathlib import Path
from typing import Optional

import pyotp
from openpyxl import load_workbook
from rich.console import Console
from rich.prompt import Prompt
from rich.table import Table

console = Console()


# ---------------------------------------------------------------------
# Credentials
# ---------------------------------------------------------------------

@dataclass
class Credentials:
    client_id: str
    password: str
    # Exactly one of these is set at runtime.
    totp_secret: Optional[str] = None  # base32 — generate code each request
    totp_code: Optional[str] = None    # 6-digit one-shot code

    def current_totp(self) -> str:
        """Resolve to a live 6-digit code at call time.

        If we have the seed, generate fresh on each call (handles the rare
        case where the script takes >30s between login attempts and the
        first code expires). If we only have a one-shot code, return it
        once — subsequent calls error so the caller knows to bail.
        """
        if self.totp_secret:
            seed = self.totp_secret.replace(" ", "").strip()
            return pyotp.TOTP(seed).now()
        if self.totp_code:
            code = self.totp_code
            self.totp_code = None  # one-shot
            return code
        raise RuntimeError("TOTP not available — already consumed and no seed set")


def prompt_credentials() -> Credentials:
    """Interactive runtime prompt. Nothing is logged or persisted."""
    console.print(
        "[bold]Zerodha credentials[/bold] — held in memory for this run only.",
        style="yellow",
    )
    client_id = Prompt.ask("Client ID (e.g. AB1234)").strip().upper()
    password = getpass.getpass("Password: ").strip()
    if not client_id or not password:
        console.print("[red]Client ID and password are required.[/red]")
        sys.exit(1)

    console.print(
        "\nTOTP — pick one:\n"
        "  [bold]1[/bold]  Paste base32 seed (script generates 6-digit code)\n"
        "  [bold]2[/bold]  Type the live 6-digit code from your authenticator"
    )
    mode = Prompt.ask("Choose", choices=["1", "2"], default="1")

    if mode == "1":
        seed = getpass.getpass("TOTP base32 seed: ").strip()
        # Quick sanity: try to generate once so a malformed seed fails now,
        # not 10 seconds into the Playwright session.
        try:
            pyotp.TOTP(seed.replace(" ", "")).now()
        except Exception as e:
            console.print(f"[red]Invalid TOTP seed: {e}[/red]")
            sys.exit(1)
        return Credentials(client_id=client_id, password=password, totp_secret=seed)

    code = Prompt.ask("TOTP code (6 digits)").strip()
    if not re.fullmatch(r"\d{6}", code):
        console.print("[red]TOTP code must be 6 digits.[/red]")
        sys.exit(1)
    return Credentials(client_id=client_id, password=password, totp_code=code)


# ---------------------------------------------------------------------
# XLSX parser
# ---------------------------------------------------------------------
# Sheet layout (locked from a real export; applies to both Equity and
# Mutual Funds sheets):
#   R7   "Client ID" | <value>
#   R11  "<Segment> Holdings Statement as on YYYY-MM-DD"
#   R13  "Summary"
#   R15  "Invested Value"     | <value>
#   R16  "Present Value"      | <value>
#   R17  "Unrealized P&L"     | <value>
#   R18  "Unrealized P&L Pct."| <value>
#   R23  header row — match by exact label text (NOT by index)
#   R24+ per-symbol data rows


class XlsxIntegrityError(Exception):
    """Raised when the XLSX violates an expected invariant.

    Fails loudly rather than silently misaligning columns when Zerodha
    changes the export schema.
    """


@dataclass
class HoldingRow:
    instrument_type: str  # "Equity" | "MF"
    symbol: str
    isin: Optional[str]
    sector: Optional[str]
    quantity_available: float
    quantity_discrepant: float
    quantity_long_term: float
    quantity_pledged_margin: float
    quantity_pledged_loan: float
    quantity_total: float
    avg_price: float
    previous_closing_price: float
    unrealized_pnl: float
    unrealized_pnl_pct: float
    pledge_status: str  # "Unpledged" | "Pledged" | "Partial"


@dataclass
class SheetSummary:
    invested_value: float = 0.0
    present_value: float = 0.0
    unrealized_pnl: float = 0.0
    unrealized_pnl_pct: float = 0.0


@dataclass
class HoldingSheet:
    sheet_name: str  # "Equity" | "Mutual Funds"
    summary: SheetSummary
    rows: list[HoldingRow] = field(default_factory=list)


@dataclass
class HoldingsReport:
    client_id: str
    as_of_date: str  # YYYY-MM-DD
    equity: Optional[HoldingSheet]
    mutual_funds: Optional[HoldingSheet]


def _num(v) -> float:
    if v is None or v == "":
        return 0.0
    try:
        return float(str(v).replace(",", "").strip())
    except (ValueError, TypeError):
        return 0.0


def _derive_pledge_status(
    available: float, long_term: float, pledged_margin: float, pledged_loan: float
) -> str:
    """Classify a row as Unpledged / Pledged / Partial.

    Long-term shares ARE freely tradeable (Zerodha segregates them only
    for LTCG/STCG tax classification). Counting longTerm as pledged
    would mislabel rows where avail=0 but longTerm>0 as fully pledged
    when those shares are in fact free to sell.
    """
    pledged = pledged_margin + pledged_loan
    if pledged <= 0:
        return "Unpledged"
    free = available + long_term
    if free <= 0:
        return "Pledged"
    return "Partial"


def parse_holdings_xlsx(xlsx_bytes: bytes) -> HoldingsReport:
    """Parse a Zerodha Console holdings XLSX → HoldingsReport.

    Hard-throws on: missing both Equity and MF sheets, missing Client ID
    row, missing 'as on' header, malformed header row (required column
    absent). Tolerates: a sheet with zero data rows.
    """
    # Note: read_only=False on purpose. The file is ~25 KB so memory is a
    # non-issue, and read_only mode has surprising behaviour around merged
    # cells that has cost real time to debug before.
    wb = load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    sheet_names = set(wb.sheetnames)
    have_eq = "Equity" in sheet_names
    have_mf = "Mutual Funds" in sheet_names
    if not have_eq and not have_mf:
        raise XlsxIntegrityError(
            "Holdings XLSX has neither Equity nor Mutual Funds sheet. "
            f"Sheets present: [{', '.join(wb.sheetnames)}]"
        )

    parsed_eq = _parse_holdings_sheet(wb["Equity"], "Equity") if have_eq else None
    parsed_mf = (
        _parse_holdings_sheet(wb["Mutual Funds"], "Mutual Funds") if have_mf else None
    )

    any_parsed = parsed_eq or parsed_mf
    assert any_parsed is not None

    # Cross-sheet sanity — both sheets must agree on clientId + asOfDate.
    # If they disagree, the file was stitched from two different exports.
    if parsed_eq and parsed_mf:
        if parsed_eq[0] != parsed_mf[0]:
            raise XlsxIntegrityError(
                f"Holdings XLSX sheets disagree on clientId: "
                f"Equity='{parsed_eq[0]}' vs MF='{parsed_mf[0]}'"
            )
        if parsed_eq[1] != parsed_mf[1]:
            raise XlsxIntegrityError(
                f"Holdings XLSX sheets disagree on asOfDate: "
                f"Equity='{parsed_eq[1]}' vs MF='{parsed_mf[1]}'"
            )

    return HoldingsReport(
        client_id=any_parsed[0],
        as_of_date=any_parsed[1],
        equity=parsed_eq[2] if parsed_eq else None,
        mutual_funds=parsed_mf[2] if parsed_mf else None,
    )


def _read_rows(ws) -> list[list]:
    """Read entire sheet into a list-of-lists (1-indexed externally; 0-indexed here).

    Forces explicit bounds (500 rows × 20 cols) rather than trusting
    `ws.dimensions`, which Zerodha's export sometimes reports with a
    stale or off-by-one range.
    """
    rows = []
    for r in ws.iter_rows(min_row=1, max_row=500, max_col=20, values_only=True):
        rows.append(list(r))
    while rows and all(c is None or c == "" for c in rows[-1]):
        rows.pop()
    return rows


def _norm(s) -> str:
    """Aggressively normalise a cell value for label matching: lowercase,
    collapse whitespace (incl. NBSP), strip surrounding punctuation. Lets
    'Client ID', 'client id ', 'Client  ID:' all match one rule."""
    if s is None:
        return ""
    t = str(s).replace(" ", " ").strip()
    t = re.sub(r"\s+", " ", t).strip(":").strip().lower()
    return t


def _grid_dump(rows: list, n_rows: int = 25, n_cols: int = 6) -> str:
    """First N rows × M cols of the sheet, for error diagnostics."""
    out = []
    for i in range(min(len(rows), n_rows)):
        r = rows[i] if rows[i] else []
        cells = []
        for j in range(n_cols):
            v = r[j] if j < len(r) else None
            s = repr(v)
            if len(s) > 25:
                s = s[:22] + "..."
            cells.append(f"{s:<25s}")
        out.append(f"  R{i + 1:>2d}: " + " | ".join(cells))
    header = (
        "       "
        + " | ".join(f"{chr(65 + j):^25s}" for j in range(n_cols))
    )
    return header + "\n" + "\n".join(out)


def _find_label_row(rows: list, normalized: str, max_rows: int = 30) -> tuple[int, int] | None:
    """Scan the first `max_rows` rows for a cell whose normalised value
    matches `normalized`. Returns (row_idx, col_idx) or None.

    Robust against the label sitting in any column (e.g. column A is
    blank and the label is actually in column B).
    """
    for i in range(min(len(rows), max_rows)):
        r = rows[i] or []
        for j in range(len(r)):
            if _norm(r[j]) == normalized:
                return (i, j)
    return None


def _value_right_of(row: list, label_col: int) -> str:
    """Return the first non-empty cell to the right of `label_col` in `row`.

    Excel exports often render a "Label | Value" pair across two adjacent
    cells, but some templates have empty padding cells in between.
    """
    for j in range(label_col + 1, len(row)):
        v = row[j]
        if v is not None and str(v).strip() != "":
            return str(v).strip()
    return ""


def _parse_holdings_sheet(ws, sheet_name: str):
    rows = _read_rows(ws)

    # Client ID — find the label anywhere in the first 30 rows (any
    # column), then take the value from the next non-empty cell to its
    # right.
    hit = _find_label_row(rows, "client id", max_rows=30)
    if hit is None:
        raise XlsxIntegrityError(
            f"Holdings XLSX [{sheet_name}]: 'Client ID' label not found in first 30 rows.\n"
            f"Sheet contents (first 25 rows × 6 cols):\n{_grid_dump(rows, 25, 6)}"
        )
    client_id_row_idx, client_id_col = hit
    client_id = _value_right_of(rows[client_id_row_idx], client_id_col)
    if not client_id:
        raise XlsxIntegrityError(
            f"Holdings XLSX [{sheet_name}]: 'Client ID' label found at "
            f"R{client_id_row_idx + 1}C{client_id_col + 1} but no value to its right.\n"
            f"Sheet contents (first 25 rows × 6 cols):\n{_grid_dump(rows, 25, 6)}"
        )

    # "Holdings Statement as on YYYY-MM-DD" — scan any column in first 30 rows
    as_of = ""
    date_re = re.compile(r"Holdings Statement as on (\d{4}-\d{2}-\d{2})", re.IGNORECASE)
    for i in range(min(len(rows), 30)):
        r = rows[i] or []
        for cell in r:
            if cell is None:
                continue
            m = date_re.search(str(cell))
            if m:
                as_of = m.group(1)
                break
        if as_of:
            break
    if not as_of:
        raise XlsxIntegrityError(
            f"Holdings XLSX [{sheet_name}]: 'Holdings Statement as on YYYY-MM-DD' header not found.\n"
            f"Sheet contents (first 25 rows × 6 cols):\n{_grid_dump(rows, 25, 6)}"
        )

    # Summary block — labels can sit in any column; value is the next
    # non-empty cell to the right. We anchor on the "Summary" marker so
    # we don't accidentally pick up the table-section "Unrealized P&L"
    # column header as a summary row.
    summary = SheetSummary()
    summary_norm_to_field = {
        "invested value": "invested_value",
        "present value": "present_value",
        "unrealized p&l": "unrealized_pnl",
        "unrealized p&l pct.": "unrealized_pnl_pct",
    }
    in_summary = False
    for r in rows:
        if not r:
            continue
        row_norm = [_norm(c) for c in r]
        if "summary" in row_norm:
            in_summary = True
            continue
        if in_summary and "symbol" in row_norm:
            break
        if in_summary:
            for j, n in enumerate(row_norm):
                if n in summary_norm_to_field:
                    field_name = summary_norm_to_field[n]
                    if getattr(summary, field_name) == 0.0:  # first hit only
                        setattr(summary, field_name, _num(_value_right_of(r, j)))
                    break

    # Per-symbol header row — find ANY row that contains "Symbol" with
    # "ISIN" in an adjacent column. Stores the column offset so the
    # per-row data extraction below indexes correctly even if column A
    # is empty padding.
    header_idx = -1
    header_col_offset = 0
    for i, r in enumerate(rows):
        if not r:
            continue
        norm_row = [_norm(c) for c in r]
        for j in range(len(norm_row) - 1):
            if norm_row[j] == "symbol" and norm_row[j + 1] == "isin":
                header_idx = i
                header_col_offset = j
                break
        if header_idx >= 0:
            break

    # Empty-sheet case is legitimate (account has zero holdings of this type)
    if header_idx == -1:
        return (
            client_id,
            as_of,
            HoldingSheet(sheet_name=sheet_name, summary=summary, rows=[]),
        )

    # Header row — slice from the column-offset where "Symbol" sat so
    # that header.index() finds columns at the correct relative index.
    header_full = [str(c or "").strip() for c in rows[header_idx]]
    header = header_full[header_col_offset:]

    def col(label: str) -> int:
        # Case- and whitespace-insensitive match
        target = _norm(label)
        for k, h in enumerate(header):
            if _norm(h) == target:
                return k
        raise XlsxIntegrityError(
            f"Holdings XLSX [{sheet_name}]: required column '{label}' "
            f"not found in header row {header_idx + 1}. "
            f"Header was: [{' | '.join(header)}]"
        )

    def opt_col(label: str) -> int:
        target = _norm(label)
        for k, h in enumerate(header):
            if _norm(h) == target:
                return k
        return -1

    c_symbol = col("Symbol")
    c_isin = col("ISIN")
    c_sector = opt_col("Sector")
    c_qty_available = col("Quantity Available")
    c_qty_discrepant = col("Quantity Discrepant")
    c_qty_long_term = opt_col("Quantity Long Term")
    c_qty_pledged_margin = col("Quantity Pledged (Margin)")
    c_qty_pledged_loan = col("Quantity Pledged (Loan)")
    c_avg_price = col("Average Price")
    c_prev_close = col("Previous Closing Price")
    c_unrealized = col("Unrealized P&L")
    c_unrealized_pct = col("Unrealized P&L Pct.")

    # Per-row extraction also has to account for the column-offset so we
    # read the value column, not an empty padding column.
    out: list[HoldingRow] = []
    for i in range(header_idx + 1, len(rows)):
        r_full = rows[i]
        if not r_full:
            continue
        r = r_full[header_col_offset:]
        sym = str(r[c_symbol] or "").strip() if c_symbol < len(r) else ""
        if not sym:
            continue

        def cell(idx: int):
            return r[idx] if 0 <= idx < len(r) else None

        available = _num(cell(c_qty_available))
        discrepant = _num(cell(c_qty_discrepant))
        long_term = _num(cell(c_qty_long_term)) if c_qty_long_term >= 0 else 0.0
        pledged_margin = _num(cell(c_qty_pledged_margin))
        pledged_loan = _num(cell(c_qty_pledged_loan))
        total = available + discrepant + long_term + pledged_margin + pledged_loan

        out.append(
            HoldingRow(
                instrument_type="Equity" if sheet_name == "Equity" else "MF",
                symbol=sym,
                isin=(str(cell(c_isin) or "").strip() or None) if c_isin >= 0 else None,
                sector=(str(cell(c_sector) or "").strip() or None)
                if c_sector >= 0
                else None,
                quantity_available=available,
                quantity_discrepant=discrepant,
                quantity_long_term=long_term,
                quantity_pledged_margin=pledged_margin,
                quantity_pledged_loan=pledged_loan,
                quantity_total=total,
                avg_price=_num(cell(c_avg_price)),
                previous_closing_price=_num(cell(c_prev_close)),
                unrealized_pnl=_num(cell(c_unrealized)),
                unrealized_pnl_pct=_num(cell(c_unrealized_pct)),
                pledge_status=_derive_pledge_status(
                    available, long_term, pledged_margin, pledged_loan
                ),
            )
        )

    return (client_id, as_of, HoldingSheet(sheet_name=sheet_name, summary=summary, rows=out))


# ---------------------------------------------------------------------
# Display
# ---------------------------------------------------------------------

def _fmt_inr(n: float) -> str:
    """Indian numbering: lakhs / crores when worth it."""
    if abs(n) >= 1e7:
        return f"₹{n / 1e7:,.2f} Cr"
    if abs(n) >= 1e5:
        return f"₹{n / 1e5:,.2f} L"
    return f"₹{n:,.2f}"


def _fmt_pct(p: float) -> str:
    sign = "+" if p > 0 else ""
    return f"{sign}{p:.2f}%"


def _pnl_style(n: float) -> str:
    if n > 0:
        return "green"
    if n < 0:
        return "red"
    return "dim"


def render_report(report: HoldingsReport) -> None:
    """Pretty stdout table — two sections (Equity + MF), per-row P&L coloured."""
    console.rule(
        f"[bold]Zerodha Holdings — Client {report.client_id} — as of {report.as_of_date}"
    )

    for sheet in (report.equity, report.mutual_funds):
        if sheet is None:
            continue
        s = sheet.summary
        console.print(
            f"\n[bold cyan]{sheet.sheet_name}[/bold cyan]   "
            f"invested {_fmt_inr(s.invested_value)} → "
            f"present {_fmt_inr(s.present_value)}   "
            f"[{_pnl_style(s.unrealized_pnl)}]"
            f"unrealised {_fmt_inr(s.unrealized_pnl)} "
            f"({_fmt_pct(s.unrealized_pnl_pct)})[/]"
        )

        if not sheet.rows:
            console.print(f"  [dim]no {sheet.sheet_name.lower()} holdings[/dim]")
            continue

        table = Table(
            show_header=True,
            header_style="bold",
            box=None,
            pad_edge=False,
            collapse_padding=True,
        )
        # MF fund names are 35-50 chars — cap so columns don't squash.
        is_mf = sheet.sheet_name == "Mutual Funds"
        sym_width = 30 if is_mf else 12
        table.add_column("Symbol", no_wrap=True, max_width=sym_width, overflow="ellipsis")
        table.add_column("Qty", justify="right", no_wrap=True)
        table.add_column("Avg", justify="right", no_wrap=True)
        table.add_column("LTP", justify="right", no_wrap=True)
        table.add_column("Invested", justify="right", no_wrap=True)
        table.add_column("Present", justify="right", no_wrap=True)
        table.add_column("Unrealised", justify="right", no_wrap=True)
        table.add_column("%", justify="right", no_wrap=True)
        table.add_column("Pledge", no_wrap=True)

        # Sort by absolute unrealised P&L desc — biggest movers on top.
        for h in sorted(sheet.rows, key=lambda r: abs(r.unrealized_pnl), reverse=True):
            invested = h.quantity_total * h.avg_price
            present = h.quantity_total * h.previous_closing_price
            style = _pnl_style(h.unrealized_pnl)
            pledge_style = {
                "Unpledged": "dim",
                "Pledged": "yellow",
                "Partial": "yellow",
            }.get(h.pledge_status, "")
            table.add_row(
                h.symbol,
                f"{h.quantity_total:g}",
                f"{h.avg_price:,.2f}",
                f"{h.previous_closing_price:,.2f}",
                _fmt_inr(invested),
                _fmt_inr(present),
                f"[{style}]{_fmt_inr(h.unrealized_pnl)}[/{style}]",
                f"[{style}]{_fmt_pct(h.unrealized_pnl_pct)}[/{style}]",
                f"[{pledge_style}]{h.pledge_status}[/{pledge_style}]"
                if pledge_style
                else h.pledge_status,
            )
        console.print(table)

    console.print()


# ---------------------------------------------------------------------
# Optional persistence (only when --save is passed)
# ---------------------------------------------------------------------

def save_artifacts(report: HoldingsReport, xlsx_bytes: bytes, out_dir: Path) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)
    base = f"zerodha-holdings-{report.client_id}-{report.as_of_date}"
    xlsx_path = out_dir / f"{base}.xlsx"
    json_path = out_dir / f"{base}.json"

    xlsx_path.write_bytes(xlsx_bytes)

    # Custom serializer — dataclasses with nested dataclasses → dict via asdict
    json_path.write_text(
        json.dumps(asdict(report), indent=2, ensure_ascii=False),
        encoding="utf-8",
    )
    console.print(f"  [dim]saved[/dim] {xlsx_path}")
    console.print(f"  [dim]saved[/dim] {json_path}")
