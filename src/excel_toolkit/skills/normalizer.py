"""Messy Export Normalizer: turn a report-style export into a clean Excel Table.

Typical input: a system export with title banners, merged group labels,
subtotal and footer rows, dates in several formats, accounting-style currency
text ("$1,250.00", "(400.00)"), stray whitespace and duplicate rows.
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.worksheet import Worksheet

from .._util import clip
from ..verifier import safe_save
from .schemas import ExportAnalysis, ExportColumn, NormalizeResult

HEADER_SEARCH_ROWS = 30
MAX_COLS = 200
MAX_LISTED = 20
TYPE_SHARE = 0.8

_SUBTOTAL_RE = re.compile(r"^\s*(sub[\s-]*totals?|grand[\s-]*totals?|totals?)\b", re.IGNORECASE)
_FOOTER_RE = re.compile(
    r"^\s*(report (generated|run|printed)|generated (on|by)|printed (on|by)|page \d+( of \d+)?|end of report"
    r"|confidential|source:|notes?:|\*+\s*end)",
    re.IGNORECASE,
)
_MONEY_RE = re.compile(
    r"^\s*(?P<neg1>-)?\s*(?P<cur0>[$€£¥])?\s*(?P<open>\()?\s*(?P<neg2>-)?\s*(?P<cur>[$€£¥])?\s*(?P<neg3>-)?\s*"
    r"(?P<num>\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?|\.\d+)\s*(?P<close>\))?\s*(?P<crdr>CR|DR)?\s*$",
    re.IGNORECASE,
)
_PLAIN_NUM_RE = re.compile(r"^\s*-?(\d+(\.\d+)?|\.\d+)\s*$")

# (strptime format, label). Slash dates default to month-first (US); see _dayfirst().
_DATE_FORMATS: tuple[tuple[str, str], ...] = (
    ("%Y-%m-%d", "YYYY-MM-DD"),
    ("%Y-%m-%d %H:%M:%S", "YYYY-MM-DD hh:mm:ss"),
    ("%Y-%m-%dT%H:%M:%S", "ISO datetime"),
    ("%Y/%m/%d", "YYYY/MM/DD"),
    ("%m/%d/%Y", "MM/DD/YYYY"),
    ("%m/%d/%y", "MM/DD/YY"),
    ("%m/%d/%Y %H:%M", "MM/DD/YYYY hh:mm"),
    ("%d-%b-%Y", "DD-Mon-YYYY"),
    ("%d-%b-%y", "DD-Mon-YY"),
    ("%d %b %Y", "DD Mon YYYY"),
    ("%b %d, %Y", "Mon DD, YYYY"),
    ("%B %d, %Y", "Month DD, YYYY"),
    ("%d.%m.%Y", "DD.MM.YYYY"),
    ("%Y%m%d", "YYYYMMDD"),
)
_DAYFIRST = {"%m/%d/%Y": "%d/%m/%Y", "%m/%d/%y": "%d/%m/%y", "%m/%d/%Y %H:%M": "%d/%m/%Y %H:%M"}
_EXCEL_EPOCH = datetime(1899, 12, 30)


# --------------------------------------------------------------------------- value parsing


def collapse_ws(text: str) -> str:
    return " ".join(text.split())


def parse_money(value: Any) -> float | None:
    """'$1,250.00' -> 1250.0, '(400.00)' -> -400.0, '-$5' -> -5.0, '12.50 CR' -> -12.5."""
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if not isinstance(value, str):
        return None
    m = _MONEY_RE.match(value.replace(" ", " "))
    if not m or bool(m.group("open")) != bool(m.group("close")):
        return None
    number = float(m.group("num").replace(",", ""))
    negative = bool(m.group("open") or m.group("neg1") or m.group("neg2") or m.group("neg3"))
    if (m.group("crdr") or "").upper() == "CR":
        negative = not negative
    return -number if negative else number


def is_money_text(value: Any) -> bool:
    """Accounting-style text: has a currency sign, thousands commas or parentheses."""
    if not isinstance(value, str) or parse_money(value) is None:
        return False
    return bool(re.search(r"[$€£¥(),]|\b(CR|DR)\b", value, re.IGNORECASE))


def parse_date(value: Any, dayfirst: bool = False) -> tuple[date | None, str | None]:
    """Return (date, format label) for a date-like value, else (None, None)."""
    if isinstance(value, datetime):
        return value.date(), "Excel date"
    if isinstance(value, date):
        return value, "Excel date"
    if not isinstance(value, str):
        return None, None
    text = collapse_ws(value)
    for fmt, label in _DATE_FORMATS:
        use = _DAYFIRST.get(fmt, fmt) if dayfirst else fmt
        try:
            parsed = datetime.strptime(text, use)
        except ValueError:
            continue
        if 1900 <= parsed.year <= 2200:
            return parsed.date(), label.replace("MM/DD", "DD/MM") if dayfirst and fmt in _DAYFIRST else label
    return None, None


def _dayfirst(values: list[Any]) -> bool:
    """True when slash dates in this column can only be day-first (some first part > 12)."""
    first_big = second_big = False
    for v in values:
        if isinstance(v, str):
            m = re.match(r"^\s*(\d{1,2})/(\d{1,2})/\d{2,4}", v)
            if m:
                first_big |= int(m.group(1)) > 12
                second_big |= int(m.group(2)) > 12
    return first_big and not second_big


def _serial_to_date(v: Any) -> date | None:
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 20000 <= v <= 80000:
        return (_EXCEL_EPOCH + timedelta(days=float(v))).date()
    return None


# --------------------------------------------------------------------------- analysis


@dataclass
class _Plan:
    sheet: str
    header_row: int | None
    title_rows: list[int]
    data_rows: list[int]  # rows kept (before de-duplication)
    subtotal_rows: list[int]
    footer_rows: list[int]
    blank_rows: list[int]
    merged: list[str]
    grid: dict[tuple[int, int], Any]  # merged ranges forward-filled
    filled: set[tuple[int, int]]
    n_cols: int
    first_col: int
    columns: list[ExportColumn] = field(default_factory=list)
    dayfirst: dict[int, bool] = field(default_factory=dict)
    merged_cols: set[int] = field(default_factory=set)


def _non_empty(row: list[Any]) -> list[Any]:
    return [v for v in row if v is not None and not (isinstance(v, str) and not v.strip())]


def _is_texty(v: Any) -> bool:
    return (isinstance(v, str) and parse_money(v) is None and parse_date(v)[0] is None
            and not _PLAIN_NUM_RE.match(v))


def _find_header(rows: dict[int, list[Any]], max_row: int) -> int | None:
    widths = [len(_non_empty(rows[r])) for r in range(1, min(max_row, 50) + 1)]
    width = max(widths, default=0)
    if width == 0:
        return None
    need = max(2, math.ceil(0.5 * width))
    for r in range(1, min(max_row, HEADER_SEARCH_ROWS) + 1):
        cells = _non_empty(rows[r])
        if len(cells) < need:
            continue
        texts = [v for v in cells if _is_texty(v)]
        distinct = len({collapse_ws(str(v)).lower() for v in cells}) == len(cells)
        if len(texts) / len(cells) >= 0.6 and distinct and not any(_SUBTOTAL_RE.match(str(v)) for v in texts):
            return r
    for r in range(1, min(max_row, HEADER_SEARCH_ROWS) + 1):
        if len(_non_empty(rows[r])) >= 2:
            return r
    return None


def _clean_headers(raw: list[Any]) -> list[str]:
    out: list[str] = []
    seen: dict[str, int] = {}
    for i, h in enumerate(raw, 1):
        name = collapse_ws(str(h)) if h is not None and str(h).strip() else f"Column_{i}"
        name = name.replace("\n", " ")
        key = name.lower()
        if key in seen:
            seen[key] += 1
            name = f"{name}_{seen[key]}"
        else:
            seen[key] = 1
        out.append(name)
    return out


def _column_profile(index: int, header: str, clean: str, values: list[Any], dayfirst: bool) -> ExportColumn:
    nulls = sum(1 for v in values if v is None or (isinstance(v, str) and not v.strip()))
    present = [v for v in values if not (v is None or (isinstance(v, str) and not v.strip()))]
    date_formats: dict[str, int] = {}
    n_date = n_num = n_money = n_paren = n_numtext = n_ws = 0
    for v in present:
        if isinstance(v, str) and v != collapse_ws(v):
            n_ws += 1
        d, label = parse_date(v, dayfirst)
        if d is not None:
            n_date += 1
            date_formats[label] = date_formats.get(label, 0) + 1
            continue
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            n_num += 1
        elif is_money_text(v):
            n_money += 1
            n_paren += 1 if "(" in v else 0
        elif isinstance(v, str) and _PLAIN_NUM_RE.match(v):
            n_numtext += 1
    total = len(present)
    if total == 0:
        kind = "empty"
    elif n_date / total >= TYPE_SHARE or (n_date and (n_date + sum(1 for v in present if _serial_to_date(v))) / total >= TYPE_SHARE):
        kind = "date"
    elif n_money and (n_money + n_num + n_numtext) / total >= TYPE_SHARE:
        kind = "currency"
    elif (n_num + n_numtext) / total >= TYPE_SHARE:
        kind = "number"
    else:
        kind = "text"
    return ExportColumn(
        index=index, header=clip(header, 40), clean_header=clip(clean, 40), inferred_type=kind,
        null_count=nulls, date_formats=date_formats, currency_strings=n_money,
        parenthesis_negatives=n_paren, numbers_as_text=n_numtext, whitespace_issues=n_ws,
    )


def _plan(path: Path, sheet_name: str | None) -> _Plan:
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        ws: Worksheet = wb[sheet_name] if sheet_name else wb.worksheets[0]
        max_row, max_col = ws.max_row, min(ws.max_column, MAX_COLS)
        raw = {r: [ws.cell(r, c).value for c in range(1, max_col + 1)] for r in range(1, max_row + 1)}
        merged = sorted(str(m) for m in ws.merged_cells.ranges)
        grid: dict[tuple[int, int], Any] = {(r, c + 1): v for r, row in raw.items() for c, v in enumerate(row)}
        filled: set[tuple[int, int]] = set()
        merged_cols: set[int] = set()
        for m in ws.merged_cells.ranges:
            top = grid.get((m.min_row, m.min_col))
            if m.max_row > m.min_row:
                merged_cols.update(range(m.min_col, m.max_col + 1))
            for r in range(m.min_row, m.max_row + 1):
                for c in range(m.min_col, min(m.max_col, max_col) + 1):
                    if (r, c) != (m.min_row, m.min_col) and grid.get((r, c)) is None:
                        grid[(r, c)] = top
                        filled.add((r, c))
        title = ws.title
    finally:
        wb.close()

    header = _find_header(raw, max_row)
    start = (header or 0) + 1
    titles = [r for r in range(1, header or 1) if _non_empty(raw[r])]
    cols_used = [c for c in range(1, max_col + 1)
                 if any(grid.get((r, c)) is not None for r in range(header or 1, max_row + 1))]
    first_col = cols_used[0] if cols_used else 1
    last_col = cols_used[-1] if cols_used else 0

    def row_vals(r: int) -> list[Any]:
        return [grid.get((r, c)) for c in range(first_col, last_col + 1)]

    blank, subtotal, footer_like, data = [], [], [], []
    for r in range(start, max_row + 1):
        unfilled = _non_empty(raw[r])
        if not unfilled:
            blank.append(r)
        elif any(isinstance(v, str) and _SUBTOTAL_RE.match(v) for v in unfilled):
            subtotal.append(r)
        elif any(isinstance(v, str) and _FOOTER_RE.match(v) for v in unfilled):
            footer_like.append(r)
        else:
            data.append(r)
    # Trailing sparse rows (one value, after the last full data row) are footers too.
    width = max((len(_non_empty(row_vals(r))) for r in data), default=0)
    while data and width > 1 and len(_non_empty(raw[data[-1]])) <= 1:
        footer_like.append(data.pop())
    footer_like.sort()

    plan = _Plan(sheet=title, header_row=header, title_rows=titles, data_rows=data, subtotal_rows=subtotal,
                 footer_rows=footer_like, blank_rows=blank, merged=merged, grid=grid, filled=filled,
                 n_cols=max(0, last_col - first_col + 1), first_col=first_col, merged_cols=merged_cols)
    raw_headers = [grid.get((header, c)) if header else None for c in range(first_col, last_col + 1)]
    clean = _clean_headers(raw_headers)
    for j, c in enumerate(range(first_col, last_col + 1)):
        vals = [grid.get((r, c)) for r in data]
        plan.dayfirst[c] = _dayfirst(vals)
        hdr = str(raw_headers[j]) if raw_headers[j] is not None else ""
        plan.columns.append(_column_profile(c, hdr, clean[j], vals, plan.dayfirst[c]))
    return plan


def _clean_value(v: Any, kind: str, dayfirst: bool) -> tuple[Any, bool]:
    """Return (clean value, parsed_ok)."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, True
    if kind == "date":
        d, _ = parse_date(v, dayfirst)
        d = d or _serial_to_date(v)
        return (d, True) if d else (collapse_ws(str(v)), False)
    if kind in ("currency", "number"):
        n = parse_money(v)
        if n is None and isinstance(v, str) and _PLAIN_NUM_RE.match(v):
            n = float(v)
        if n is None:
            return collapse_ws(str(v)), False
        return (int(n) if kind == "number" and float(n).is_integer() and not isinstance(v, float) else n), True
    if isinstance(v, str):
        return collapse_ws(v), True
    return v, True


def _rows_clean(plan: _Plan) -> tuple[list[tuple[int, list[Any]]], int]:
    out: list[tuple[int, list[Any]]] = []
    unparsed = 0
    for r in plan.data_rows:
        row: list[Any] = []
        for col in plan.columns:
            val, ok = _clean_value(plan.grid.get((r, col.index)), col.inferred_type, plan.dayfirst[col.index])
            unparsed += 0 if ok else 1
            row.append(val)
        out.append((r, row))
    return out, unparsed


def _dedupe(rows: list[tuple[int, list[Any]]]) -> tuple[list[tuple[int, list[Any]]], list[int]]:
    seen: set[tuple] = set()
    kept, dupes = [], []
    for r, vals in rows:
        key = tuple(v.isoformat() if isinstance(v, date) else v for v in vals)
        if key in seen:
            dupes.append(r)
        else:
            seen.add(key)
            kept.append((r, vals))
    return kept, dupes


def analyze_messy_export(path: str | Path, sheet_name: str | None = None) -> ExportAnalysis:
    """Describe what is messy about an export without changing anything."""
    path = Path(path)
    plan = _plan(path, sheet_name)
    rows, _ = _rows_clean(plan)
    _, dupes = _dedupe(rows)
    recs: list[str] = []
    if plan.title_rows:
        recs.append(f"Skip {len(plan.title_rows)} banner row(s) above the header on row {plan.header_row}.")
    if plan.merged:
        recs.append(f"Unmerge {len(plan.merged)} merged range(s) and fill their values down/across.")
    if plan.subtotal_rows or plan.footer_rows:
        recs.append(f"Drop {len(plan.subtotal_rows)} subtotal and {len(plan.footer_rows)} footer row(s).")
    for c in plan.columns:
        if c.inferred_type == "date" and len(c.date_formats) > 1:
            recs.append(f"'{c.clean_header}' mixes {len(c.date_formats)} date formats; convert to ISO dates.")
        if c.currency_strings:
            recs.append(f"'{c.clean_header}' holds {c.currency_strings} currency text value(s); convert to numbers.")
        if c.numbers_as_text and c.inferred_type in ("number", "currency"):
            recs.append(f"'{c.clean_header}' has {c.numbers_as_text} number(s) stored as text.")
        if c.whitespace_issues:
            recs.append(f"Trim stray whitespace in '{c.clean_header}' ({c.whitespace_issues} cell(s)).")
    if dupes:
        recs.append(f"Remove {len(dupes)} duplicate row(s).")
    return ExportAnalysis(
        file_name=path.name, sheet=plan.sheet, header_row=plan.header_row, title_rows=plan.title_rows,
        data_first_row=plan.data_rows[0] if plan.data_rows else None,
        data_last_row=plan.data_rows[-1] if plan.data_rows else None,
        merged_ranges=plan.merged[:MAX_LISTED], merged_count=len(plan.merged),
        subtotal_rows=plan.subtotal_rows[:MAX_LISTED], footer_rows=plan.footer_rows[:MAX_LISTED],
        blank_rows=len(plan.blank_rows), duplicate_rows=dupes[:MAX_LISTED], duplicate_count=len(dupes),
        columns=plan.columns[:40], recommendations=recs[:12],
    )


# --------------------------------------------------------------------------- output


def _table_name(stem: str) -> str:
    name = re.sub(r"\W", "_", stem)
    if not re.match(r"^[A-Za-z_]", name) or re.fullmatch(r"[A-Za-z]{1,3}\d+", name) or name.upper() in ("R", "C"):
        name = "tbl_" + name
    return name[:250]


def _m_str(text: str) -> str:
    return '"' + text.replace('"', '""') + '"'


def build_power_query(plan: _Plan, source_path: Path, keep_duplicates: bool = False) -> str:
    """A reusable Power Query (M) script that repeats the same clean-up in Excel or Power BI."""
    renames = [(c.header, c.clean_header) for c in plan.columns if c.header and c.header != c.clean_header]
    fill_cols = [c.clean_header for c in plan.columns if c.index in plan.merged_cols]
    transforms = []
    for c in plan.columns:
        name = _m_str(c.clean_header)
        if c.inferred_type == "date":
            fn = "ParseDateGB" if plan.dayfirst.get(c.index) else "ParseDate"
            transforms.append(f"{{{name}, {fn}, type nullable date}}")
        elif c.inferred_type in ("currency", "number"):
            transforms.append(f"{{{name}, ParseMoney, type nullable number}}")
        else:
            transforms.append(f"{{{name}, CleanText, type nullable text}}")
    skip = (plan.header_row or 1) - 1
    lines = [
        f"// Power Query (M) generated by excel-toolkit for {source_path.name} / {plan.sheet}",
        "// Repeats normalize_export: skip banner rows, promote headers, drop blank, subtotal and",
        "// footer rows, fill merged labels down, trim text, parse dates and currency, remove duplicates.",
        "// Assumes the same layout as the analysed export. Update SourcePath before use.",
        "let",
        f"    SourcePath = {_m_str(str(source_path))},",
        "    Source = Excel.Workbook(File.Contents(SourcePath), null, true),",
        f"    Raw = Source{{[Item={_m_str(plan.sheet)}, Kind=\"Sheet\"]}}[Data],",
        "    CleanText = (v) => if v = null then null else",
        "        let t = Text.Combine(List.Select(Text.Split(Text.Clean(Text.From(v)), \" \"), each _ <> \"\"), \" \")",
        "        in if t = \"\" then null else t,",
        "    IsEmpty = (v) => v = null or (v is text and Text.Trim(v) = \"\"),",
        "    ParseMoney = (v) => if IsEmpty(v) then null else if v is number then v else",
        "        let t = Text.Upper(Text.Remove(Text.Trim(Text.From(v)), {\"$\", \"€\", \"£\", \"¥\", \",\", \" \"})),",
        "            cr = Text.EndsWith(t, \"CR\"), t2 = Text.Remove(t, {\"C\", \"R\", \"D\"}),",
        "            paren = Text.StartsWith(t2, \"(\") and Text.EndsWith(t2, \")\"),",
        "            n = try Number.FromText(Text.Remove(t2, {\"(\", \")\"}), \"en-US\") otherwise null",
        "        in if n = null then null else (if paren <> cr then -Number.Abs(n) else n),",
        "    ParseDateWith = (v, culture) => if IsEmpty(v) then null",
        "        else if v is date then v else if v is datetime then Date.From(v)",
        "        else if v is number then Date.From(v)",
        "        else try Date.From(DateTime.FromText(Text.Trim(Text.From(v)), [Culture=culture]))",
        "             otherwise try Date.FromText(Text.Trim(Text.From(v)), [Culture=culture]) otherwise null,",
        "    ParseDate = (v) => ParseDateWith(v, \"en-US\"),",
        "    ParseDateGB = (v) => ParseDateWith(v, \"en-GB\"),",
        "    StartsWithAny = (v, words) => v is text and List.AnyTrue(List.Transform(words,",
        "        (w) => Text.StartsWith(Text.Lower(Text.Trim(v)), w))),",
        f"    SkippedBanner = Table.Skip(Raw, {skip}),",
        "    Promoted = Table.PromoteHeaders(SkippedBanner, [PromoteAllScalars=true]),",
    ]
    step = "Promoted"
    if renames:
        pairs = ", ".join(f"{{{_m_str(a)}, {_m_str(b)}}}" for a, b in renames)
        lines.append(f"    Renamed = Table.RenameColumns(Promoted, {{{pairs}}}, MissingField.Ignore),")
        step = "Renamed"
    lines += [
        f"    NoBlank = Table.SelectRows({step}, each List.NonNullCount(List.Transform(Record.FieldValues(_),",
        "        each if IsEmpty(_) then null else _)) > 0),",
        "    NoSubtotals = Table.SelectRows(NoBlank, each not List.AnyTrue(List.Transform(Record.FieldValues(_),",
        "        each StartsWithAny(_, {\"total\", \"totals\", \"subtotal\", \"sub total\", \"sub-total\", \"grand total\"})))),",
        "    NoFooters = Table.SelectRows(NoSubtotals, each not List.AnyTrue(List.Transform(Record.FieldValues(_),",
        "        each StartsWithAny(_, {\"report generated\", \"generated on\", \"printed on\", \"page \", \"end of report\",",
        "        \"confidential\", \"source:\", \"note:\", \"notes:\"})))",
        "        and List.NonNullCount(List.Transform(Record.FieldValues(_), each if IsEmpty(_) then null else _)) > 1),",
    ]
    step = "NoFooters"
    if fill_cols:
        cols = ", ".join(_m_str(c) for c in fill_cols)
        lines.append(f"    FilledDown = Table.FillDown({step}, {{{cols}}}),")
        step = "FilledDown"
    lines.append(f"    Typed = Table.TransformColumns({step}, {{{', '.join(transforms)}}}),")
    if keep_duplicates:
        lines += ["    Result = Typed", "in", "    Result"]
    else:
        lines += ["    Deduped = Table.Distinct(Typed)", "in", "    Deduped"]
    return "\n".join(lines) + "\n"


def normalize_export(
    path: str | Path,
    sheet_name: str | None = None,
    suffix: str = "_clean",
    table_name: str | None = None,
    drop_duplicates: bool = True,
) -> NormalizeResult:
    """Write a clean copy (native Excel Table, filters, frozen header, fitted widths) plus a .pq script.

    The source file is only read; the output goes through safe_save().
    """
    path = Path(path)
    plan = _plan(path, sheet_name)
    rows, unparsed = _rows_clean(plan)
    kept, dupes = _dedupe(rows) if drop_duplicates else (rows, [])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = re.sub(r"[\[\]:*?/\\]", "_", plan.sheet)[:31] or "Clean"
    headers = [c.clean_header for c in plan.columns]
    ws.append(headers)
    for _, vals in kept:
        ws.append(vals)
    n_cols = max(1, len(headers))
    last_row = max(2, len(kept) + 1)  # a Table needs at least one body row
    formats = {"date": "yyyy-mm-dd", "currency": "#,##0.00;(#,##0.00)", "number": "General"}
    for j, col in enumerate(plan.columns, 1):
        fmt = formats.get(col.inferred_type)
        if fmt:
            for r in range(2, len(kept) + 2):
                ws.cell(r, j).number_format = fmt

    ref = f"A1:{get_column_letter(n_cols)}{last_row}"
    name = table_name or _table_name(f"{path.stem}_clean")
    table = Table(displayName=name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    table.autoFilter = AutoFilter(ref=ref)
    ws.add_table(table)
    ws.freeze_panes = "A2"
    for j in range(1, n_cols + 1):
        width = 0
        for r in range(1, len(kept) + 2):
            v = ws.cell(r, j).value
            text = v.isoformat() if isinstance(v, date) else (f"{v:,.2f}" if isinstance(v, float) else str(v or ""))
            width = max(width, len(text))
        ws.column_dimensions[get_column_letter(j)].width = min(60, max(8, width + 3))

    out = safe_save(wb, path, suffix=suffix)
    pq_path = out.with_suffix(".pq")
    pq_path.write_text(build_power_query(plan, path.resolve(), keep_duplicates=not drop_duplicates), encoding="utf-8")
    filled_in_data = sum(1 for (r, _c) in plan.filled if r in set(plan.data_rows))
    return NormalizeResult(
        source_file=path.name, output_path=str(out), power_query_path=str(pq_path), sheet=ws.title,
        table_name=name, table_ref=ref, rows_in=len(plan.data_rows) + len(plan.subtotal_rows)
        + len(plan.footer_rows) + len(plan.blank_rows),
        rows_out=len(kept), removed_subtotals=len(plan.subtotal_rows), removed_footers=len(plan.footer_rows),
        removed_blank=len(plan.blank_rows), removed_duplicates=len(dupes), filled_merged_cells=filled_in_data,
        columns={c.clean_header: c.inferred_type for c in plan.columns}, unparsed_values=unparsed,
    )
