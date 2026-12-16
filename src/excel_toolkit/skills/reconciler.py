"""Two-Sheet Reconciler: match two lists by key and explain every cent of difference.

The output workbook has five tabs: Summary, Matched, Variances, Only_In_A and
Only_In_B. Every figure on Summary is a live formula over the detail tabs
(CLAUDE.md rule 3); Python's exact Decimal totals are returned in the JSON
result for checking, never written as static numbers.
"""

from __future__ import annotations

import difflib
import re
from collections import defaultdict
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .._util import clip
from ..verifier import safe_save
from .normalizer import parse_money
from .schemas import BridgeLine, JoinKeyCandidate, ReconciliationResult, VarianceSample

CENT = Decimal("0.01")
DETAIL_TABS = ("Matched", "Variances", "Only_In_A", "Only_In_B")
MAX_UNIQUE_SCAN = 20000


# --------------------------------------------------------------------------- reading


def _read_table(path: Path, sheet: str | None, header_row: int = 1) -> tuple[str, list[str], list[list[Any]]]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(min_row=header_row, values_only=True)]
        title = ws.title
    finally:
        wb.close()
    if not rows:
        return title, [], []
    width = max(len(r) for r in rows)
    headers = [str(h).strip() if h is not None else f"Column_{i + 1}" for i, h in enumerate(rows[0])]
    headers += [f"Column_{i + 1}" for i in range(len(headers), width)]
    body = [r + [None] * (width - len(r)) for r in rows[1:] if any(v is not None and str(v).strip() for v in r)]
    return title, headers, body


def norm_key(value: Any) -> str | None:
    """Comparable key text: trimmed, case-folded, 1001.0 -> '1001', leading zeros kept."""
    if value is None:
        return None
    if isinstance(value, bool):
        return str(value).lower()
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    if hasattr(value, "isoformat"):
        return value.isoformat()[:10]
    text = " ".join(str(value).split()).casefold()
    if re.fullmatch(r"-?\d+\.0+", text):
        text = text.split(".")[0]
    return text or None


def to_cents(value: Any) -> Decimal | None:
    if value is None or (isinstance(value, str) and not value.strip()):
        return None
    if isinstance(value, Decimal):
        return value.quantize(CENT, ROUND_HALF_UP)
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return Decimal(str(value)).quantize(CENT, ROUND_HALF_UP)
    parsed = parse_money(value)
    if parsed is None:
        try:
            return Decimal(str(value).strip()).quantize(CENT, ROUND_HALF_UP)
        except InvalidOperation:
            return None
    return Decimal(str(parsed)).quantize(CENT, ROUND_HALF_UP)


def _col(headers: list[str], name: str, side: str) -> int:
    for i, h in enumerate(headers):
        if h == name:
            return i
    lowered = [h.casefold() for h in headers]
    if name.casefold() in lowered:
        return lowered.index(name.casefold())
    raise KeyError(f"Column '{name}' not found in {side}; columns are {headers}")


# --------------------------------------------------------------------------- join keys


def _header_similarity(a: str, b: str) -> float:
    na, nb = re.sub(r"[^a-z0-9]", "", a.lower()), re.sub(r"[^a-z0-9]", "", b.lower())
    if not na or not nb:
        return 0.0
    if na == nb:
        return 1.0
    return round(difflib.SequenceMatcher(None, na, nb).ratio(), 3)


def suggest_join_keys(
    path_a: str | Path,
    path_b: str | Path,
    sheet_a: str | None = None,
    sheet_b: str | None = None,
    header_row_a: int = 1,
    header_row_b: int = 1,
    top_n: int = 5,
) -> list[JoinKeyCandidate]:
    """Rank column pairs as join keys by header similarity, value overlap and uniqueness.

    score = 0.25 * header similarity + 0.50 * overlap + 0.25 * min(uniqueness A, uniqueness B)
    where overlap is shared distinct keys / smaller side's distinct keys.
    """
    _, ha, ra = _read_table(Path(path_a), sheet_a, header_row_a)
    _, hb, rb = _read_table(Path(path_b), sheet_b, header_row_b)

    def profile(rows: list[list[Any]], i: int) -> tuple[set[str], float]:
        vals = [norm_key(r[i]) for r in rows[:MAX_UNIQUE_SCAN]]
        present = [v for v in vals if v is not None]
        distinct = set(present)
        return distinct, (len(distinct) / len(present)) if present else 0.0

    pa = [profile(ra, i) for i in range(len(ha))]
    pb = [profile(rb, j) for j in range(len(hb))]
    out: list[JoinKeyCandidate] = []
    for i, name_a in enumerate(ha):
        set_a, uniq_a = pa[i]
        if not set_a:
            continue
        for j, name_b in enumerate(hb):
            set_b, uniq_b = pb[j]
            if not set_b:
                continue
            overlap = len(set_a & set_b) / min(len(set_a), len(set_b))
            hs = _header_similarity(name_a, name_b)
            score = 0.25 * hs + 0.5 * overlap + 0.25 * min(uniq_a, uniq_b)
            out.append(JoinKeyCandidate(
                column_a=name_a, column_b=name_b, score=round(score, 4), header_similarity=hs,
                value_overlap_pct=round(100 * overlap, 1), uniqueness_a=round(uniq_a, 3),
                uniqueness_b=round(uniq_b, 3),
            ))
    out.sort(key=lambda c: (-c.score, -c.value_overlap_pct, c.column_a, c.column_b))
    return out[:top_n]


# --------------------------------------------------------------------------- reconciliation


def _aggregate(rows: list[list[Any]], ki: int, ai: int) -> tuple[dict[str, dict], int, int, list[str]]:
    """key -> {display, amount, count}. Returns (groups, duplicate_keys, blank_keys, notes)."""
    groups: dict[str, dict] = {}
    blank = 0
    bad_amounts = 0
    for r in rows:
        key = norm_key(r[ki])
        if key is None:
            blank += 1
            continue
        amt = to_cents(r[ai])
        if amt is None:
            bad_amounts += 1
            amt = Decimal("0.00")
        g = groups.setdefault(key, {"display": str(r[ki]).strip() if not isinstance(r[ki], float) else norm_key(r[ki]),
                                    "amount": Decimal("0.00"), "count": 0})
        g["amount"] += amt
        g["count"] += 1
    dupes = sum(1 for g in groups.values() if g["count"] > 1)
    notes = [f"{bad_amounts} row(s) had a blank or unreadable amount, counted as 0.00."] if bad_amounts else []
    return groups, dupes, blank, notes


def _write_detail(ws: Worksheet, headers: list[str], rows: list[list[Any]], diff_cols: tuple[str, str] | None) -> None:
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        ws.cell(1, c).font = Font(bold=True)
    for i, row in enumerate(rows, start=2):
        values = list(row)
        if diff_cols:
            values.append(f"={diff_cols[0]}{i}-{diff_cols[1]}{i}")  # live difference
        ws.append(values)
        for c, v in enumerate(values, 1):
            if isinstance(v, float) or (isinstance(v, str) and v.startswith("=")):
                ws.cell(i, c).number_format = "#,##0.00;(#,##0.00)"
    ws.freeze_panes = "A2"
    for c, h in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(c)].width = max(12, min(40, len(h) + 4))


def reconcile_sheets(
    path_a: str | Path,
    path_b: str | Path,
    key_a: str,
    amount_a: str,
    key_b: str | None = None,
    amount_b: str | None = None,
    sheet_a: str | None = None,
    sheet_b: str | None = None,
    header_row_a: int = 1,
    header_row_b: int = 1,
    tolerance: float | str = "0.00",
    suffix: str = "_reconciliation",
) -> ReconciliationResult:
    """Partition A vs B by key and write a 5-tab reconciliation workbook next to ``path_a``.

    Duplicate keys on one side are summed into one line (their count is reported).
    ``tolerance`` is the largest absolute difference still treated as a match; any
    such small differences appear on their own bridge line, so the bridge is exact.
    """
    path_a, path_b = Path(path_a), Path(path_b)
    key_b = key_b or key_a
    amount_b = amount_b or amount_a
    tol = Decimal(str(tolerance)).quantize(CENT)
    _, ha, ra = _read_table(path_a, sheet_a, header_row_a)
    _, hb, rb = _read_table(path_b, sheet_b, header_row_b)
    ga, dup_a, blank_a, notes_a = _aggregate(ra, _col(ha, key_a, "A"), _col(ha, amount_a, "A"))
    gb, dup_b, blank_b, notes_b = _aggregate(rb, _col(hb, key_b, "B"), _col(hb, amount_b, "B"))
    notes = [f"A: {n}" for n in notes_a] + [f"B: {n}" for n in notes_b]
    if dup_a or dup_b:
        notes.append(f"Summed duplicate keys: {dup_a} in A, {dup_b} in B.")

    matched, variances, only_a, only_b = [], [], [], []
    for key in sorted(set(ga) | set(gb)):
        a, b = ga.get(key), gb.get(key)
        if a and b:
            diff = a["amount"] - b["amount"]
            (matched if abs(diff) <= tol else variances).append((key, a, b, diff))
        elif a:
            only_a.append((key, a))
        else:
            only_b.append((key, b))

    total_a = sum((g["amount"] for g in ga.values()), Decimal("0.00"))
    total_b = sum((g["amount"] for g in gb.values()), Decimal("0.00"))
    d_matched = sum((d for *_, d in matched), Decimal("0.00"))
    d_var = sum((d for *_, d in variances), Decimal("0.00"))
    s_only_a = sum((g["amount"] for _, g in only_a), Decimal("0.00"))
    s_only_b = sum((g["amount"] for _, g in only_b), Decimal("0.00"))
    difference = total_a - total_b
    explained = d_matched + d_var + s_only_a - s_only_b
    unexplained = difference - explained
    if unexplained != 0:  # pragma: no cover - guarded by construction
        raise AssertionError(f"Bridge does not close: {unexplained}")

    # ---- workbook
    wb = openpyxl.Workbook()
    summary = wb.active
    summary.title = "Summary"
    tabs = {name: wb.create_sheet(name) for name in DETAIL_TABS}
    pair_headers = ["Key", f"A: {amount_a}", f"B: {amount_b}", "Difference (A-B)", "Rows in A", "Rows in B"]
    _write_detail(tabs["Matched"], pair_headers[:3] + pair_headers[4:],
                  [[a["display"], float(a["amount"]), float(b["amount"]), a["count"], b["count"]]
                   for _, a, b, _ in matched], None)
    _write_detail(tabs["Variances"], pair_headers[:3] + pair_headers[4:],
                  [[a["display"], float(a["amount"]), float(b["amount"]), a["count"], b["count"]]
                   for _, a, b, _ in variances], None)
    # Difference columns go last so their live formulas reference B and C.
    for name in ("Matched", "Variances"):
        ws = tabs[name]
        ws.cell(1, 6, "Difference (A-B)").font = Font(bold=True)
        for r in range(2, ws.max_row + 1):
            ws.cell(r, 6, f"=ROUND(B{r}-C{r},2)").number_format = "#,##0.00;(#,##0.00)"
        ws.column_dimensions["F"].width = 18
    _write_detail(tabs["Only_In_A"], ["Key", f"A: {amount_a}", "Rows in A"],
                  [[g["display"], float(g["amount"]), g["count"]] for _, g in only_a], None)
    _write_detail(tabs["Only_In_B"], ["Key", f"B: {amount_b}", "Rows in B"],
                  [[g["display"], float(g["amount"]), g["count"]] for _, g in only_b], None)

    bold = Font(bold=True)
    lines: list[tuple[str, str | None, str]] = [
        ("Reconciliation", None, "title"),
        (f"Source A: {path_a.name} [{key_a} / {amount_a}]", None, "note"),
        (f"Source B: {path_b.name} [{key_b} / {amount_b}]", None, "note"),
        ("", None, "blank"),
        ("Total A", "=ROUND(SUM(Matched!B:B)+SUM(Variances!B:B)+SUM(Only_In_A!B:B),2)", "money"),     # B5
        ("Total B", "=ROUND(SUM(Matched!C:C)+SUM(Variances!C:C)+SUM(Only_In_B!B:B),2)", "money"),     # B6
        ("Difference (A - B)", "=ROUND(B5-B6,2)", "money"),                                           # B7
        ("", None, "blank"),
        ("Bridge", None, "title"),
        ("Matched within tolerance", "=ROUND(SUM(Matched!F:F),2)", "money"),                          # B10
        ("Variances on matched keys", "=ROUND(SUM(Variances!F:F),2)", "money"),                       # B11
        ("Only in A", "=ROUND(SUM(Only_In_A!B:B),2)", "money"),                                       # B12
        ("Only in B (subtracted)", "=ROUND(-SUM(Only_In_B!B:B),2)", "money"),                         # B13
        ("Explained difference", "=ROUND(SUM(B10:B13),2)", "money"),                                  # B14
        ("Unexplained difference", "=ROUND(B7-B14,2)", "money"),                                      # B15
        ("", None, "blank"),
        ("Counts", None, "title"),
        ("Matched keys", "=MAX(COUNTA(Matched!A:A)-1,0)", "count"),
        ("Variance keys", "=MAX(COUNTA(Variances!A:A)-1,0)", "count"),
        ("Keys only in A", "=MAX(COUNTA(Only_In_A!A:A)-1,0)", "count"),
        ("Keys only in B", "=MAX(COUNTA(Only_In_B!A:A)-1,0)", "count"),
        ("Check: bridge closes", '=IF(B15=0,"OK","CHECK")', "text"),
    ]
    for r, (label, formula, kind) in enumerate(lines, start=1):
        summary.cell(r, 1, label or None)
        if kind == "title":
            summary.cell(r, 1).font = bold
        if formula:
            cell = summary.cell(r, 2, formula)
            if kind == "money":
                cell.number_format = "#,##0.00;(#,##0.00)"
            if label in ("Difference (A - B)", "Unexplained difference"):
                summary.cell(r, 1).font = bold
                cell.font = bold
    summary.column_dimensions["A"].width = 34
    summary.column_dimensions["B"].width = 18
    out = safe_save(wb, path_a, suffix=suffix)

    def fmt(d: Decimal) -> str:
        return f"{d.quantize(CENT):.2f}"

    top = sorted(variances, key=lambda t: (-abs(t[3]), t[0]))[:10]
    return ReconciliationResult(
        file_a=path_a.name, file_b=path_b.name, output_path=str(out), key_a=key_a, key_b=key_b,
        amount_a=amount_a, amount_b=amount_b, matched=len(matched), variances=len(variances),
        only_in_a=len(only_a), only_in_b=len(only_b), duplicate_keys_a=dup_a, duplicate_keys_b=dup_b,
        blank_keys_skipped=blank_a + blank_b, total_a=fmt(total_a), total_b=fmt(total_b),
        difference=fmt(difference),
        bridge=[
            BridgeLine(label="Matched within tolerance", amount=fmt(d_matched), count=len(matched)),
            BridgeLine(label="Variances on matched keys", amount=fmt(d_var), count=len(variances)),
            BridgeLine(label="Only in A", amount=fmt(s_only_a), count=len(only_a)),
            BridgeLine(label="Only in B (subtracted)", amount=fmt(-s_only_b), count=len(only_b)),
        ],
        unexplained=fmt(unexplained),
        top_variances=[VarianceSample(key=clip(a["display"], 40), amount_a=fmt(a["amount"]),
                                      amount_b=fmt(b["amount"]), difference=fmt(d)) for _, a, b, d in top],
        notes=notes,
    )
