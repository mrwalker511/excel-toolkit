"""Model Health Auditor: find risky patterns in a spreadsheet model.

Rules (severity is fixed per rule and finding, so results are deterministic):

========  ======================  ==========================================  ========
Rule      Name                    Finding                                     Severity
========  ======================  ==========================================  ========
AUD001    hardcoded_override      number typed into a >=70% formula line      HIGH
AUD002    inconsistent_formula    formula breaks its row/column R1C1 pattern  MEDIUM
AUD003    active_error            formula result is an Excel error            CRITICAL
AUD003    active_error            error value typed into a cell               HIGH
AUD003    active_error            formula text contains #REF!                 CRITICAL
AUD004    volatile_function       OFFSET / INDIRECT / RAND*                   MEDIUM
AUD004    volatile_function       NOW / TODAY                                 LOW
AUD005    external_link           reference to another workbook               HIGH
========  ======================  ==========================================  ========
"""

from __future__ import annotations

import tempfile
from collections import Counter
from pathlib import Path
from typing import Any, Iterable

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .._util import MAX_JSON_BYTES, clip, error_token, formula_to_r1c1, is_formula, json_size
from .. import verifier
from ..verifier import safe_save
from ._formula import (
    AGGREGATES,
    VOLATILE_FUNCTIONS,
    all_range_operands,
    function_names,
    is_external,
    strip_string_literals,
)
from .schemas import SEVERITY_RANK, AuditIssue, AuditReport

FORMULA_LINE_THRESHOLD = 0.7
MIN_FORMULAS_IN_LINE = 3
PATTERN_DOMINANCE = 0.6
HIGHLIGHT = "FFFFF59D"
COMMENT_AUTHOR = "excel-toolkit auditor"

_VOLATILE_SEVERITY = {
    "OFFSET": "MEDIUM", "INDIRECT": "MEDIUM", "RAND": "MEDIUM", "RANDBETWEEN": "MEDIUM",
    "RANDARRAY": "MEDIUM", "NOW": "LOW", "TODAY": "LOW",
}


def _is_number(v: Any) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _issue(rule_id: str, rule: str, severity: str, sheet: str, r: int, c: int, formula: str | None,
           value: Any, message: str) -> AuditIssue:
    return AuditIssue(
        rule_id=rule_id, rule=rule, severity=severity, sheet=sheet,  # type: ignore[arg-type]
        cell=f"{get_column_letter(c)}{r}", formula=clip(formula, 80) if formula else None,
        value=clip(value, 40), message=message,
    )


def _line_issues(sheet: str, line: list[tuple[int, int, Any]], axis: str) -> list[AuditIssue]:
    """AUD001 and AUD002 over one row or column. ``line`` holds (row, col, value) in order."""
    cells = [(r, c, v) for r, c, v in line if is_formula(v) or _is_number(v)]
    formulas = [(r, c, v) for r, c, v in cells if is_formula(v)]
    if len(formulas) < MIN_FORMULAS_IN_LINE:
        return []
    out: list[AuditIssue] = []
    share = len(formulas) / len(cells)
    if share >= FORMULA_LINE_THRESHOLD:
        first_formula = cells.index(formulas[0])
        for idx, (r, c, v) in enumerate(cells):
            if _is_number(v) and idx > first_formula:  # a leading seed value is allowed
                out.append(_issue(
                    "AUD001", "hardcoded_override", "HIGH", sheet, r, c, None, v,
                    f"Typed number in a {axis} that is {share:.0%} formulas; likely an overwritten formula.",
                ))

    patterns = [formula_to_r1c1(v, r, c) for r, c, v in formulas]
    counts = Counter(patterns)
    dominant, n = counts.most_common(1)[0]
    if len(counts) > 1 and n >= 2 and n / len(formulas) >= PATTERN_DOMINANCE:
        last = len(formulas) - 1
        for i, ((r, c, v), p) in enumerate(zip(formulas, patterns)):
            if p == dominant:
                continue
            names = function_names(v)
            if i in (0, last) and names and names[0] in AGGREGATES:
                continue  # an edge total such as =SUM(...) is expected to differ
            out.append(_issue(
                "AUD002", "inconsistent_formula", "MEDIUM", sheet, r, c, v, None,
                f"Formula differs from the {axis}'s usual pattern {clip(dominant, 40)} ({n} of {len(formulas)} cells).",
            ))
    return out


def _cell_issues(sheet: str, r: int, c: int, v: Any, cached: Any) -> list[AuditIssue]:
    out: list[AuditIssue] = []
    if is_formula(v):
        tok = error_token(cached)
        if tok:
            out.append(_issue("AUD003", "active_error", "CRITICAL", sheet, r, c, v, tok, f"Formula returns {tok}."))
        elif "#REF!" in strip_string_literals(v).upper():
            out.append(_issue("AUD003", "active_error", "CRITICAL", sheet, r, c, v, None,
                              "Formula contains a broken #REF! reference."))
        names = function_names(v)
        volatile = sorted({n for n in names if n in VOLATILE_FUNCTIONS})
        if volatile:
            sev = min((_VOLATILE_SEVERITY[n] for n in volatile), key=SEVERITY_RANK.__getitem__)
            out.append(_issue("AUD004", "volatile_function", sev, sheet, r, c, v, None,
                              f"Uses volatile {', '.join(volatile)}; recalculates on every change."))
        ext = [ref for ref in all_range_operands(v) if is_external(ref)]
        if ext:
            out.append(_issue("AUD005", "external_link", "HIGH", sheet, r, c, v, None,
                              f"Links to another workbook: {clip(ext[0], 40)}."))
    else:
        tok = error_token(v)
        if tok:
            out.append(_issue("AUD003", "active_error", "HIGH", sheet, r, c, None, tok,
                              f"Error value {tok} typed into the cell."))
    return out


def _load_values(path: Path, wb_f: openpyxl.Workbook, recalc: bool | str, notes: list[str]):
    """Return (values workbook, values_source)."""
    wb_v = openpyxl.load_workbook(path, data_only=True)
    has_formulas = has_cached = False
    for ws in wb_f.worksheets:
        if not isinstance(ws, Worksheet):
            continue
        for row in ws.iter_rows():
            for cell in row:
                if is_formula(cell.value):
                    has_formulas = True
                    if wb_v[ws.title][cell.coordinate].value is not None:
                        has_cached = True
                        break
            if has_cached:
                break
    if not has_formulas or has_cached:
        return wb_v, "cached"
    want = verifier.soffice_path() is not None if recalc == "auto" else bool(recalc)
    if want and verifier.soffice_path():
        try:
            with tempfile.TemporaryDirectory(prefix="xltk_audit_") as tmp:
                calc = verifier.recalculate(path, tmp)
                wb_calc = openpyxl.load_workbook(calc, data_only=True)
            notes.append("No stored results; recalculated a copy with LibreOffice to find errors.")
            return wb_calc, "libreoffice"
        except Exception as exc:  # pragma: no cover - environment dependent
            notes.append(f"LibreOffice recalculation failed: {clip(str(exc), 80)}")
    notes.append("No stored results and no recalculation; only typed and #REF! errors are visible.")
    return wb_v, "none"


def find_issues(path: str | Path, recalc: bool | str = "auto") -> tuple[list[AuditIssue], str, list[str]]:
    """Every issue in the workbook, most severe first (uncapped). Never writes the file."""
    path = Path(path)
    notes: list[str] = []
    wb_f = openpyxl.load_workbook(path, data_only=False)
    wb_v, source = _load_values(path, wb_f, recalc, notes)
    issues: dict[tuple[str, str, str], AuditIssue] = {}
    sheet_order = {name: i for i, name in enumerate(wb_f.sheetnames)}
    try:
        for ws in wb_f.worksheets:
            if not isinstance(ws, Worksheet):
                continue
            ws_v = wb_v[ws.title] if ws.title in wb_v.sheetnames else None
            grid: dict[tuple[int, int], Any] = {}
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is None or isinstance(cell, MergedCell):
                        continue
                    grid[(cell.row, cell.column)] = cell.value
                    cached = ws_v.cell(cell.row, cell.column).value if ws_v is not None else None
                    for iss in _cell_issues(ws.title, cell.row, cell.column, cell.value, cached):
                        issues.setdefault((iss.rule_id, ws.title, iss.cell), iss)
            by_row: dict[int, list] = {}
            by_col: dict[int, list] = {}
            for (r, c), v in sorted(grid.items()):
                by_row.setdefault(r, []).append((r, c, v))
            for (r, c), v in sorted(grid.items(), key=lambda kv: (kv[0][1], kv[0][0])):
                by_col.setdefault(c, []).append((r, c, v))
            for axis, lines in (("column", by_col), ("row", by_row)):
                for line in lines.values():
                    for iss in _line_issues(ws.title, line, axis):
                        issues.setdefault((iss.rule_id, ws.title, iss.cell), iss)
        if getattr(wb_f, "_external_links", None):
            notes.append(f"Workbook stores {len(wb_f._external_links)} external link target(s).")
    finally:
        wb_f.close()

    def sort_key(i: AuditIssue):
        col = "".join(ch for ch in i.cell if ch.isalpha())
        row = int("".join(ch for ch in i.cell if ch.isdigit()))
        return (SEVERITY_RANK[i.severity], sheet_order.get(i.sheet, 99), row, len(col), col, i.rule_id)

    return sorted(issues.values(), key=sort_key), source, notes


def audit_workbook(path: str | Path, max_issues: int = 30, recalc: bool | str = "auto") -> AuditReport:
    """Audit a workbook and return a compact report (JSON kept under 8 KB)."""
    issues, source, notes = find_issues(path, recalc=recalc)
    report = AuditReport(
        file_name=Path(path).name,
        issue_count=len(issues),
        counts_by_severity=dict(sorted(Counter(i.severity for i in issues).items(),
                                       key=lambda kv: SEVERITY_RANK[kv[0]])),
        counts_by_rule=dict(sorted(Counter(i.rule_id for i in issues).items())),
        issues=issues[:max_issues],
        values_source=source,  # type: ignore[arg-type]
        notes=notes,
    )
    while json_size(report) > MAX_JSON_BYTES and report.issues:
        report.issues = report.issues[:-1]
    if len(report.issues) < len(issues):
        report.notes = notes + [f"Showing {len(report.issues)} of {len(issues)} issues, most severe first."]
    return report


def annotate_workbook(
    source_path: str | Path,
    issues: AuditReport | Iterable[AuditIssue | dict] | None = None,
    suffix: str = "_audited",
) -> Path:
    """Write a highlighted, commented copy via safe_save; formulas and values are untouched.

    ``issues`` defaults to every issue found (not just the capped report list).
    """
    source = Path(source_path)
    if issues is None:
        items, _, _ = find_issues(source)
    elif isinstance(issues, AuditReport):
        items = issues.issues
    else:
        items = [i if isinstance(i, AuditIssue) else AuditIssue.model_validate(i) for i in issues]

    wb = openpyxl.load_workbook(source)
    fill = PatternFill(fill_type="solid", start_color=HIGHLIGHT, end_color=HIGHLIGHT)
    grouped: dict[tuple[str, str], list[AuditIssue]] = {}
    for iss in items:
        grouped.setdefault((iss.sheet, iss.cell), []).append(iss)
    for (sheet, coord), group in grouped.items():
        if sheet not in wb.sheetnames:
            continue
        cell = wb[sheet][coord]
        if isinstance(cell, MergedCell):
            continue
        cell.fill = fill
        text = "\n".join(f"[{i.rule_id} {i.severity}] {i.message}" for i in group)
        if cell.comment is not None:
            text = f"{cell.comment.text}\n{text}"
        comment = Comment(text, COMMENT_AUTHOR)
        comment.width, comment.height = 320, 40 + 30 * len(group)
        cell.comment = comment
    return safe_save(wb, source, suffix=suffix)
