"""Helpers shared by the Wave 3 builders: styling, sizing, post-save checks."""

from __future__ import annotations

from collections import Counter
from pathlib import Path
from typing import Any

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .._util import MAX_JSON_BYTES, is_formula, json_size
from ..verifier import verify_workbook
from .auditor import find_issues
from .schemas import SEVERITY_RANK, AuditIssue

HEADER_FILL = PatternFill("solid", start_color="FF1F4E78", end_color="FF1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFFFF")
INPUT_FONT = Font(color="FF0000FF")  # modelling convention: typed inputs in blue
INPUT_FILL = PatternFill("solid", start_color="FFFFF2CC", end_color="FFFFF2CC")
THIN = Side(style="thin", color="FFBFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

FORMATS = {
    "currency": '"$"#,##0',
    "percent": "0.0%",
    "number": "#,##0.00",
    "integer": "#,##0",
}

_FORMULA_WIDTH = {"currency": 14, "percent": 9, "number": 14, "integer": 10}


def quote_sheet(name: str) -> str:
    return "'" + name.replace("'", "''") + "'"


def style_header(cell) -> None:
    cell.fill = HEADER_FILL
    cell.font = HEADER_FONT
    cell.alignment = CENTER
    cell.border = BOX


def autofit(ws: Worksheet, min_width: float = 8, max_width: float = 50) -> None:
    """Set column widths from the displayed text (formulas are sized by number format)."""
    widths: dict[int, float] = {}
    merged = {c for rng in ws.merged_cells.ranges for row in ws.iter_rows(
        min_row=rng.min_row, max_row=rng.max_row, min_col=rng.min_col, max_col=rng.max_col) for c in row}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None or cell in merged:
                continue
            if is_formula(cell.value):
                fmt = cell.number_format or ""
                if "%" in fmt:
                    w = _FORMULA_WIDTH["percent"]
                elif "$" in fmt:
                    w = _FORMULA_WIDTH["currency"]
                elif "yy" in fmt or "mm" in fmt:
                    w = 11
                else:
                    w = 12
            else:
                w = max(len(line) for line in str(cell.value).splitlines() or [""]) + 2
            if cell.font is not None and cell.font.sz and cell.font.sz > 12:
                w *= cell.font.sz / 11
            widths[cell.column] = max(widths.get(cell.column, 0), w)
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = round(min(max(w, min_width), max_width), 1)


def typed_numbers(ws: Worksheet) -> list[str]:
    """Coordinates of cells holding typed (non-formula) numbers."""
    return [
        c.coordinate
        for row in ws.iter_rows()
        for c in row
        if isinstance(c.value, (int, float)) and not isinstance(c.value, bool)
    ]


def run_checks(source: Path, output: Path, recalc: bool | str):
    """verify_workbook + the Model Health audit on the written file."""
    verification = verify_workbook(source, output, recalc=recalc)
    issues, _source, _notes = find_issues(output, recalc=recalc)
    counts = dict(sorted(Counter(i.severity for i in issues).items(), key=lambda kv: SEVERITY_RANK[kv[0]]))
    severe = [i for i in issues if i.severity in ("CRITICAL", "HIGH")]
    top: list[AuditIssue] = issues[:5]
    passed = verification.passed and not severe
    return verification, counts, top, passed


def fit_json(result: Any, lists: list[tuple[Any, str]]) -> Any:
    """Trim the named list attributes, in order, until the JSON fits the 8 KB budget."""
    for owner, attr in lists:
        while json_size(result) > MAX_JSON_BYTES and getattr(owner, attr):
            setattr(owner, attr, getattr(owner, attr)[:-1])
    return result
