"""Executive Summary Builder.

Adds an ``Executive_Summary`` sheet in front of a workbook: a KPI scorecard, a
grouped breakdown, an optional period trend, a native chart and a Key Takeaways
box. Every figure is a live formula over the data sheet (CLAUDE.md rule 3):
aggregates use SUM, AVERAGE, COUNTIFS and SUMIFS only, and the default
takeaways are text formulas built from those cells. Python reads the data only
to choose group order, group labels and the period range.
"""

from __future__ import annotations

import re
from datetime import date, datetime
from pathlib import Path
from typing import Any, Literal, Sequence

import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import column_index_from_string
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.worksheet import Worksheet

from .._util import clip, is_formula
from ..verifier import safe_save
from ._build import BOX, FORMATS, autofit, fit_json, quote_sheet, run_checks, style_header, typed_numbers
from .schemas import KpiCell, KpiSpec, SummaryBuildResult

SHEET = "Executive_Summary"
KPI_ROW = 4
FIRST_SECTION_ROW = 7
MATCH_KEY_COL = "J"  # hidden helper column holding the SUMIFS match key
BLANK_LABEL = "(blank)"
MAX_PERIODS = 36
MAX_BULLETS = 8
TITLE_COLOR = "FF1F4E78"
TAKEAWAY_FILL = PatternFill("solid", start_color="FFDDEBF7", end_color="FFDDEBF7")
_TOTAL_RE = re.compile(r"^\s*(grand\s+)?(sub\s*-?\s*)?totals?\b", re.IGNORECASE)
_LETTERS_RE = re.compile(r"^[A-Za-z]{1,3}$")
_PERIOD_MONTHS = {"month": 1, "quarter": 3, "year": 12}
_PERIOD_FMT = {"month": "mmm yyyy", "quarter": "mmm yyyy", "year": "yyyy"}
_TEXT_FMT = {"currency": "$#,##0", "percent": "0.0%", "number": "#,##0.00", "integer": "#,##0"}


def _is_number(v: Any) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _label(v: Any) -> str:
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else repr(v)
    if isinstance(v, datetime):
        return v.date().isoformat() if v.time() == datetime.min.time() else v.isoformat(sep=" ")
    if isinstance(v, date):
        return v.isoformat()
    return str(v)


def _criteria_text(op: str, value: Any) -> str:
    """Excel criteria literal, e.g. '">=100"' or '"=West"'."""
    text = _label(value) if _is_number(value) else str(value)
    return '"' + (op + text).replace('"', '""') + '"'


def _find_header_row(ws: Worksheet) -> int:
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 30)):
        texts = [c.value for c in row if isinstance(c.value, str) and c.value.strip()]
        if len(texts) >= 2:
            return row[0].row
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        if any(c.value is not None for c in row):
            return row[0].row
    raise ValueError(f"sheet '{ws.title}' is empty")


def _period_start(d: date, period: str) -> date:
    if period == "year":
        return date(d.year, 1, 1)
    if period == "quarter":
        return date(d.year, 3 * ((d.month - 1) // 3) + 1, 1)
    return date(d.year, d.month, 1)


def _add_months(d: date, n: int) -> date:
    m = d.month - 1 + n
    return date(d.year + m // 12, m % 12 + 1, 1)


def build_executive_summary(
    path: str | Path,
    data_sheet: str,
    kpi_specs: Sequence[KpiSpec | dict] | None,
    group_by_col: str,
    value_col: str,
    date_col: str | None = None,
    commentary_bullets: Sequence[str] | None = None,
    period: Literal["month", "quarter", "year"] = "month",
    max_groups: int = 12,
    value_format: Literal["currency", "number", "integer"] = "currency",
    chart_type: Literal["auto", "bar", "line"] = "auto",
    header_row: int | None = None,
    suffix: str = "_summary",
    recalc: bool | str = "auto",
) -> SummaryBuildResult:
    """Insert a formula-driven ``Executive_Summary`` sheet at index 0 and save a copy.

    Columns are header names (case-insensitive) or letters. ``kpi_specs`` holds
    3 to 5 KPIs; None gives Total, Row count and Average of ``value_col``. The
    source file is never modified: the result goes through
    ``safe_save(..., suffix)`` and is then checked with ``verify_workbook`` and
    the Model Health audit.
    """
    path = Path(path)
    if period not in _PERIOD_MONTHS:
        raise ValueError("period must be 'month', 'quarter' or 'year'")
    if not 2 <= max_groups <= 50:
        raise ValueError("max_groups must be between 2 and 50")
    wb = openpyxl.load_workbook(path, data_only=False)
    wb_v = openpyxl.load_workbook(path, data_only=True)
    try:
        return _build(wb, wb_v, path, data_sheet, kpi_specs, group_by_col, value_col, date_col,
                      commentary_bullets, period, max_groups, value_format, chart_type, header_row, suffix, recalc)
    finally:
        wb.close()
        wb_v.close()


def _build(wb, wb_v, path, data_sheet, kpi_specs, group_by_col, value_col, date_col, commentary_bullets,
           period, max_groups, value_format, chart_type, header_row, suffix, recalc) -> SummaryBuildResult:
    if data_sheet not in wb.sheetnames:
        raise ValueError(f"sheet '{data_sheet}' not found; sheets are {wb.sheetnames}")
    if SHEET in wb.sheetnames:
        raise ValueError(f"the workbook already has an '{SHEET}' sheet")
    data = wb[data_sheet]
    vals = wb_v[data_sheet]
    notes: list[str] = []

    hr = header_row or _find_header_row(data)
    headers = {
        str(c.value).strip().casefold(): c.column
        for c in data[hr] if c.value is not None and str(c.value).strip()
    }
    shown_headers = [str(c.value).strip() for c in data[hr] if c.value is not None][:20]

    def col_of(name: str) -> int:
        key = name.strip().casefold()
        if key in headers:
            return headers[key]
        if _LETTERS_RE.match(name.strip()):
            return column_index_from_string(name.strip().upper())
        raise ValueError(f"column '{name}' not found in row {hr} of '{data_sheet}'; headers are {shown_headers}")

    def header_name(col: int) -> str:
        v = data.cell(hr, col).value
        return str(v).strip() if v is not None and str(v).strip() else get_column_letter(col)

    specs = [KpiSpec(label="Total " + header_name(col_of(value_col)), kind="sum", format=value_format),
             KpiSpec(label="Rows", kind="count", format="integer"),
             KpiSpec(label="Average " + header_name(col_of(value_col)), kind="average", format=value_format)] \
        if kpi_specs is None else [k if isinstance(k, KpiSpec) else KpiSpec.model_validate(k) for k in kpi_specs]
    if not 3 <= len(specs) <= 5:
        raise ValueError(f"give 3 to 5 KPIs; got {len(specs)}")
    labels = [k.label for k in specs]
    if len({lab.casefold() for lab in labels}) != len(labels):
        raise ValueError("KPI labels must be unique")

    g_col, v_col = col_of(group_by_col), col_of(value_col)
    d_col = col_of(date_col) if date_col else None
    used = {g_col, v_col} | ({d_col} if d_col else set())
    for k in specs:
        if k.column:
            used.add(col_of(k.column))
        for crit in k.criteria:
            used.add(col_of(crit.column))

    first = hr + 1
    last = 0
    for r in range(first, data.max_row + 1):
        if any(data.cell(r, c).value is not None for c in used):
            last = r
    if last < first:
        raise ValueError(f"no data rows under the header in row {hr} of '{data_sheet}'")
    def is_total_row(r: int) -> bool:
        return any(isinstance(c.value, str) and not is_formula(c.value) and _TOTAL_RE.match(c.value)
                   for c in data[r])

    while last > first and is_total_row(last):
        notes.append(f"Left out total row {last} at the bottom of '{data_sheet}'.")
        last -= 1
    mid_totals = [r for r in range(first, last + 1) if is_total_row(r)]
    if mid_totals:
        notes.append(f"{len(mid_totals)} subtotal-looking rows sit inside the data (first at row {mid_totals[0]}); "
                     "they are counted. Run normalize_export first to drop them.")

    qs = quote_sheet(data_sheet)

    def rng(col: int) -> str:
        letter = get_column_letter(col)
        return f"{qs}!${letter}${first}:${letter}${last}"

    G, V = rng(g_col), rng(v_col)

    # ---- groups (Python only picks the order and labels; totals stay formulas)
    groups: dict[str, dict] = {}
    for r in range(first, last + 1):
        raw = vals.cell(r, g_col).value
        if raw is None or (isinstance(raw, str) and not raw.strip()):
            key, label = "\x00blank", BLANK_LABEL
        else:
            label = _label(raw)
            key = label.casefold()  # SUMIFS matches text case-insensitively
        g = groups.setdefault(key, {"label": label, "total": 0.0, "n": 0})
        v = vals.cell(r, v_col).value
        if _is_number(v):
            g["total"] += float(v)
        g["n"] += 1
    ordered = sorted(groups.values(), key=lambda g: (-g["total"], -g["n"], g["label"].casefold()))
    if any(g["label"] == BLANK_LABEL for g in ordered):
        notes.append(f"Rows with an empty {header_name(g_col)} are grouped as {BLANK_LABEL}.")
    shown = ordered if len(ordered) <= max_groups else ordered[: max_groups - 1]
    has_other = len(shown) < len(ordered)

    ws = wb.create_sheet(SHEET, 0)
    for other in wb.worksheets:
        other.sheet_view.tabSelected = other is ws
    wb.active = 0

    ws["A1"] = "Executive Summary"
    ws["A1"].font = Font(bold=True, size=18, color=TITLE_COLOR)
    ws["A2"] = (f"Source: '{data_sheet}' rows {first} to {last}. Every figure on this page is a live formula.")
    ws["A2"].font = Font(italic=True, color="FF595959")

    # ---- KPI strip
    kpi_cells: dict[str, str] = {}
    for j, k in enumerate(specs):
        kpi_cells[k.label.casefold()] = f"{get_column_letter(1 + j)}{KPI_ROW + 1}"
    kpis: list[KpiCell] = []
    for j, k in enumerate(specs):
        col = get_column_letter(1 + j)
        head, cell = ws[f"{col}{KPI_ROW}"], ws[f"{col}{KPI_ROW + 1}"]
        head.value = k.label
        style_header(head)
        cell.value = _kpi_formula(k, V, rng, col_of, kpi_cells)
        cell.number_format = FORMATS[k.format]
        cell.font = Font(bold=True, size=16, color=TITLE_COLOR)
        cell.alignment = Alignment(horizontal="center")
        cell.border = BOX
        kpis.append(KpiCell(label=k.label, cell=f"{SHEET}!{col}{KPI_ROW + 1}", formula=clip(cell.value, 120),
                            format=k.format))

    # ---- breakdown
    vfmt = FORMATS[value_format]
    r0 = FIRST_SECTION_ROW
    ws[f"A{r0}"] = f"Breakdown by {header_name(g_col)}"
    ws[f"A{r0}"].font = Font(bold=True, size=12, color=TITLE_COLOR)
    hdr = r0 + 1
    for col, text in zip("ABCDE", (header_name(g_col), f"Total {header_name(v_col)}", "Count",
                                   f"Average {header_name(v_col)}", "% of total")):
        ws[f"{col}{hdr}"] = text
        style_header(ws[f"{col}{hdr}"])
    ws[f"{MATCH_KEY_COL}{hdr}"] = "Match key"
    first_g = hdr + 1
    last_g = first_g + len(shown) - 1
    other_r = last_g + 1 if has_other else None
    total_r = (other_r or last_g) + 1
    for i, g in enumerate(shown):
        r = first_g + i
        ws[f"A{r}"] = g["label"]
        ws[f"{MATCH_KEY_COL}{r}"] = (
            f'=IF($A{r}="{BLANK_LABEL}","=","="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE($A{r},"~","~~"),"*","~*"),"?","~?"))'
        )
        ws[f"B{r}"] = f"=SUMIFS({V},{G},${MATCH_KEY_COL}{r})"
        ws[f"C{r}"] = f"=COUNTIFS({G},${MATCH_KEY_COL}{r})"
    if other_r:
        ws[f"A{other_r}"] = f"Other ({len(ordered) - len(shown)} groups)"
        ws[f"B{other_r}"] = f"=SUM({V})-SUM(B{first_g}:B{last_g})"
        ws[f"C{other_r}"] = f'=COUNTIFS({G},"<>")+COUNTIFS({G},"=")-SUM(C{first_g}:C{last_g})'
    ws[f"A{total_r}"] = "Total"
    ws[f"B{total_r}"] = f"=SUM(B{first_g}:B{total_r - 1})"
    ws[f"C{total_r}"] = f"=SUM(C{first_g}:C{total_r - 1})"
    for r in range(first_g, total_r + 1):
        ws[f"D{r}"] = f"=IFERROR(B{r}/C{r},0)"
        ws[f"E{r}"] = f"=IFERROR(B{r}/$B${total_r},0)"
        for col, fmt in zip("BCDE", (vfmt, FORMATS["integer"], vfmt, FORMATS["percent"])):
            ws[f"{col}{r}"].number_format = fmt
        for col in "ABCDE":
            ws[f"{col}{r}"].border = BOX
    for col in "ABCDE":
        ws[f"{col}{total_r}"].font = Font(bold=True)
    ws.column_dimensions[MATCH_KEY_COL].hidden = True
    breakdown_range = f"{SHEET}!A{hdr}:E{total_r}"
    next_row = total_r + 2

    # ---- trend
    trend_range = None
    n_periods = 0
    t_first = t_last = None
    if d_col:
        D = rng(d_col)
        dates: list[date] = []
        skipped = 0
        for r in range(first, last + 1):
            v = vals.cell(r, d_col).value
            if isinstance(v, datetime):
                dates.append(v.date())
            elif isinstance(v, date):
                dates.append(v)
            elif v is not None:
                skipped += 1
        if skipped:
            notes.append(f"{skipped} rows in {header_name(d_col)} are not dates and are left out of the trend.")
        if dates:
            months = _PERIOD_MONTHS[period]
            starts = [_period_start(min(dates), period)]
            end = _period_start(max(dates), period)
            while starts[-1] < end:
                starts.append(_add_months(starts[-1], months))
            if len(starts) > MAX_PERIODS:
                notes.append(f"Trend shows the latest {MAX_PERIODS} of {len(starts)} periods.")
                starts = starts[-MAX_PERIODS:]
            ws[f"A{next_row}"] = f"Trend by {period}"
            ws[f"A{next_row}"].font = Font(bold=True, size=12, color=TITLE_COLOR)
            th = next_row + 1
            for col, text in zip("ABCD", (period.capitalize(), f"Total {header_name(v_col)}", "Count",
                                          "Change vs prior")):
                ws[f"{col}{th}"] = text
                style_header(ws[f"{col}{th}"])
            t_first = th + 1
            for i, s in enumerate(starts):
                r = t_first + i
                ws[f"A{r}"] = datetime(s.year, s.month, s.day)
                ws[f"A{r}"].number_format = _PERIOD_FMT[period]
                ws[f"A{r}"].alignment = Alignment(horizontal="left")
                window = f'{D},">="&$A{r},{D},"<"&EDATE($A{r},{months})'
                ws[f"B{r}"] = f"=SUMIFS({V},{window})"
                ws[f"C{r}"] = f"=COUNTIFS({window})"
                if i:
                    ws[f"D{r}"] = f"=IFERROR(B{r}/B{r - 1}-1,0)"
                for col, fmt in zip("BCD", (vfmt, FORMATS["integer"], FORMATS["percent"])):
                    ws[f"{col}{r}"].number_format = fmt
                for col in "ABCD":
                    ws[f"{col}{r}"].border = BOX
            t_last = t_first + len(starts) - 1
            n_periods = len(starts)
            trend_range = f"{SHEET}!A{th}:D{t_last}"
            next_row = t_last + 2
        else:
            notes.append(f"No dates found in {header_name(d_col)}; the trend table was skipped.")

    # ---- chart
    kind = chart_type if chart_type != "auto" else ("line" if trend_range else "bar")
    if kind == "line" and not trend_range:
        notes.append("A line chart needs a trend; drew a bar chart of the breakdown instead.")
        kind = "bar"
    if kind == "line":
        chart = LineChart()
        chart.title = f"{header_name(v_col)} by {period}"
        chart.add_data(Reference(ws, min_col=2, min_row=t_first - 1, max_row=t_last), titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=1, min_row=t_first, max_row=t_last))
        chart.x_axis.number_format = _PERIOD_FMT[period]
    else:
        chart = BarChart()
        chart.type = "bar"
        chart.title = f"{header_name(v_col)} by {header_name(g_col)}"
        chart.add_data(Reference(ws, min_col=2, min_row=hdr, max_row=total_r - 1), titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=1, min_row=first_g, max_row=total_r - 1))
    chart.y_axis.number_format = vfmt
    chart.legend = None
    chart.height, chart.width = 7.5, 15
    ws.add_chart(chart, f"G{FIRST_SECTION_ROW}")

    # ---- key takeaways
    tk = next_row
    ws.merge_cells(f"A{tk}:E{tk}")
    ws[f"A{tk}"] = "Key Takeaways"
    style_header(ws[f"A{tk}"])
    ws[f"A{tk}"].alignment = Alignment(horizontal="left", vertical="center")
    if commentary_bullets is None:
        tf = _TEXT_FMT[value_format]
        top_rng = f"B{first_g}:B{last_g}"
        bullets = [
            f'="• Total {_q(header_name(v_col))} is "&TEXT(B{total_r},"{tf}")&" across "&TEXT(C{total_r},"#,##0")&" rows."',
            f'="• Largest {_q(header_name(g_col))}: "&INDEX(A{first_g}:A{last_g},MATCH(MAX({top_rng}),{top_rng},0))'
            f'&" at "&TEXT(MAX({top_rng}),"{tf}")&" ("&TEXT(IFERROR(MAX({top_rng})/B{total_r},0),"0%")&" of total)."',
        ]
        if trend_range and t_last and t_last > t_first:
            bullets.append(
                f'="• Latest {period} ("&TEXT(A{t_last},"{_PERIOD_FMT[period]}")&"): "&TEXT(B{t_last},"{tf}")'
                f'&", "&IF(D{t_last}>=0,"up ","down ")&TEXT(ABS(D{t_last}),"0%")&" on the prior {period}."'
            )
    else:
        bullets = [b if is_formula(b) else "• " + clip(str(b).strip(), 300) for b in commentary_bullets
                   if str(b).strip()][:MAX_BULLETS]
        if len(commentary_bullets) > MAX_BULLETS:
            notes.append(f"Kept the first {MAX_BULLETS} takeaways.")
    for i, b in enumerate(bullets):
        r = tk + 1 + i
        ws.merge_cells(f"A{r}:E{r}")
        ws[f"A{r}"] = b
        ws[f"A{r}"].fill = TAKEAWAY_FILL
        ws[f"A{r}"].alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 30
        for col in "ABCDE":
            ws[f"{col}{r}"].border = BOX
    tk_last = tk + max(len(bullets), 1)
    takeaways_range = f"{SHEET}!A{tk}:E{tk_last}"

    # ---- page look and print setup
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A4"
    autofit(ws, min_width=10, max_width=40)
    ws.column_dimensions["A"].width = max(ws.column_dimensions["A"].width or 0, 24)
    ws.column_dimensions[MATCH_KEY_COL].hidden = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = True
    ws.print_area = f"A1:P{max(tk_last, FIRST_SECTION_ROW + 16)}"

    formula_cells = sum(1 for row in ws.iter_rows() for c in row if is_formula(c.value))
    hardcoded = typed_numbers(ws)
    if hardcoded:  # pragma: no cover - guarded by design
        raise AssertionError(f"typed numbers on the summary sheet: {hardcoded[:5]}")

    out_path = safe_save(wb, path, suffix=suffix)
    verification, counts, top, passed = run_checks(path, out_path, recalc)
    result = SummaryBuildResult(
        source_file=path.name, output_path=str(out_path), data_sheet=data_sheet,
        data_range=f"{data_sheet}!A{hr}:{get_column_letter(max(used))}{last}", data_rows=last - first + 1,
        kpis=kpis, breakdown_range=breakdown_range, groups_shown=len(shown), groups_total=len(ordered),
        other_row=has_other, trend_range=trend_range, periods=n_periods, chart=kind,
        takeaways_range=takeaways_range, formula_cells=formula_cells, hardcoded_number_cells=len(hardcoded),
        verification=verification, audit_counts=counts, audit_top=top, passed=passed, notes=notes,
    )
    return fit_json(result, [(verification, "new_issues"), (result, "audit_top"), (result, "notes")])


def _q(text: str) -> str:
    """Escape text for use inside an Excel string literal."""
    return text.replace('"', '""')


def _kpi_formula(k: KpiSpec, V: str, rng, col_of, kpi_cells: dict[str, str]) -> str:
    target = rng(col_of(k.column)) if k.column else V
    crit = ",".join(f"{rng(col_of(c.column))},{_criteria_text(c.op, c.value)}" for c in k.criteria)
    if k.kind == "ratio":
        num, den = (k.numerator or "").casefold(), (k.denominator or "").casefold()
        if num not in kpi_cells or den not in kpi_cells or k.label.casefold() in (num, den):
            raise ValueError(f"ratio KPI '{k.label}' needs numerator and denominator naming two other KPIs")
        return f"=IFERROR({kpi_cells[num]}/{kpi_cells[den]},0)"
    if k.kind in ("sumifs", "countifs", "averageifs") and not k.criteria:
        raise ValueError(f"KPI '{k.label}' of kind {k.kind} needs criteria")
    if k.kind in ("sum", "sumifs"):
        return f"=SUMIFS({target},{crit})" if crit else f"=SUM({target})"
    if k.kind in ("average", "averageifs"):
        if not crit:
            return f"=AVERAGE({target})"
        return f'=IFERROR(SUMIFS({target},{crit})/COUNTIFS({target},"<>",{crit}),0)'
    if k.kind == "count":
        return f'=COUNTIFS({target},"<>"' + (f",{crit})" if crit else ")")
    if k.kind == "countifs":
        return f"=COUNTIFS({crit})" if not k.column else f'=COUNTIFS({target},"<>",{crit})'
    raise ValueError(f"unknown KPI kind {k.kind}")  # pragma: no cover
