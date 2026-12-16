"""Executive Summary Builder tests (CLAUDE.md rule 5: formulas asserted with data_only=False)."""

from __future__ import annotations

import hashlib
import random
import tempfile
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

import openpyxl
import pytest

from excel_toolkit import verifier
from excel_toolkit._util import MAX_JSON_BYTES, is_formula, json_size
from excel_toolkit.skills import audit_workbook
from excel_toolkit.skills._build import typed_numbers
from excel_toolkit.skills._formula import function_names
from excel_toolkit.skills.summary_builder import build_executive_summary
from excel_toolkit.verifier import safe_save

HAS_SOFFICE = verifier.soffice_path() is not None
needs_soffice = pytest.mark.skipif(not HAS_SOFFICE, reason="LibreOffice soffice not installed")

REGIONS = ["West", "East", "north", "North", "A*B", None, "Central", "South", "Mid~West", "Q?1"]
ALLOWED = {"SUM", "AVERAGE", "COUNTIFS", "SUMIFS", "IFERROR", "EDATE", "IF", "SUBSTITUTE",
           "TEXT", "INDEX", "MATCH", "MAX", "ABS"}
KPIS = [
    {"label": "Revenue", "kind": "sum"},
    {"label": "Orders", "kind": "count", "format": "integer"},
    {"label": "Avg order", "kind": "average"},
    {"label": "West revenue", "kind": "sumifs", "criteria": [{"column": "Region", "value": "West"}]},
    {"label": "West share", "kind": "ratio", "numerator": "West revenue", "denominator": "Revenue",
     "format": "percent"},
]


def sha(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def build_sales(path: Path, n: int = 160) -> tuple[Path, list[tuple]]:
    """Messy-ish sales data: case variants, wildcards, blanks, a text date, a trailing total row."""
    rng = random.Random(11)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales Data"
    ws.append(["Order date", "Region", "Product", "Amount", "Units"])
    rows = []
    for i in range(n):
        row = (datetime(2026, 1, 3) + timedelta(days=i * 2), rng.choice(REGIONS), rng.choice(["Widget", "Gadget"]),
               round(rng.uniform(10, 500), 2), rng.randint(1, 9))
        rows.append(row)
        ws.append(list(row))
    ws.cell(5, 1).value = "n/a"  # a non-date in the date column
    ws.append(["Total", None, None, f"=SUM(D2:D{n + 1})", None])
    wb.save(path)
    return path, rows


@pytest.fixture()
def sales(tmp_path: Path):
    return build_sales(tmp_path / "sales.xlsx")


@pytest.fixture()
def built(sales):
    path, rows = sales
    before = sha(path)
    result = build_executive_summary(path, "Sales Data", KPIS, "Region", "Amount", date_col="Order date", max_groups=6)
    return path, rows, before, result


def recalc(path: str | Path):
    out = verifier.recalculate(path, tempfile.mkdtemp(prefix="xltk_test_"))
    return openpyxl.load_workbook(out, data_only=True)


def group_key(v) -> str:
    return "(blank)" if v is None else str(v).casefold()


# --------------------------------------------------------------------------- structure


def test_sheet_first_and_source_untouched(built):
    path, _, before, result = built
    assert sha(path) == before
    assert Path(result.output_path).name == "sales_summary.xlsx"
    wb = openpyxl.load_workbook(result.output_path)
    assert wb.sheetnames[0] == "Executive_Summary" and wb.active.title == "Executive_Summary"
    assert [ws.sheet_view.tabSelected for ws in wb.worksheets] == [True, False]


def test_zero_hardcoded_numbers(built):
    _, _, _, result = built
    ws = openpyxl.load_workbook(result.output_path)["Executive_Summary"]
    assert typed_numbers(ws) == [] and result.hardcoded_number_cells == 0
    for k in result.kpis:
        assert ws[k.cell.split("!")[1]].value.startswith("=")
    formulas = [c.value for row in ws.iter_rows() for c in row if is_formula(c.value)]
    assert len(formulas) == result.formula_cells > 40
    used = {f for text in formulas for f in function_names(text)}
    assert used <= ALLOWED, used - ALLOWED
    data_refs = [t for t in formulas if "'Sales Data'!" in t]
    assert {f for t in data_refs for f in function_names(t)} <= {"SUM", "AVERAGE", "COUNTIFS", "SUMIFS",
                                                                 "IFERROR", "EDATE"}


def test_kpi_formulas(built):
    _, _, _, result = built
    rng = "'Sales Data'!$D$2:$D$161"
    assert [k.formula for k in result.kpis] == [
        f"=SUM({rng})",
        f'=COUNTIFS({rng},"<>")',
        f"=AVERAGE({rng})",
        f"=SUMIFS({rng},'Sales Data'!$B$2:$B$161,\"=West\")",
        "=IFERROR(D5/A5,0)",
    ]


def test_trailing_total_and_text_date_noted(built):
    _, _, _, result = built
    assert result.data_rows == 160 and result.data_range == "Sales Data!A1:D161"
    assert any("total row 162" in n for n in result.notes)
    assert any("1 rows in Order date are not dates" in n for n in result.notes)


def test_formatting_and_print_setup(built):
    _, _, _, result = built
    ws = openpyxl.load_workbook(result.output_path)["Executive_Summary"]
    assert ws.sheet_view.showGridLines is False and ws.freeze_panes == "A4"
    head = ws["A4"]
    assert head.fill.start_color.rgb.endswith("1F4E78") and head.font.bold and head.font.color.rgb.endswith("FFFFFF")
    assert ws["A5"].number_format == '"$"#,##0' and ws["E5"].number_format == "0.0%"
    assert ws["E9"].number_format == "0.0%" and ws["C9"].number_format == "#,##0"
    assert ws.page_setup.orientation == "landscape"
    assert ws.page_setup.fitToWidth == 1 and ws.page_setup.fitToHeight == 0
    assert ws.sheet_properties.pageSetUpPr.fitToPage is True
    assert ws.column_dimensions["A"].width >= 24 and ws.column_dimensions["B"].width >= 10
    assert ws.column_dimensions["J"].hidden is True
    assert ws.print_area


def test_breakdown_other_row_and_trend(built):
    _, _, _, result = built
    assert result.groups_total == 9 and result.groups_shown == 5 and result.other_row
    assert result.breakdown_range == "Executive_Summary!A8:E15"
    ws = openpyxl.load_workbook(result.output_path)["Executive_Summary"]
    assert ws["A14"].value == "Other (4 groups)" and ws["A15"].value == "Total"
    assert ws["B9"].value == "=SUMIFS('Sales Data'!$D$2:$D$161,'Sales Data'!$B$2:$B$161,$J9)"
    assert ws["B15"].value == "=SUM(B9:B14)"
    assert result.periods == 11 and result.trend_range == "Executive_Summary!A18:D29"
    assert ws["A19"].value == datetime(2026, 1, 1) and ws["A19"].number_format == "mmm yyyy"
    assert "EDATE($A19,1)" in ws["B19"].value and ws["D19"].value is None


def test_chart_and_takeaways(built):
    _, _, _, result = built
    ws = openpyxl.load_workbook(result.output_path)["Executive_Summary"]
    assert result.chart == "line" and len(ws._charts) == 1
    tk = int(result.takeaways_range.split("!A")[1].split(":")[0])
    assert ws[f"A{tk}"].value == "Key Takeaways"
    bullets = [ws[f"A{tk + i}"].value for i in (1, 2, 3)]
    assert all(is_formula(b) for b in bullets)
    assert f"A{tk + 1}:E{tk + 1}" in {str(r) for r in ws.merged_cells.ranges}


def test_checks_pass(built):
    _, _, _, result = built
    assert result.passed and result.verification.passed
    report = audit_workbook(result.output_path)
    assert not {"CRITICAL", "HIGH"} & set(report.counts_by_severity)
    assert json_size(result) < MAX_JSON_BYTES


# --------------------------------------------------------------------------- live values (LibreOffice)


@needs_soffice
def test_values_match_the_data(built):
    _, rows, _, result = built
    ws = recalc(result.output_path)["Executive_Summary"]
    total = sum(r[3] for r in rows)
    west = sum(r[3] for r in rows if r[1] == "West")
    assert ws["A5"].value == pytest.approx(total) and ws["B5"].value == len(rows)
    assert ws["C5"].value == pytest.approx(total / len(rows))
    assert ws["D5"].value == pytest.approx(west) and ws["E5"].value == pytest.approx(west / total)

    sums: dict[str, float] = defaultdict(float)
    counts: dict[str, int] = defaultdict(int)
    for r in rows:
        sums[group_key(r[1])] += r[3]
        counts[group_key(r[1])] += 1
    for r in range(9, 14):
        key = str(ws[f"A{r}"].value).casefold()
        assert ws[f"B{r}"].value == pytest.approx(sums[key]), key  # wildcards, ~ and blanks match exactly
        assert ws[f"C{r}"].value == counts[key]
    assert ws["B15"].value == pytest.approx(total) and ws["C15"].value == len(rows)
    assert ws["E15"].value == pytest.approx(1)

    by_month: dict[tuple[int, int], float] = defaultdict(float)
    for i, r in enumerate(rows):
        if i != 3:  # row 5 holds the text date
            by_month[(r[0].year, r[0].month)] += r[3]
    for r in range(19, 30):
        d = ws[f"A{r}"].value
        assert ws[f"B{r}"].value == pytest.approx(by_month[(d.year, d.month)])


@needs_soffice
def test_live_takeaways_text(built):
    _, rows, _, result = built
    ws = recalc(result.output_path)["Executive_Summary"]
    tk = int(result.takeaways_range.split("!A")[1].split(":")[0])
    first = ws[f"A{tk + 1}"].value
    assert first.startswith("• Total Amount is $") and f"across {len(rows)} rows" in first
    assert ws[f"A{tk + 2}"].value.startswith("• Largest Region: ")
    assert "on the prior month" in ws[f"A{tk + 3}"].value


@needs_soffice
def test_numeric_groups_and_data_changes_flow_through(tmp_path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Year", "Sales"])
    for year, amount in [(2024, 10), (2025, 20), (2024, 5), (2026.0, 7)]:
        ws.append([year, amount])
    path = tmp_path / "years.xlsx"
    wb.save(path)
    result = build_executive_summary(path, "Data", None, "Year", "Sales", value_format="integer")
    out = openpyxl.load_workbook(result.output_path)
    summary = out["Executive_Summary"]
    assert [summary[f"A{r}"].value for r in (9, 10, 11)] == ["2025", "2024", "2026"]  # text labels
    out["Data"]["B2"] = 1000  # edit the data in a copy: the summary must follow
    edited = safe_save(out, result.output_path, suffix="_edit")
    calc = recalc(edited)["Executive_Summary"]
    assert calc["A5"].value == 1032 and calc["B10"].value == 1005 and calc["B12"].value == 1032
    assert result.chart == "bar"


# --------------------------------------------------------------------------- options and errors


def test_user_bullets_and_bar_chart(sales):
    path, _ = sales
    result = build_executive_summary(path, "Sales Data", KPIS[:3], "B", "D",
                                     commentary_bullets=["Margins held steady.", "=\"Live: \"&TEXT(A5,\"0\")"],
                                     chart_type="bar", period="quarter", date_col="A")
    ws = openpyxl.load_workbook(result.output_path)["Executive_Summary"]
    tk = int(result.takeaways_range.split("!A")[1].split(":")[0])
    assert ws[f"A{tk + 1}"].value == "• Margins held steady."
    assert ws[f"A{tk + 2}"].value == '="Live: "&TEXT(A5,"0")'
    assert result.chart == "bar" and result.periods == 4


def test_criteria_kpis(sales):
    path, _ = sales
    result = build_executive_summary(path, "Sales Data", [
        {"label": "Big orders", "kind": "countifs", "criteria": [{"column": "Amount", "op": ">=", "value": 250}]},
        {"label": "Widget avg", "kind": "averageifs", "criteria": [{"column": "Product", "value": "Widget"}]},
        {"label": "Units", "kind": "sum", "column": "Units", "format": "integer"},
    ], "Product", "Amount")
    f = [k.formula for k in result.kpis]
    assert f[0] == "=COUNTIFS('Sales Data'!$D$2:$D$161,\">=250\")"
    assert f[1].startswith("=IFERROR(SUMIFS(") and "COUNTIFS(" in f[1]
    assert f[2] == "=SUM('Sales Data'!$E$2:$E$161)"


@pytest.mark.parametrize(
    "kpis, group, message",
    [
        (KPIS[:2], "Region", "3 to 5"),
        (KPIS + [{"label": "Six"}], "Region", "3 to 5"),
        ([{"label": "A"}, {"label": "a"}, {"label": "B"}], "Region", "unique"),
        (KPIS[:3], "Territory", "not found"),
        (KPIS[:2] + [{"label": "R", "kind": "ratio", "numerator": "Revenue", "denominator": "Nope"}], "Region",
         "numerator and denominator"),
        (KPIS[:2] + [{"label": "S", "kind": "sumifs"}], "Region", "needs criteria"),
    ],
)
def test_bad_inputs(sales, kpis, group, message):
    path, _ = sales
    with pytest.raises(ValueError, match=message):
        build_executive_summary(path, "Sales Data", kpis, group, "Amount")


def test_existing_summary_sheet_refused(sales):
    path, _ = sales
    result = build_executive_summary(path, "Sales Data", None, "Region", "Amount")
    with pytest.raises(ValueError, match="already has"):
        build_executive_summary(result.output_path, "Sales Data", None, "Region", "Amount")


def test_header_row_detection_with_title_rows(tmp_path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Export"
    ws["A1"] = "Quarterly export"
    ws.append([])
    ws.append(["Team", "Cost"])
    for team, cost in [("Ops", 5), ("Eng", 9), ("Ops", 1)]:
        ws.append([team, cost])
    path = tmp_path / "titled.xlsx"
    wb.save(path)
    result = build_executive_summary(path, "Export", None, "team", "cost")
    assert result.data_range == "Export!A3:B6" and result.data_rows == 3
    assert result.kpis[0].formula == "=SUM('Export'!$B$4:$B$6)"
