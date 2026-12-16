"""Scenario & Sensitivity Builder tests (CLAUDE.md rule 5: formulas asserted with data_only=False)."""

from __future__ import annotations

import hashlib
import tempfile
from pathlib import Path

import openpyxl
import pytest
from openpyxl.workbook.defined_name import DefinedName

from excel_toolkit import verifier
from excel_toolkit._util import MAX_JSON_BYTES, is_formula, json_size
from excel_toolkit.skills import audit_workbook
from excel_toolkit.skills._build import typed_numbers
from excel_toolkit.skills.scenario_builder import (
    UnsupportedFormula,
    build_scenario_model,
    detect_driver_candidates,
)
from excel_toolkit.verifier import safe_save

HAS_SOFFICE = verifier.soffice_path() is not None
needs_soffice = pytest.mark.skipif(not HAS_SOFFICE, reason="LibreOffice soffice not installed")

PRICE, UNITS, GROWTH, UNIT_COST, FIXED, TAX = 25.0, 1000.0, 0.05, 12.0, 5000.0, 0.2


def sha(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def profit(price=PRICE, units=UNITS, growth=GROWTH, cost=UNIT_COST, fixed=FIXED, tax=TAX) -> float:
    total = 0.0
    u = units
    for _ in range(3):
        total += u * price - u * cost - fixed
        u *= 1 + growth
    return total * (1 - tax)


def build_model(path: Path) -> Path:
    """Inputs block B2:B6, a 3-year projection, a SUM total, a named tax rate and a data column."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Model"
    for r, (label, value) in enumerate(
        [("Price", PRICE), ("Units", UNITS), ("Growth", GROWTH), ("Unit cost", UNIT_COST), ("Fixed costs", FIXED)],
        start=2,
    ):
        ws[f"A{r}"], ws[f"B{r}"] = label, value
    ws["B2"].number_format = '"$"#,##0.00'
    ws["B4"].number_format = "0.0%"
    ws["A7"], ws["B7"] = "Tax rate", TAX
    ws["A9"] = "Units"
    ws["B9"], ws["C9"], ws["D9"] = "=$B$3", "=B9*(1+$B$4)", "=C9*(1+$B$4)"
    for r, label, f in ((10, "Revenue", "{c}9*$B$2"), (11, "COGS", "{c}9*$B$5"), (12, "Profit", "{c}10-{c}11-$B$6")):
        ws[f"A{r}"] = label
        for c in "BCD":
            ws[f"{c}{r}"] = "=" + f.format(c=c)
    ws["A14"], ws["B14"] = "Total profit", "=SUM(B12:D12)*(1-TaxRate)"
    ws["B14"].number_format = '"$"#,##0'
    # A data column that only feeds a SUM: not a driver.
    ws["F1"] = "Monthly volumes"
    for r in range(2, 8):
        ws[f"F{r}"] = 100 + r
    ws["F8"] = "=SUM(F2:F7)"
    wb.defined_names["TaxRate"] = DefinedName("TaxRate", attr_text="Model!$B$7")
    report = wb.create_sheet("Report")
    report["A1"], report["B1"] = "Profit after tax", "=Model!B14"
    wb.save(path)
    return path


UPSIDE = profit(PRICE * 1.1, UNITS * 1.1, GROWTH * 1.1, UNIT_COST * 0.9, FIXED * 0.9, TAX * 0.9)
DOWNSIDE = profit(PRICE * 0.9, UNITS * 0.9, GROWTH * 0.9, UNIT_COST * 1.1, FIXED * 1.1, TAX * 1.1)


@pytest.fixture()
def model(tmp_path: Path) -> Path:
    return build_model(tmp_path / "model.xlsx")


@pytest.fixture()
def built(model: Path):
    src_hash = sha(model)
    result = build_scenario_model(
        model, "Model",
        ["B2", "B3", "B4", {"cell": "B5", "higher_is_better": False}, {"cell": "B6", "higher_is_better": False},
         {"cell": "B7", "higher_is_better": False}],
        "B14",
        {"row_driver": "B2", "col_driver": "B3"},
    )
    return model, src_hash, result


def recalc(path: Path) -> openpyxl.Workbook:
    out = verifier.recalculate(path, tempfile.mkdtemp(prefix="xltk_test_"))
    return openpyxl.load_workbook(out, data_only=True)


# --------------------------------------------------------------------------- detection


def test_detect_ranks_inputs_by_fan_out(model: Path):
    scan = detect_driver_candidates(model, "Model")
    cells = [c.cell for c in scan.candidates]
    assert cells[0] == "B3"  # units feed every projection row
    assert set(cells) >= {"B2", "B3", "B4", "B5", "B6"}
    top = scan.candidates[0]
    assert top.label == "Units" and top.value == UNITS and top.total_dependents > top.direct_dependents
    assert "F2" not in cells and scan.skipped_range_only == 6  # data column feeding a SUM
    assert json_size(scan) < MAX_JSON_BYTES


def test_detect_follows_defined_names(model: Path):
    scan = detect_driver_candidates(model, "Model", min_total_dependents=1)
    tax = next(c for c in scan.candidates if c.cell == "B7")
    assert tax.label == "Tax rate" and tax.direct_dependents == 1


def test_detect_unknown_sheet(model: Path):
    with pytest.raises(ValueError, match="not found"):
        detect_driver_candidates(model, "Nope")


# --------------------------------------------------------------------------- structure


def test_source_untouched_and_suffix(built):
    model, src_hash, result = built
    assert sha(model) == src_hash
    assert Path(result.output_path).name == "model_scenarios.xlsx"


def test_assumptions_selector_and_validation(built):
    _, _, result = built
    ws = openpyxl.load_workbook(result.output_path)["Assumptions"]
    assert ws["B2"].value == "Base"
    dvs = ws.data_validations.dataValidation
    assert len(dvs) == 1
    dv = dvs[0]
    assert dv.type == "list" and dv.formula1 == '"Base,Upside,Downside"' and str(dv.sqref) == "B2"
    assert dv.allow_blank is False and dv.showErrorMessage is True
    assert [ws[f"{c}4"].value for c in "CDEF"] == ["Base", "Upside", "Downside", "Active"]


def test_active_column_and_rewiring(built):
    _, _, result = built
    wb = openpyxl.load_workbook(result.output_path)
    ws, model = wb["Assumptions"], wb["Model"]
    for i, cell in enumerate(["B2", "B3", "B4", "B5", "B6", "B7"]):
        r = 5 + i
        assert ws[f"F{r}"].value == f"=INDEX($C{r}:$E{r},MATCH($B$2,$C$4:$E$4,0))"
        assert model[cell].value == f"=Assumptions!$F${r}"
    assert ws["D5"].value == "=C5*(1+0.1)" and ws["E5"].value == "=C5*(1-0.1)"
    assert ws["D8"].value == "=C8*(1-0.1)" and ws["E8"].value == "=C8*(1+0.1)"  # cost: upside is lower
    assert ws["C5"].number_format == '"$"#,##0.00' and ws["F7"].number_format == "0.0%"
    assert result.rewired_cells == [f"Model!B{r}" for r in range(2, 8)]


def test_zero_hardcoded_outputs(built):
    _, _, result = built
    wb = openpyxl.load_workbook(result.output_path)
    ws = wb["Assumptions"]
    assert set(typed_numbers(ws)) == {f"C{r}" for r in range(5, 11)}  # only the Base inputs are typed
    for col in "CDEFGH":
        assert is_formula(ws[f"{col}12"].value)
    grid = ws[result.sensitivity.range.split("!")[1]]
    assert all(is_formula(c.value) for row in grid for c in row)
    assert is_formula(wb["Model"]["B14"].value) and is_formula(wb["Report"]["B1"].value)


def test_sensitivity_layout_and_color_scale(built):
    _, _, result = built
    s = result.sensitivity
    assert s.range == "Assumptions!C17:G21" and s.headers_live
    ws = openpyxl.load_workbook(result.output_path)["Assumptions"]
    assert ws["C16"].value == "=$F$6*(1-0.2)" and ws["G16"].value == "=$F$6*(1+0.2)"
    assert ws["B17"].value == "=$F$5*(1-0.2)" and ws["B16"].value == "=$F$12"
    assert "$B17" in ws["C17"].value and "C$16" in ws["C17"].value and "TaxRate" in ws["C17"].value
    rules = [r for cf in ws.conditional_formatting for r in cf.rules]
    assert len(rules) == 1 and rules[0].type == "colorScale"
    colors = [c.rgb for c in rules[0].colorScale.color]
    assert colors[0].endswith("F8696B") and colors[-1].endswith("63BE7B")


def test_verification_and_audit_pass(built):
    _, _, result = built
    assert result.passed and result.verification.passed
    report = audit_workbook(result.output_path)
    assert not {"CRITICAL", "HIGH"} & set(report.counts_by_severity)
    assert json_size(result) < MAX_JSON_BYTES


# --------------------------------------------------------------------------- live values (LibreOffice)


@needs_soffice
def test_base_values_tie_out(built):
    _, _, result = built
    wb = recalc(Path(result.output_path))
    a = wb["Assumptions"]
    base = profit()
    assert a["G12"].value == pytest.approx(base)
    assert a["C12"].value == pytest.approx(base) and a["F12"].value == pytest.approx(base)
    assert a["H12"].value == pytest.approx(0, abs=1e-6)
    assert a["D12"].value == pytest.approx(UPSIDE)
    assert a["E12"].value == pytest.approx(DOWNSIDE)
    assert wb["Report"]["B1"].value == pytest.approx(base)


@needs_soffice
def test_switching_scenario_moves_the_model(built):
    _, _, result = built
    wb = openpyxl.load_workbook(result.output_path)
    wb["Assumptions"]["B2"] = "Downside"
    switched = safe_save(wb, result.output_path, suffix="_down")
    calc = recalc(switched)
    assert calc["Model"]["B14"].value == pytest.approx(DOWNSIDE)
    assert calc["Model"]["B2"].value == pytest.approx(PRICE * 0.9)
    assert calc["Assumptions"]["H12"].value == pytest.approx(0, abs=1e-6)


@needs_soffice
def test_sensitivity_grid_values(built):
    _, _, result = built
    a = recalc(Path(result.output_path))["Assumptions"]
    offsets = [-0.2, -0.1, 0, 0.1, 0.2]
    for i, ro in enumerate(offsets):
        for j, co in enumerate(offsets):
            got = a.cell(17 + i, 3 + j).value
            assert got == pytest.approx(profit(price=PRICE * (1 + ro), units=UNITS * (1 + co)))
    assert a["E19"].value == pytest.approx(a["B16"].value)  # centre = active output


@needs_soffice
def test_grid_recenters_on_active_scenario(built):
    _, _, result = built
    wb = openpyxl.load_workbook(result.output_path)
    wb["Assumptions"]["B2"] = "Upside"
    calc = recalc(safe_save(wb, result.output_path, suffix="_up"))["Assumptions"]
    assert calc["E19"].value == pytest.approx(calc["F12"].value) == pytest.approx(UPSIDE)
    assert calc["E16"].value == pytest.approx(UNITS * 1.1)


# --------------------------------------------------------------------------- options and edge cases


def test_explicit_values_and_headers(model: Path):
    result = build_scenario_model(
        model, "Model",
        [{"cell": "B2", "upside": 30, "downside": 20, "label": "Unit price"}, "B3"],
        "Report!B1",
        {"row_driver": "B2", "col_driver": "B3", "row_values": [20, 25, 30], "col_values": [800, 1000, 1200],
         "output_higher_is_better": False},
    )
    ws = openpyxl.load_workbook(result.output_path)["Assumptions"]
    assert ws["A5"].value == "Unit price" and ws["D5"].value == 30 and ws["E5"].value == 20
    assert not result.drivers[0].upside_live and result.drivers[1].upside_live
    assert not result.sensitivity.headers_live
    assert [ws.cell(12, c).value for c in (3, 4, 5)] == [800, 1000, 1200]
    rule = [r for cf in ws.conditional_formatting for r in cf.rules][0]
    assert rule.colorScale.color[0].rgb.endswith("63BE7B")  # green on low outputs
    assert result.output_cell == "Report!B1" and result.verification.passed


def test_unsupported_chain_raises_for_sensitivity(tmp_path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "M"
    ws["A1"], ws["B1"] = "Rate", 0.1
    ws["B2"], ws["B3"] = 10, "=B2*(1+B1)"
    ws["B4"] = "=VLOOKUP(10,B2:B3,1,FALSE)+B3"  # range holding a driver-dependent cell, read by a lookup
    path = tmp_path / "lookup.xlsx"
    wb.save(path)
    with pytest.raises(UnsupportedFormula, match="VLOOKUP"):
        build_scenario_model(path, "M", ["B1", "B2"], "B4", {"row_driver": "B1", "col_driver": "B2"})
    result = build_scenario_model(path, "M", ["B1", "B2"], "B4")
    assert result.scenario_outputs is None and any("skipped" in n for n in result.notes)
    out = openpyxl.load_workbook(result.output_path)["Assumptions"]
    assert out["F8"].value == "='M'!$B$4"


@pytest.mark.parametrize(
    "drivers, output, sens, message",
    [
        (["B9"], "B14", None, "typed number"),  # a formula, not an input
        (["B1"], "B14", None, "typed number"),  # empty cell
        (["B2", "B2"], "B14", None, "twice"),
        (["F2"], "B14", None, "does not depend"),
        (["B2"], "B3", None, "must hold a formula"),
        (["B2", "B3"], "B14", {"row_driver": "B2", "col_driver": "B4"}, "must also be one of the drivers"),
        (["B2", "B3"], "B14", {"row_driver": "B2", "col_driver": "B2"}, "different"),
        (["Report!B1"], "B14", None, "must be on"),
    ],
)
def test_bad_inputs(model: Path, drivers, output, sens, message):
    with pytest.raises(ValueError, match=message):
        build_scenario_model(model, "Model", drivers, output, sens)


def test_existing_assumptions_sheet_refused(model: Path):
    wb = openpyxl.load_workbook(model)
    wb.create_sheet("Assumptions")
    path = safe_save(wb, model, suffix="_has")
    with pytest.raises(ValueError, match="already has"):
        build_scenario_model(path, "Model", ["B2"], "B14")


def test_partial_input_block_is_flagged(model: Path):
    result = build_scenario_model(model, "Model", ["B2", "B3", "B4", "B5", "B6"], "B14")
    assert not result.passed and result.verification.passed
    assert result.audit_counts.get("HIGH") == 1
    assert any(n.startswith("B7 still hold") for n in result.notes)


def test_driver_that_misses_the_output_is_noted(model: Path):
    result = build_scenario_model(model, "Model", ["B2", "F2"], "B14")
    assert any("F2 does not feed the output" in n for n in result.notes)
