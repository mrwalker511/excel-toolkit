"""Formula Debugger & Upgrader tests."""

from __future__ import annotations

import hashlib
from pathlib import Path

import openpyxl
import pytest
from openpyxl.workbook.defined_name import DefinedName

from excel_toolkit._util import MAX_JSON_BYTES, json_size
from excel_toolkit.skills.formula_debugger import apply_formula_upgrade, inspect_cell_formula


def sha(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def build_orders(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Orders"
    ws.append(["SKU", "Qty", "Price", "Grade", "Value", "Misc"])
    for sku, qty in [(101, 2), (102, 3), (103, 4), (104, 5)]:
        ws.append([sku, qty, None, None, None, None])
    prices = wb.create_sheet("Price List")
    prices.append(["SKU", "Name", "Price"])
    for i, sku in enumerate([101, "102", 103, 104]):  # one key stored as text
        prices.append([sku, f"Item {i}", 10 + i])
    for r in range(2, 6):
        ws[f"C{r}"] = f"=VLOOKUP(A{r},'Price List'!A2:C5,3,FALSE)"
        ws[f"D{r}"] = f'=IF(B{r}>4,"A",IF(B{r}>3,"B",IF(B{r}>2,"C","D")))'
        ws[f"E{r}"] = f"=B{r}*TaxRate"
    ws["F2"] = '=IF(B2>1,"x","y")'
    ws["F3"] = "=VLOOKUP(A3,'Price List'!$A$2:$C$5,3)"   # approximate match
    ws["F4"] = "=OFFSET(A1,1,0)+[2]Rates!B1+Gone!A1"
    ws["F5"] = 42
    wb.defined_names["TaxRate"] = DefinedName("TaxRate", attr_text="'Price List'!$C$2")
    wb.save(path)
    return path


@pytest.fixture
def orders(tmp_path: Path) -> Path:
    return build_orders(tmp_path / "orders.xlsx")


def codes(insp) -> set[str]:
    return {t.code for t in insp.traps}


class TestInspect:
    def test_precedents_with_cross_sheet_samples(self, orders: Path) -> None:
        insp = inspect_cell_formula(orders, "Orders", "C2")
        assert insp.formula == "=VLOOKUP(A2,'Price List'!A2:C5,3,FALSE)"
        assert insp.functions == ["VLOOKUP"]
        refs = {p.ref: p for p in insp.precedents}
        assert refs["A2"].sample_values == [101] and not refs["A2"].cross_sheet
        table = refs["'Price List'!A2:C5"]
        assert table.cross_sheet and table.sheet == "Price List" and table.cell_count == 12
        assert len(table.sample_values) == 5 and table.anchored == "relative"

    def test_lookup_traps(self, orders: Path) -> None:
        c = codes(inspect_cell_formula(orders, "Orders", "C2"))
        assert {"DEPRECATED_LOOKUP", "MIXED_KEY_TYPES", "NUMBERS_AS_TEXT_KEYS", "UNANCHORED_RANGE"} <= c
        assert "APPROXIMATE_MATCH" not in c

    def test_approximate_match_and_anchored_range(self, orders: Path) -> None:
        c = codes(inspect_cell_formula(orders, "Orders", "F3"))
        assert "APPROXIMATE_MATCH" in c and "UNANCHORED_RANGE" not in c

    def test_suggestions_are_anchored(self, orders: Path) -> None:
        insp = inspect_cell_formula(orders, "Orders", "C2")
        assert insp.suggested_formula == "=_xlfn.XLOOKUP(A2,'Price List'!$A$2:$A$5,'Price List'!$C$2:$C$5)"
        assert insp.alternative_formula == "=INDEX('Price List'!$C$2:$C$5,MATCH(A2,'Price List'!$A$2:$A$5,0))"
        approx = inspect_cell_formula(orders, "Orders", "F3")
        assert approx.suggested_formula.endswith(",,-1)")
        assert "MATCH(A3,'Price List'!$A$2:$A$5,1)" in approx.alternative_formula

    def test_nested_if_threshold(self, orders: Path) -> None:
        deep = inspect_cell_formula(orders, "Orders", "D2")
        assert deep.if_nesting_depth == 3 and "NESTED_IF" in codes(deep)
        shallow = inspect_cell_formula(orders, "Orders", "F2")
        assert shallow.if_nesting_depth == 1 and "NESTED_IF" not in codes(shallow)

    def test_defined_name_resolves(self, orders: Path) -> None:
        insp = inspect_cell_formula(orders, "Orders", "E2")
        rate = next(p for p in insp.precedents if p.ref == "TaxRate")
        assert rate.exists and rate.sheet == "Price List" and rate.address == "$C$2"
        assert rate.sample_values == [10] and rate.anchored == "absolute"

    def test_volatile_external_and_broken(self, orders: Path) -> None:
        insp = inspect_cell_formula(orders, "Orders", "F4")
        assert {"VOLATILE_FUNCTION", "EXTERNAL_LINK", "BROKEN_REFERENCE"} <= codes(insp)
        ext = next(p for p in insp.precedents if p.external)
        assert ext.exists is False and ext.sample_values == []

    def test_constant_cell(self, orders: Path) -> None:
        insp = inspect_cell_formula(orders, "Orders", "F5")
        assert insp.formula is None and insp.cached_value == 42 and insp.traps == []

    def test_unknown_sheet(self, orders: Path) -> None:
        with pytest.raises(KeyError):
            inspect_cell_formula(orders, "Nope", "A1")

    def test_budget_with_many_precedents(self, tmp_path: Path) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        for r in range(1, 60):
            ws[f"A{r}"] = f"long text value number {r} " * 3
        ws["B1"] = "=" + "&".join(f"A{r}" for r in range(1, 60))
        path = tmp_path / "wide.xlsx"
        wb.save(path)
        insp = inspect_cell_formula(path, "Sheet", "B1")
        assert json_size(insp) <= MAX_JSON_BYTES
        assert insp.precedents_truncated >= 39


class TestUpgrade:
    def test_fill_down_and_verify(self, orders: Path) -> None:
        before = sha(orders)
        res = apply_formula_upgrade(
            orders, "Orders", "C2",
            "=INDEX('Price List'!$C$2:$C$5,MATCH(A2,'Price List'!$A$2:$A$5,0))", fill_down_to=5,
        )
        assert sha(orders) == before
        assert res.cells_written == ["C2", "C3", "C4", "C5"] and res.cells_written_count == 4
        assert res.old_formula == "=VLOOKUP(A2,'Price List'!A2:C5,3,FALSE)"
        ws = openpyxl.load_workbook(res.output_path, data_only=False)["Orders"]
        assert ws["C5"].value == "=INDEX('Price List'!$C$2:$C$5,MATCH(A5,'Price List'!$A$2:$A$5,0))"
        assert ws["D2"].value.startswith("=IF(")  # untouched neighbour
        assert res.passed and res.verification.new_issue_count == 0
        assert Path(res.output_path).name == "orders_upgraded.xlsx"

    def test_fill_down_to_coordinate(self, orders: Path) -> None:
        res = apply_formula_upgrade(orders, "Orders", "E2", "=B2*TaxRate*2", fill_down_to="E4", recalc=False)
        assert res.cells_written == ["E2", "E3", "E4"]
        ws = openpyxl.load_workbook(res.output_path)["Orders"]
        assert ws["E4"].value == "=B4*TaxRate*2" and ws["E5"].value == "=B5*TaxRate"

    def test_bad_upgrade_fails_verification(self, orders: Path) -> None:
        res = apply_formula_upgrade(orders, "Orders", "E2", "=B2/0", recalc=False)
        assert not res.passed
        assert [(i.cell, i.error) for i in res.verification.new_issues] == [("E2", "#DIV/0!")]

    @pytest.mark.parametrize("bad", ["42", "123.5", "", "SUM(A1)"])
    def test_rejects_static_values(self, orders: Path, bad: str) -> None:
        with pytest.raises(ValueError):
            apply_formula_upgrade(orders, "Orders", "C2", bad)

    def test_rejects_bad_fill_target(self, orders: Path) -> None:
        with pytest.raises(ValueError):
            apply_formula_upgrade(orders, "Orders", "C3", "=A3", fill_down_to="D9")
        with pytest.raises(ValueError):
            apply_formula_upgrade(orders, "Orders", "C3", "=A3", fill_down_to=2)
