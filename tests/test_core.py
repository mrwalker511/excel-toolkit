"""Wave 1 core tests: profiler token budget, copy-on-write safety, error detection."""

from __future__ import annotations

import hashlib
import json
from pathlib import Path

import openpyxl
import pytest

from excel_toolkit import verifier
from excel_toolkit._util import MAX_JSON_BYTES, json_size
from excel_toolkit.models import (
    CellIssue,
    DiffLog,
    SheetProfile,
    VerificationResult,
    WorkbookManifest,
)
from excel_toolkit.profiler import profile_workbook
from excel_toolkit.verifier import SourceMutationError, diff_workbooks, safe_save, verify_workbook

from conftest import build_huge_workbook

HAS_SOFFICE = verifier.soffice_path() is not None
needs_soffice = pytest.mark.skipif(not HAS_SOFFICE, reason="LibreOffice soffice not installed")


def sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def edit_copy(source: Path, edits: dict[tuple[str, str], object], suffix: str = "_v2") -> Path:
    """Open the source, apply edits in memory, and write through safe_save()."""
    wb = openpyxl.load_workbook(source)
    for (sheet, cell), value in edits.items():
        wb[sheet][cell] = value
    return safe_save(wb, source, suffix=suffix)


# --------------------------------------------------------------------------- profiler


class TestProfiler:
    def test_manifest_structure(self, sales_xlsx: Path) -> None:
        m = profile_workbook(sales_xlsx)
        assert isinstance(m, WorkbookManifest)
        assert m.sheet_count == 3 and [s.name for s in m.sheets] == ["Sales", "Summary", "Empty"]
        assert m.defined_names == ["TaxRate"]
        assert m.has_cached_values is False  # openpyxl never stores formula results

        sales = m.sheets[0]
        assert sales.bounding_box == "A1:G21"
        assert sales.header_row == 1
        assert [c.header for c in sales.columns][:5] == ["Date", "Region", "Units", "Price", "Revenue"]
        types = {c.header: c.inferred_type for c in sales.columns}
        assert types["Date"] == "datetime"
        assert types["Region"] == "str"
        assert types["Units"] == "int"
        assert types["Price"] == "float"
        assert types["Revenue"] == "formula"
        note = next(c for c in sales.columns if c.header == "Note")
        assert note.null_pct == 50.0
        revenue = next(c for c in sales.columns if c.header == "Revenue")
        assert revenue.formula_ratio == 1.0

    def test_formula_patterns_collapse_to_r1c1(self, sales_xlsx: Path) -> None:
        sales = profile_workbook(sales_xlsx).sheets[0]
        assert sales.formula_count == 20
        assert sales.formula_patterns == {"=RC[-2]*RC[-1]": 20}
        assert 0 < sales.formula_ratio < 1

    def test_error_counts_and_samples(self, sales_xlsx: Path) -> None:
        m = profile_workbook(sales_xlsx)
        sales, summary, empty = m.sheets
        assert sales.error_counts == {"#N/A": 1}
        assert 1 <= len(sales.sample_rows) <= 5
        assert sales.sample_rows[0][1] == "North"
        assert summary.header_row is None or summary.formula_count == 2
        assert empty.bounding_box is None and empty.n_rows == 0

    def test_small_workbook_needs_no_reduction(self, sales_xlsx: Path) -> None:
        m = profile_workbook(sales_xlsx)
        assert m.budget_actions == []
        assert len(m.sheets[0].sample_rows) == 5

    def test_token_budget_on_huge_workbook(self, huge_xlsx: Path) -> None:
        m = profile_workbook(huge_xlsx)
        size = json_size(m)
        assert size <= MAX_JSON_BYTES, f"manifest is {size} bytes"
        assert m.approx_tokens <= 2000
        assert m.budget_actions, "a reduction should have been applied"
        assert all(len(s.sample_rows) <= 5 for s in m.sheets)
        # No raw dump: far fewer cells reported than exist.
        reported = sum(len(r) for s in m.sheets for r in s.sample_rows)
        assert reported < 8 * 60 * 300 / 100

    def test_token_budget_with_many_sheets(self, tmp_path: Path) -> None:
        path = build_huge_workbook(tmp_path / "many.xlsx", sheets=60, cols=12, rows=10)
        m = profile_workbook(path)
        assert json_size(m) <= MAX_JSON_BYTES
        assert m.sheet_count == 60
        assert len(m.sheets) + m.sheets_truncated == 60

    def test_custom_budget_is_respected(self, sales_xlsx: Path) -> None:
        m = profile_workbook(sales_xlsx, max_json_bytes=1500)
        assert json_size(m) <= 1500
        assert m.budget_actions

    def test_profiling_never_touches_source(self, sales_xlsx: Path) -> None:
        before = sha(sales_xlsx)
        profile_workbook(sales_xlsx)
        assert sha(sales_xlsx) == before


# --------------------------------------------------------------------------- safe_save


class TestSafeSave:
    def test_copy_on_write(self, sales_xlsx: Path) -> None:
        before = sha(sales_xlsx)
        out = edit_copy(sales_xlsx, {("Sales", "C2"): 999})
        assert out.name == "sales_v2.xlsx" and out.exists()
        assert sha(sales_xlsx) == before
        assert openpyxl.load_workbook(sales_xlsx)["Sales"]["C2"].value == 10
        assert openpyxl.load_workbook(out)["Sales"]["C2"].value == 999

    def test_never_overwrites_existing_output(self, sales_xlsx: Path) -> None:
        first = edit_copy(sales_xlsx, {("Sales", "C2"): 1})
        second = edit_copy(sales_xlsx, {("Sales", "C2"): 2})
        assert first != second and second.name == "sales_v2_2.xlsx"
        assert openpyxl.load_workbook(first)["Sales"]["C2"].value == 1

    def test_empty_suffix_rejected(self, sales_xlsx: Path) -> None:
        wb = openpyxl.load_workbook(sales_xlsx)
        before = sha(sales_xlsx)
        with pytest.raises(ValueError):
            safe_save(wb, sales_xlsx, suffix="")
        assert sha(sales_xlsx) == before

    def test_detects_source_mutation(self, sales_xlsx: Path, monkeypatch: pytest.MonkeyPatch) -> None:
        wb = openpyxl.load_workbook(sales_xlsx)
        real_save = wb.save

        def sneaky_save(target):  # simulates a buggy writer that also touches the source
            real_save(target)
            sales_xlsx.write_bytes(sales_xlsx.read_bytes() + b"\0")

        monkeypatch.setattr(wb, "save", sneaky_save)
        with pytest.raises(SourceMutationError):
            safe_save(wb, sales_xlsx)

    def test_output_dir_and_no_temp_leftovers(self, sales_xlsx: Path, tmp_path: Path) -> None:
        wb = openpyxl.load_workbook(sales_xlsx)
        out = safe_save(wb, sales_xlsx, suffix="_edit", output_dir=tmp_path / "out")
        assert out.parent == tmp_path / "out" and out.name == "sales_edit.xlsx"
        assert not list((tmp_path / "out").glob(".safe_save_*"))

    def test_live_formulas_survive_save(self, sales_xlsx: Path) -> None:
        # CLAUDE.md rules 3 and 5: assert formula strings with data_only=False.
        out = edit_copy(sales_xlsx, {("Summary", "B3"): "=B1*TaxRate"})
        ws = openpyxl.load_workbook(out, data_only=False)["Summary"]
        assert ws["B1"].value == "=SUM(Sales!E2:E21)"
        assert ws["B3"].value == "=B1*TaxRate"


# --------------------------------------------------------------------------- verify_workbook


class TestVerifyStatic:
    def test_clean_edit_passes(self, sales_xlsx: Path) -> None:
        out = edit_copy(sales_xlsx, {("Sales", "C2"): 42, ("Summary", "B3"): "=MAX(Sales!C2:C21)"})
        res = verify_workbook(sales_xlsx, out, recalc=False)
        assert isinstance(res, VerificationResult)
        assert res.mode == "static" and res.passed
        assert res.original_error_count == 1  # the pre-existing #N/A is not "new"
        assert res.new_issue_count == 0

    def test_detects_new_errors(self, sales_xlsx: Path) -> None:
        out = edit_copy(sales_xlsx, {
            ("Summary", "B3"): "=B1/0",
            ("Summary", "B4"): "=Missing!A1",
            ("Summary", "B5"): "=SUM(#REF!)",
            ("Summary", "B6"): "#VALUE!",
            ("Summary", "B7"): '="Hello!"&B1',  # text inside quotes must not be flagged
        })
        res = verify_workbook(sales_xlsx, out, recalc=False)
        assert not res.passed
        found = {i.cell: i.error for i in res.new_issues}
        assert found == {"B3": "#DIV/0!", "B4": "#REF!", "B5": "#REF!", "B6": "#VALUE!"}
        assert {i.detected_by for i in res.new_issues} == {"static", "literal"}

    def test_resolved_errors_counted(self, sales_xlsx: Path) -> None:
        out = edit_copy(sales_xlsx, {("Sales", "G2"): "fixed"})
        res = verify_workbook(sales_xlsx, out, recalc=False)
        assert res.passed and res.resolved_error_count == 1 and res.modified_error_count == 0

    def test_fallback_when_soffice_missing(self, sales_xlsx: Path, monkeypatch: pytest.MonkeyPatch) -> None:
        monkeypatch.setattr(verifier, "soffice_path", lambda: None)
        out = edit_copy(sales_xlsx, {("Summary", "B3"): "=B1/0"})
        res = verify_workbook(sales_xlsx, out)  # recalc="auto"
        assert res.mode == "static" and res.soffice_available is False
        assert not res.passed

    def test_result_json_stays_small(self, sales_xlsx: Path) -> None:
        edits = {("Summary", f"C{r}"): "=1/0" for r in range(1, 301)}
        out = edit_copy(sales_xlsx, edits)
        res = verify_workbook(sales_xlsx, out, recalc=False)
        assert res.new_issue_count == 300 and len(res.new_issues) == verifier.MAX_ISSUES
        assert json_size(res) <= MAX_JSON_BYTES


@needs_soffice
class TestVerifyLibreOffice:
    def test_recalc_catches_runtime_errors(self, sales_xlsx: Path) -> None:
        # None of these can be seen from formula text alone.
        out = edit_copy(sales_xlsx, {
            ("Summary", "B3"): 0,
            ("Summary", "B4"): "=B1/B3",
            ("Summary", "B5"): "=NOTAFUNCTION(1)",
            ("Summary", "B6"): '=VALUE("abc")',
            ("Summary", "B7"): "=ASIN(2)",  # #NUM! in both Excel and LibreOffice
            ("Summary", "B8"): '=VLOOKUP("Nowhere",Sales!B2:C21,2,FALSE)',
        })
        res = verify_workbook(sales_xlsx, out)
        assert res.mode == "libreoffice" and res.soffice_available
        found = {i.cell: i.error for i in res.new_issues}
        assert found == {"B4": "#DIV/0!", "B5": "#NAME?", "B6": "#VALUE!", "B7": "#NUM!", "B8": "#N/A"}
        assert all(i.detected_by == "recalc" for i in res.new_issues)

    def test_recalc_clean_edit_passes_and_source_untouched(self, sales_xlsx: Path) -> None:
        before = sha(sales_xlsx)
        out = edit_copy(sales_xlsx, {("Sales", "C2"): 100})
        res = verify_workbook(sales_xlsx, out)
        assert res.passed and res.mode == "libreoffice"
        assert sha(sales_xlsx) == before

    def test_recalculate_produces_values(self, sales_xlsx: Path, tmp_path: Path) -> None:
        calc = verifier.recalculate(sales_xlsx, tmp_path / "calc")
        total = openpyxl.load_workbook(calc, data_only=True)["Summary"]["B1"].value
        expected = sum((10 + i) * round(2.5 + i * 0.25, 2) for i in range(20))
        assert total == pytest.approx(expected)


# --------------------------------------------------------------------------- models & diff


def test_diff_log(sales_xlsx: Path) -> None:
    out = edit_copy(sales_xlsx, {("Sales", "C2"): 11, ("Summary", "B1"): "=SUM(Sales!E2:E20)", ("Summary", "C1"): "new"})
    log = diff_workbooks(sales_xlsx, out)
    assert isinstance(log, DiffLog)
    kinds = {(c.sheet, c.cell): c.kind for c in log.changes}
    assert kinds == {("Sales", "C2"): "value", ("Summary", "B1"): "formula", ("Summary", "C1"): "added"}
    assert json_size(log) <= MAX_JSON_BYTES


def test_models_round_trip_and_forbid_extras() -> None:
    issue = CellIssue(sheet="S", cell="A1", error="#REF!", detected_by="static")
    assert CellIssue.model_validate_json(issue.model_dump_json()) == issue
    with pytest.raises(ValueError):
        CellIssue(sheet="S", cell="A1", error="#BOGUS!", detected_by="static")
    with pytest.raises(ValueError):
        SheetProfile(name="S", bounding_box=None, n_rows=0, n_cols=0, surprise=1)
    with pytest.raises(ValueError):
        SheetProfile(name="S", bounding_box=None, n_rows=0, n_cols=0, sample_rows=[[1]] * 6)
    for model in (SheetProfile, WorkbookManifest, CellIssue, VerificationResult, DiffLog):
        json.dumps(model.model_json_schema())
