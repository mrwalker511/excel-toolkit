"""Model Health Auditor tests."""

from __future__ import annotations

import hashlib
from pathlib import Path

import openpyxl
import pytest

from excel_toolkit import verifier
from excel_toolkit._util import MAX_JSON_BYTES, json_size
from excel_toolkit.skills import auditor
from excel_toolkit.skills.auditor import annotate_workbook, audit_workbook, find_issues

HAS_SOFFICE = verifier.soffice_path() is not None
needs_soffice = pytest.mark.skipif(not HAS_SOFFICE, reason="LibreOffice soffice not installed")


def sha(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def build_model(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Model"
    ws.append(["Item", "Units", "Price", "Revenue"])
    for r in range(2, 10):
        ws.append([f"item{r}", r, 2.5, f"=B{r}*C{r}"])
    ws["D6"] = 99                   # AUD001 hardcoded override inside a formula column
    ws["D8"] = "=B8*C7"             # AUD002 inconsistent pattern
    ws["D10"] = "=SUM(D2:D9)"       # edge total: allowed
    ws["F1"] = "Growth"
    ws["G1"] = 100                  # seed value: allowed
    ws["H1"] = "=G1*1.1"
    ws["I1"] = "=H1*1.1"
    ws["J1"] = "=I1*1.1"
    ws["K1"] = "=J1*1.1"
    ws["L1"] = 130                  # AUD001 in a row
    ws["M1"] = "=L1*1.1"
    other = wb.create_sheet("Checks")
    other["A1"] = "=OFFSET(Model!A1,1,0)"     # AUD004 MEDIUM
    other["A2"] = "=TODAY()"                  # AUD004 LOW
    other["A3"] = "=[1]Prices!A1*2"           # AUD005 HIGH
    other["A4"] = "=Model!B2/0"               # AUD003 CRITICAL (needs values)
    other["A5"] = "#N/A"                      # AUD003 HIGH (typed)
    other["A6"] = "=SUM(#REF!)"               # AUD003 CRITICAL (static)
    wb.save(path)
    return path


def build_clean(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Units", "Price", "Revenue"])
    for r in range(2, 8):
        ws.append([r, 3.0, f"=A{r}*B{r}"])
    ws["C8"] = "=SUM(C2:C7)"
    wb.save(path)
    return path


@pytest.fixture
def model(tmp_path: Path) -> Path:
    return build_model(tmp_path / "model.xlsx")


def by_cell(report) -> dict[tuple[str, str], list[tuple[str, str]]]:
    out: dict = {}
    for i in report.issues:
        out.setdefault((i.sheet, i.cell), []).append((i.rule_id, i.severity))
    return out


class TestRules:
    def test_static_rules(self, model: Path) -> None:
        r = audit_workbook(model, recalc=False)
        cells = by_cell(r)
        assert cells[("Model", "D6")] == [("AUD001", "HIGH")]
        assert cells[("Model", "L1")] == [("AUD001", "HIGH")]
        assert cells[("Model", "D8")] == [("AUD002", "MEDIUM")]
        assert cells[("Checks", "A1")] == [("AUD004", "MEDIUM")]
        assert cells[("Checks", "A2")] == [("AUD004", "LOW")]
        assert ("AUD005", "HIGH") in cells[("Checks", "A3")]
        assert cells[("Checks", "A5")] == [("AUD003", "HIGH")]
        assert cells[("Checks", "A6")] == [("AUD003", "CRITICAL")]
        assert r.values_source == "none"

    def test_allowed_patterns_not_flagged(self, model: Path) -> None:
        cells = by_cell(audit_workbook(model, recalc=False))
        assert ("Model", "G1") not in cells  # leading seed
        assert ("Model", "D10") not in cells  # edge SUM total
        assert ("Model", "B2") not in cells  # input column

    def test_clean_model_has_no_issues(self, tmp_path: Path) -> None:
        r = audit_workbook(build_clean(tmp_path / "clean.xlsx"), recalc=False)
        assert r.issue_count == 0 and r.issues == []

    def test_issue_fields(self, model: Path) -> None:
        r = audit_workbook(model, recalc=False)
        d6 = next(i for i in r.issues if i.cell == "D6")
        assert d6.value == 99 and d6.formula is None and d6.rule == "hardcoded_override"
        d8 = next(i for i in r.issues if i.cell == "D8")
        assert d8.formula == "=B8*C7" and "=RC[-2]*RC[-1]" in d8.message

    def test_deterministic_and_sorted(self, model: Path) -> None:
        a = audit_workbook(model, recalc=False)
        b = audit_workbook(model, recalc=False)
        assert a.model_dump_json() == b.model_dump_json()
        ranks = [auditor.SEVERITY_RANK[i.severity] for i in a.issues]
        assert ranks == sorted(ranks)

    def test_counts(self, model: Path) -> None:
        r = audit_workbook(model, recalc=False)
        assert sum(r.counts_by_severity.values()) == r.issue_count
        assert sum(r.counts_by_rule.values()) == r.issue_count
        assert set(r.counts_by_rule) == {"AUD001", "AUD002", "AUD003", "AUD004", "AUD005"}

    def test_report_stays_under_budget(self, tmp_path: Path) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        for r in range(1, 400):
            ws[f"A{r}"] = "=NOW()+INDIRECT(\"B1\")"
        path = tmp_path / "big.xlsx"
        wb.save(path)
        rep = audit_workbook(path, recalc=False)
        assert rep.issue_count == 399
        assert json_size(rep) <= MAX_JSON_BYTES
        assert len(rep.issues) < rep.issue_count and rep.notes

    def test_source_untouched(self, model: Path) -> None:
        before = sha(model)
        audit_workbook(model, recalc=False)
        assert sha(model) == before


@needs_soffice
class TestErrorValues:
    def test_recalc_finds_runtime_errors(self, model: Path) -> None:
        r = audit_workbook(model)
        assert r.values_source == "libreoffice"
        assert ("AUD003", "CRITICAL") in by_cell(r)[("Checks", "A4")]

    def test_cached_values_are_used(self, model: Path, tmp_path: Path) -> None:
        calc = verifier.recalculate(model, tmp_path / "calc")  # a file with stored results
        r = audit_workbook(calc, recalc=False)
        assert r.values_source == "cached"
        assert ("AUD003", "CRITICAL") in by_cell(r)[("Checks", "A4")]

    def test_no_soffice_falls_back(self, model: Path, monkeypatch: pytest.MonkeyPatch) -> None:
        monkeypatch.setattr(verifier, "soffice_path", lambda: None)
        r = audit_workbook(model)
        assert r.values_source == "none"
        assert ("Checks", "A4") not in by_cell(r)


class TestAnnotate:
    def test_highlights_and_comments_without_changing_formulas(self, model: Path) -> None:
        before = sha(model)
        report = audit_workbook(model, recalc=False)
        out = annotate_workbook(model, report)
        assert out.name == "model_audited.xlsx"
        assert sha(model) == before

        src = openpyxl.load_workbook(model, data_only=False)
        dst = openpyxl.load_workbook(out, data_only=False)
        for ws in src.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    assert dst[ws.title][c.coordinate].value == c.value

        d6 = dst["Model"]["D6"]
        assert d6.fill.fgColor.rgb == "FFFFF59D"
        assert "AUD001" in d6.comment.text and "HIGH" in d6.comment.text
        assert dst["Model"]["B2"].comment is None
        assert dst["Model"]["B2"].fill.fgColor.rgb != "FFFFF59D"

    def test_defaults_to_all_issues(self, tmp_path: Path) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        for r in range(1, 60):
            ws[f"A{r}"] = "=TODAY()"
        path = tmp_path / "many.xlsx"
        wb.save(path)
        out = annotate_workbook(path)  # issues=None -> every issue, not just the capped report
        ws2 = openpyxl.load_workbook(out)["Sheet"]
        assert all(ws2[f"A{r}"].comment is not None for r in range(1, 60))

    def test_accepts_dicts_and_keeps_existing_comment(self, tmp_path: Path) -> None:
        from openpyxl.comments import Comment

        wb = openpyxl.Workbook()
        wb.active["A1"] = 5
        wb.active["A1"].comment = Comment("Owner note", "Matt")
        path = tmp_path / "c.xlsx"
        wb.save(path)
        out = annotate_workbook(path, [{
            "rule_id": "AUD001", "rule": "hardcoded_override", "severity": "HIGH",
            "sheet": "Sheet", "cell": "A1", "message": "test",
        }])
        text = openpyxl.load_workbook(out)["Sheet"]["A1"].comment.text
        assert text.startswith("Owner note") and "AUD001" in text

    def test_find_issues_is_uncapped(self, model: Path) -> None:
        issues, _, _ = find_issues(model, recalc=False)
        assert len(issues) == audit_workbook(model, recalc=False).issue_count
