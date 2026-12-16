"""Two-Sheet Reconciler tests."""

from __future__ import annotations

import hashlib
import random
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest

from excel_toolkit import verifier
from excel_toolkit.skills.reconciler import norm_key, reconcile_sheets, suggest_join_keys, to_cents

HAS_SOFFICE = verifier.soffice_path() is not None
needs_soffice = pytest.mark.skipif(not HAS_SOFFICE, reason="LibreOffice soffice not installed")


def sha(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def write(path: Path, title: str, header: list[str], rows: list[list]) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = title
    ws.append(header)
    for r in rows:
        ws.append(r)
    wb.save(path)
    return path


@pytest.fixture
def pair(tmp_path: Path) -> tuple[Path, Path]:
    a_rows = [[f"INV-{1000 + i}", f"Cust {i}", round(100.10 * i, 2)] for i in range(1, 11)]
    a_rows += [["INV-1003", "Cust 3", 5.00], ["INV-2000", "X", "$1,234.56"], [None, "no key", 9.99]]
    b_rows = []
    for i in range(1, 10):
        amt = 100.10 * i + (5 if i == 3 else 0) + (7.77 if i == 5 else 0) + (0.004 if i == 2 else 0)
        b_rows.append([f" inv-{1000 + i}", round(amt, 3), i])
    b_rows.append(["INV-3000", "(50.00)", 99])
    a = write(tmp_path / "ledger.xlsx", "GL", ["Invoice No", "Customer", "Amount"], a_rows)
    b = write(tmp_path / "bank.xlsx", "Bank", ["invoice_number", "Paid", "Ref"], b_rows)
    return a, b


def test_helpers() -> None:
    assert norm_key(1001.0) == norm_key("1001") == norm_key(" 1001 ") == "1001"
    assert norm_key("INV-1") == norm_key("inv-1  ")
    assert norm_key("00123") == "00123"
    assert to_cents("(400.00)") == Decimal("-400.00") and to_cents(0.1 + 0.2) == Decimal("0.30")
    assert to_cents(None) is None and to_cents("abc") is None


class TestJoinKeys:
    def test_best_candidate(self, pair) -> None:
        cands = suggest_join_keys(*pair)
        best = cands[0]
        assert (best.column_a, best.column_b) == ("Invoice No", "invoice_number")
        assert best.value_overlap_pct == 90.0 and best.header_similarity > 0.6
        assert all(cands[i].score >= cands[i + 1].score for i in range(len(cands) - 1))

    def test_header_similarity_breaks_ties(self, tmp_path: Path) -> None:
        a = write(tmp_path / "a.xlsx", "A", ["ID", "Code"], [[i, i] for i in range(1, 6)])
        b = write(tmp_path / "b.xlsx", "B", ["id", "Other"], [[i, i] for i in range(1, 6)])
        assert (suggest_join_keys(a, b)[0].column_a, suggest_join_keys(a, b)[0].column_b) == ("ID", "id")


class TestReconcile:
    def test_partitions_and_bridge(self, pair) -> None:
        a, b = pair
        before = (sha(a), sha(b))
        r = reconcile_sheets(a, b, key_a="Invoice No", amount_a="Amount", key_b="invoice_number", amount_b="Paid")
        assert (sha(a), sha(b)) == before
        assert (r.matched, r.variances, r.only_in_a, r.only_in_b) == (8, 1, 2, 1)
        assert r.duplicate_keys_a == 1 and r.blank_keys_skipped == 1
        assert r.total_a == "6745.06" and r.total_b == "4467.27"
        bridge = sum(Decimal(line.amount) for line in r.bridge)
        assert bridge == Decimal(r.difference) == Decimal("2277.79")
        assert r.unexplained == "0.00"
        assert r.top_variances[0].key == "INV-1005" and r.top_variances[0].difference == "-7.77"

    def test_five_tabs_with_live_summary(self, pair) -> None:
        a, b = pair
        r = reconcile_sheets(a, b, "Invoice No", "Amount", "invoice_number", "Paid")
        assert Path(r.output_path).name == "ledger_reconciliation.xlsx"
        wb = openpyxl.load_workbook(r.output_path, data_only=False)
        assert wb.sheetnames == ["Summary", "Matched", "Variances", "Only_In_A", "Only_In_B"]
        values = [c.value for c in wb["Summary"]["B"] if c.value is not None]
        assert values and all(isinstance(v, str) and v.startswith("=") for v in values)
        joined = " ".join(values)
        for tab in ("Matched!", "Variances!", "Only_In_A!", "Only_In_B!"):
            assert f"SUM({tab}" in joined
        assert wb["Variances"]["F2"].value == "=ROUND(B2-C2,2)"
        assert wb["Matched"].max_row == 9 and wb["Only_In_B"]["A2"].value == "INV-3000"

    def test_tolerance_moves_small_diffs_to_matched(self, pair) -> None:
        a, b = pair
        r = reconcile_sheets(a, b, "Invoice No", "Amount", "invoice_number", "Paid", tolerance="10")
        assert r.variances == 0 and r.matched == 9
        assert r.bridge[0].amount == "-7.77" and r.unexplained == "0.00"

    def test_missing_column_raises(self, pair) -> None:
        with pytest.raises(KeyError):
            reconcile_sheets(*pair, key_a="Nope", amount_a="Amount")

    @pytest.mark.parametrize("seed", [1, 2, 3])
    def test_bridge_always_closes(self, tmp_path: Path, seed: int) -> None:
        rng = random.Random(seed)
        keys = [f"K{i}" for i in range(200)]
        a_rows = [[k, round(rng.uniform(-5000, 5000), 2)] for k in keys if rng.random() < 0.9]
        a_rows += [[rng.choice(keys), round(rng.uniform(0, 50), 2)] for _ in range(10)]  # duplicates
        b_rows = [[k.lower(), round(rng.uniform(-5000, 5000), 2) if rng.random() < 0.3 else None]
                  for k in keys if rng.random() < 0.85]
        b_rows = [[k, v if v is not None else next((x[1] for x in a_rows if x[0].lower() == k), 1.0)]
                  for k, v in b_rows]
        a = write(tmp_path / f"a{seed}.xlsx", "A", ["Key", "Amt"], a_rows)
        b = write(tmp_path / f"b{seed}.xlsx", "B", ["Key", "Amt"], b_rows)
        r = reconcile_sheets(a, b, "Key", "Amt")
        assert r.unexplained == "0.00"
        assert sum(Decimal(x.amount) for x in r.bridge) == Decimal(r.total_a) - Decimal(r.total_b)
        assert r.matched + r.variances + r.only_in_a == len({k.lower() for k, _ in a_rows})


@needs_soffice
class TestRecalculated:
    def test_summary_formulas_evaluate_to_exact_bridge(self, pair, tmp_path: Path) -> None:
        a, b = pair
        r = reconcile_sheets(a, b, "Invoice No", "Amount", "invoice_number", "Paid")
        calc = verifier.recalculate(r.output_path, tmp_path / "calc")
        ws = openpyxl.load_workbook(calc, data_only=True)["Summary"]
        got = {ws[f"A{i}"].value: ws[f"B{i}"].value for i in range(1, ws.max_row + 1) if ws[f"A{i}"].value}
        assert got["Total A"] == pytest.approx(float(r.total_a))
        assert got["Total B"] == pytest.approx(float(r.total_b))
        assert got["Difference (A - B)"] == pytest.approx(float(r.difference))
        assert got["Unexplained difference"] == 0
        assert got["Check: bridge closes"] == "OK"
        assert (got["Matched keys"], got["Variance keys"], got["Keys only in A"], got["Keys only in B"]) == (8, 1, 2, 1)
        res = verifier.verify_workbook(r.output_path, r.output_path)
        assert res.modified_error_count == 0

    def test_empty_detail_tabs_still_evaluate(self, tmp_path: Path) -> None:
        a = write(tmp_path / "a.xlsx", "A", ["Key", "Amt"], [["x", 1.0], ["y", 2.0]])
        b = write(tmp_path / "b.xlsx", "B", ["Key", "Amt"], [["x", 1.0], ["y", 2.0]])
        r = reconcile_sheets(a, b, "Key", "Amt")
        assert (r.variances, r.only_in_a, r.only_in_b) == (0, 0, 0)
        calc = verifier.recalculate(r.output_path, tmp_path / "calc")
        ws = openpyxl.load_workbook(calc, data_only=True)["Summary"]
        vals = [c.value for c in ws["B"] if c.value is not None]
        assert not any(isinstance(v, str) and v.startswith("#") for v in vals)
        assert ws["B15"].value == 0
