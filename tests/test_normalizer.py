"""Messy Export Normalizer tests."""

from __future__ import annotations

import hashlib
from datetime import date, datetime
from pathlib import Path

import openpyxl
import pytest

from excel_toolkit.skills.normalizer import (
    analyze_messy_export,
    normalize_export,
    parse_date,
    parse_money,
)


def sha(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def build_export(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Export"
    ws["A1"] = "ACME Corp - Sales Detail Report"
    ws.merge_cells("A1:E1")
    ws["A2"] = "Period: January 2026"
    ws.append([])
    ws.append(["Region", "  Invoice Date ", "Customer", "Amount", "Invoice #"])        # row 4
    rows = [
        ["North", datetime(2026, 1, 5), "  Alpha   Ltd ", "$1,250.00", "INV-1"],        # 5
        [None, "01/15/2026", "Beta Inc", "(400.00)", "INV-2"],                           # 6
        [None, "2026-01-20", "Gamma", 300, "INV-3"],                                     # 7
        ["Subtotal North", None, None, "$1,150.00", None],                               # 8
        ["South", "Jan 22, 2026", "Delta", "$2,000.50", "INV-4"],                        # 9
        [None, "22-Jan-2026", "Delta", "$2,000.50", "INV-4"],                            # 10 duplicate of 9
        [None, "2026-01-25", "Epsilon", "75", "INV-5"],                                  # 11
        ["Subtotal South", None, None, "$4,076.00", None],                               # 12
        [],                                                                              # 13
        ["Grand Total", None, None, "$5,226.00", None],                                  # 14
        ["Report generated 2026-02-01 by ERP"],                                          # 15
    ]
    for r in rows:
        ws.append(r)
    ws.merge_cells("A5:A7")
    ws.merge_cells("A9:A11")
    wb.save(path)
    return path


@pytest.fixture
def export(tmp_path: Path) -> Path:
    return build_export(tmp_path / "export.xlsx")


@pytest.mark.parametrize("text,expected", [
    ("$1,250.00", 1250.0), ("(400.00)", -400.0), ("-$5.25", -5.25), ("$ (1,000)", -1000.0),
    ("12.50 CR", -12.5), ("€3.10", 3.1), ("75", 75.0), ("1,234", 1234.0), (12, 12.0),
    ("abc", None), ("(12", None), ("", None), (None, None), (True, None),
])
def test_parse_money(text, expected) -> None:
    assert parse_money(text) == expected


@pytest.mark.parametrize("text,expected,label", [
    ("2026-01-20", date(2026, 1, 20), "YYYY-MM-DD"),
    ("01/15/2026", date(2026, 1, 15), "MM/DD/YYYY"),
    ("Jan 22, 2026", date(2026, 1, 22), "Mon DD, YYYY"),
    ("22-Jan-2026", date(2026, 1, 22), "DD-Mon-YYYY"),
    ("20260131", date(2026, 1, 31), "YYYYMMDD"),
    (datetime(2026, 1, 5, 13, 0), date(2026, 1, 5), "Excel date"),
])
def test_parse_date(text, expected, label) -> None:
    assert parse_date(text) == (expected, label)


def test_parse_date_rejects_non_dates() -> None:
    assert parse_date("INV-1") == (None, None)
    assert parse_date("1250") == (None, None)


class TestAnalyze:
    def test_structure(self, export: Path) -> None:
        a = analyze_messy_export(export)
        assert a.header_row == 4 and a.title_rows == [1, 2]
        assert a.data_first_row == 5 and a.data_last_row == 11
        assert a.merged_count == 3 and "A5:A7" in a.merged_ranges
        assert a.subtotal_rows == [8, 12, 14]
        assert a.footer_rows == [15] and a.blank_rows == 1

    def test_columns(self, export: Path) -> None:
        cols = {c.clean_header: c for c in analyze_messy_export(export).columns}
        assert list(cols) == ["Region", "Invoice Date", "Customer", "Amount", "Invoice #"]
        assert cols["Invoice Date"].inferred_type == "date" and len(cols["Invoice Date"].date_formats) == 5
        assert cols["Amount"].inferred_type == "currency"
        assert cols["Amount"].currency_strings == 4 and cols["Amount"].parenthesis_negatives == 1
        assert cols["Amount"].numbers_as_text == 1
        assert cols["Customer"].whitespace_issues == 1
        assert cols["Invoice #"].inferred_type == "text"

    def test_duplicates_detected_after_cleaning(self, export: Path) -> None:
        a = analyze_messy_export(export)
        assert a.duplicate_count == 1 and a.duplicate_rows == [10]
        assert any("duplicate" in r for r in a.recommendations)

    def test_analysis_is_read_only(self, export: Path) -> None:
        before = sha(export)
        analyze_messy_export(export)
        assert sha(export) == before


class TestNormalize:
    def test_clean_output(self, export: Path) -> None:
        before = sha(export)
        res = normalize_export(export)
        assert sha(export) == before
        assert res.rows_out == 5 and res.removed_subtotals == 3 and res.removed_footers == 1
        assert res.removed_blank == 1 and res.removed_duplicates == 1 and res.filled_merged_cells == 4
        assert res.unparsed_values == 0

        ws = openpyxl.load_workbook(res.output_path).active
        rows = list(ws.iter_rows(values_only=True))
        assert rows[0] == ("Region", "Invoice Date", "Customer", "Amount", "Invoice #")
        assert rows[1] == ("North", datetime(2026, 1, 5), "Alpha Ltd", 1250, "INV-1")
        assert rows[2] == ("North", datetime(2026, 1, 15), "Beta Inc", -400, "INV-2")
        assert rows[4][0] == "South" and rows[4][3] == 2000.5
        assert rows[5] == ("South", datetime(2026, 1, 25), "Epsilon", 75, "INV-5")
        assert ws["B2"].number_format == "yyyy-mm-dd"
        assert not ws.merged_cells.ranges

    def test_native_table_filters_freeze_widths(self, export: Path) -> None:
        res = normalize_export(export)
        ws = openpyxl.load_workbook(res.output_path).active
        table = ws.tables[res.table_name]
        assert table.ref == "A1:E6" == res.table_ref
        assert table.autoFilter is not None and table.autoFilter.ref == "A1:E6"
        assert ws.freeze_panes == "A2"
        assert ws.column_dimensions["C"].width >= len("Alpha Ltd")
        assert all(ws.column_dimensions[c].width >= 8 for c in "ABCDE")

    def test_power_query_script(self, export: Path) -> None:
        res = normalize_export(export)
        m = Path(res.power_query_path).read_text(encoding="utf-8")
        assert Path(res.power_query_path).name == "export_clean.pq"
        assert m.lstrip().startswith("//") and "\nlet\n" in m and m.rstrip().endswith("Deduped")
        assert "Table.Skip(Raw, 3)" in m and "Table.PromoteHeaders" in m
        assert '{"  Invoice Date ", "Invoice Date"}' in m
        assert 'Table.FillDown(NoFooters, {"Region"})' in m
        assert '{"Amount", ParseMoney, type nullable number}' in m
        assert '{"Invoice Date", ParseDate, type nullable date}' in m
        assert "Table.Distinct" in m
        assert m.count("(") == m.count(")") and m.count("{") == m.count("}")

    def test_keep_duplicates(self, export: Path) -> None:
        res = normalize_export(export, drop_duplicates=False, suffix="_all")
        assert res.rows_out == 6 and res.removed_duplicates == 0
        assert "Table.Distinct" not in Path(res.power_query_path).read_text()

    def test_dayfirst_and_duplicate_headers(self, tmp_path: Path) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Date", "Amount", "Amount", None])
        ws.append(["25/01/2026", "1.50", "2", "x"])
        ws.append(["03/02/2026", "2.50", "3", "y"])
        ws.append(["  ", None, None, None])
        ws.append(["10/02/2026", "$9.00", "4", "z"])
        path = tmp_path / "eu.xlsx"
        wb.save(path)
        a = analyze_messy_export(path)
        assert a.header_row == 1 and a.title_rows == []
        assert [c.clean_header for c in a.columns] == ["Date", "Amount", "Amount_2", "Column_4"]
        res = normalize_export(path)
        rows = list(openpyxl.load_workbook(res.output_path).active.iter_rows(values_only=True))
        assert rows[2][0] == datetime(2026, 2, 3)  # day-first: 03/02 is 3 February
        assert rows[1][1] == 1.5 and rows[3][1] == 9.0
        assert '{"Date", ParseDateGB, type nullable date}' in Path(res.power_query_path).read_text()

    def test_unparsed_values_kept_as_text(self, tmp_path: Path) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["When", "Value"])
        for i in range(1, 10):
            ws.append([f"2026-01-0{i}", f"${i}.00"])
        ws.append(["not a date", "n/a"])
        path = tmp_path / "odd.xlsx"
        wb.save(path)
        res = normalize_export(path)
        assert res.unparsed_values == 2
        last = list(openpyxl.load_workbook(res.output_path).active.iter_rows(values_only=True))[-1]
        assert last == ("not a date", "n/a")

    def test_empty_body_still_valid_table(self, tmp_path: Path) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Report title"])
        ws.append(["Name", "Total Due"])
        ws.append(["Grand Total", "$0.00"])
        path = tmp_path / "empty.xlsx"
        wb.save(path)
        res = normalize_export(path)
        assert res.rows_out == 0 and res.table_ref == "A1:B2"
        assert openpyxl.load_workbook(res.output_path).active.tables[res.table_name] is not None
