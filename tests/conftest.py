"""Synthetic .xlsx fixtures, generated programmatically (no binary files in the repo)."""

from __future__ import annotations

from datetime import date, timedelta
from pathlib import Path

import openpyxl
import pytest


def build_sales_workbook(path: Path) -> Path:
    """Small, realistic workbook: a data sheet with copied formulas, a summary, an empty sheet."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws.append(["Date", "Region", "Units", "Price", "Revenue", "Note"])
    regions = ["North", "South", "East", "West"]
    for i in range(20):
        r = i + 2
        ws.append([
            date(2026, 1, 1) + timedelta(days=i),
            regions[i % 4],
            10 + i,
            round(2.5 + i * 0.25, 2),
            f"=C{r}*D{r}",
            None if i % 2 else "promo",
        ])
    ws["G1"] = "Bad"
    ws["G2"] = "#N/A"  # pre-existing literal error, present in the source
    summary = wb.create_sheet("Summary")
    summary["A1"] = "Total revenue"
    summary["B1"] = "=SUM(Sales!E2:E21)"
    summary["A2"] = "Avg price"
    summary["B2"] = "=AVERAGE(Sales!D2:D21)"
    wb.create_sheet("Empty")
    wb.defined_names["TaxRate"] = openpyxl.workbook.defined_name.DefinedName("TaxRate", attr_text="Summary!$B$2")
    wb.save(path)
    return path


def build_huge_workbook(path: Path, sheets: int = 8, cols: int = 60, rows: int = 300) -> Path:
    """Wide, long, text-heavy workbook that would blow any naive token budget."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    filler = "lorem ipsum dolor sit amet consectetur adipiscing elit " * 3
    for s in range(sheets):
        ws = wb.create_sheet(f"Sheet_{s:02d}_long_descriptive")
        ws.append([f"Column header number {c} for sheet {s} ({filler[:30]})" for c in range(cols)])
        for r in range(2, rows + 2):
            row = []
            for c in range(cols):
                if c % 5 == 4:
                    row.append(f"=SUM(A{r}:{openpyxl.utils.get_column_letter(c)}{r})*{c}+LEN(\"{filler[:20]}\")")
                elif c % 3 == 0:
                    row.append(f"{filler} r{r} c{c}")
                else:
                    row.append(r * c + 0.5)
            ws.append(row)
    wb.save(path)
    return path


@pytest.fixture
def sales_xlsx(tmp_path: Path) -> Path:
    return build_sales_workbook(tmp_path / "sales.xlsx")


@pytest.fixture
def huge_xlsx(tmp_path: Path) -> Path:
    return build_huge_workbook(tmp_path / "huge.xlsx")
