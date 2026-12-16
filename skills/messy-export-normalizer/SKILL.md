---
name: messy-export-normalizer
description: Clean a report-style Excel export (title banners, merged labels, subtotal and footer rows, mixed date formats, accounting currency text, stray whitespace, duplicates) into a native Excel Table, and always deliver a matching reusable Power Query (M) script. Use when someone shares an ERP, bank or CRM export that is hard to filter, pivot or join.
---

# Messy Export Normalizer

Python module: `excel_toolkit.skills.normalizer`

## Command line

```bash
excel-toolkit analyze-export export.xlsx --sheet "Sales Export"
excel-toolkit normalize export.xlsx --sheet "Sales Export" --table-name Sales
```
Add `--keep-duplicates` to keep exact duplicate rows. The JSON gives `output_path` (the `_clean.xlsx`), `power_query_path` (the `.pq` script) and `sheet` (the clean sheet's name, for the next command).

Every command prints one JSON object (always under 8,000 characters) and exits 0; a bad input prints `{"error": ..., "type": ...}` and exits 1.

## Steps
1. `analyze_messy_export(path, sheet_name=None)` and summarise what it found: header row, banner rows, merged ranges, subtotal and footer rows, per-column date formats, currency text, numbers stored as text, whitespace and duplicate rows. Nothing is written.
2. Confirm anything surprising with the user (for example a column that looks day-first, or rows about to be dropped as subtotals).
3. `normalize_export(path, sheet_name=None, suffix="_clean", table_name=None, drop_duplicates=True)` writes `<name>_clean.xlsx` via `safe_save`:
   - merged ranges unmerged and their value filled into every covered cell
   - subtotal, grand total, blank and footer rows removed
   - dates as real dates shown `yyyy-mm-dd`; `"$1,250.00"` -> `1250.0`, `"(400.00)"` -> `-400.0`, `"12.50 CR"` -> `-12.5`
   - text trimmed with inner whitespace collapsed; exact duplicate rows removed (first kept)
   - one native Excel Table with filters, a frozen header row and fitted column widths
4. **Required:** deliver the Power Query (M) script written next to the clean file (`<name>_clean.pq`) together with the clean workbook, every time. Tell the user to paste it into Excel (Data > Get Data > Blank Query > Advanced Editor) or Power BI and update `SourcePath`, so next month's export cleans itself. Do not hand back the clean file without the script.

## Rules of thumb
- Slash dates are read month-first (US) unless a value such as `25/01/2026` proves the column is day-first; the M script then uses the `en-GB` culture.
- Cells that cannot be parsed stay as text and are counted in `unparsed_values`; mention them.
- A row whose text starts with "Total", "Subtotal" or "Grand total" is treated as a subtotal. Check the analysis if a real value starts with "Total" (for example a vendor name).
- The source file is never changed (CLAUDE.md rule 1).
