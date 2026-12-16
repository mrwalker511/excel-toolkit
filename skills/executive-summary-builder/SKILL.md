---
name: executive-summary-builder
description: Add a print-ready Executive_Summary sheet to the front of a workbook, with a 3 to 5 KPI scorecard, a grouped breakdown, an optional period trend, a native chart and a Key Takeaways box, all as live formulas over the data. Use when someone asks for an executive summary, dashboard page, KPI scorecard or one-page overview of a data sheet.
---

# Executive Summary Builder

Python module: `excel_toolkit.skills.summary_builder`

## Command line

```bash
excel-toolkit build-summary sales_clean.xlsx --data-sheet "Sales Export" --group-by Region --value Amount --date "Invoice Date" --period quarter --bullet "West grew fastest this quarter"
```
`--kpis` takes a JSON list of KPI specs (or `@kpis.json`); repeat `--bullet` for each takeaway. Other options: `--max-groups`, `--value-format`, `--chart`, `--header-row`, `--suffix`.

Every command prints one JSON object (always under 8,000 characters) and exits 0; a bad input prints `{"error": ..., "type": ...}` and exits 1. Add `--recalc off` to skip the LibreOffice recalculation where a command offers it.

## Steps
1. If the data is messy (title rows, subtotals, text numbers, mixed dates), run the Messy Export Normalizer first and summarise its `_clean` output.
2. Agree the KPIs with the user (3 to 5), the column to group by, the value column and, for a trend, the date column.
3. Run `build_executive_summary(path, data_sheet, kpi_specs, group_by_col, value_col, date_col=None, commentary_bullets=None)`.
   - Columns are header names (case-insensitive) or letters.
   - `kpi_specs`: list of `{"label", "kind", "column", "criteria", "format"}`. Kinds: `sum`, `average`, `count`, `sumifs`, `countifs`, `averageifs`, `ratio` (`numerator` / `denominator` name two other KPIs). Criteria: `{"column": "Region", "op": "=", "value": "West"}`. Formats: `currency`, `percent`, `number`, `integer`. `None` gives Total, Rows and Average of the value column.
   - Options: `period` (`month`, `quarter`, `year`), `max_groups` (the rest roll into an "Other" row), `value_format`, `chart_type` (`auto`, `bar`, `line`), `header_row`.
   - `commentary_bullets`: the user's own words, one string per bullet (a string starting with `=` is written as a formula). Leave it `None` for live default takeaways (total, largest group with its share, latest period change).
4. Check `passed` and `hardcoded_number_cells == 0` in the JSON. If `passed` is false, report `verification.new_issues` and `audit_top`.
5. Hand back `<name>_summary.xlsx` (via `safe_save`; the source is untouched).

## What the sheet holds
- `Executive_Summary` at sheet index 0, opened first. Gridlines hidden, panes frozen under the title, headers `#1F4E78` with white bold text, currency and percent formats, fitted column widths, landscape, 1 page wide.
- KPI strip in rows 4 and 5.
- Breakdown: group, `SUMIFS` total, `COUNTIFS` count, average, % of total, an "Other" row when groups exceed `max_groups`, and a `SUM` total row. Groups are ordered largest first when built.
- Trend (with `date_col`): one row per period from the first to the last date, gaps included, `SUMIFS` / `COUNTIFS` over `>= start` and `< EDATE(start, n)`, and change vs the prior period. A line chart follows the trend; otherwise a bar chart of the breakdown.
- Key Takeaways box under the tables.

## Edge cases handled
- Group matching mirrors `SUMIFS`: case-insensitive, with `*`, `?` and `~` escaped through a hidden "Match key" column (J). Blank groups show as `(blank)` and match empty cells. Numeric groups are written as text labels so they never count as typed numbers.
- A total row at the bottom of the data is left out of the ranges; subtotal-looking rows inside the data are reported in `notes`.
- Non-date values in the date column are left out of the trend and counted in `notes`.

## Notes
- Ranges are fixed to the data rows found when built. If rows are added later, rebuild or extend the ranges.
- No totals are ever typed (CLAUDE.md rule 3); the only typed values are text labels and the period start dates.
