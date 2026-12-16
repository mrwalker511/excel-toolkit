---
name: scenario-sensitivity-builder
description: Turn a spreadsheet model's typed inputs into a live Base/Upside/Downside scenario switch on an Assumptions tab, and optionally add a 2-way sensitivity grid with a red-to-green heatmap. Use when someone asks for scenarios, what-if cases, a scenario toggle, or a sensitivity table on an existing model.
---

# Scenario & Sensitivity Builder

Python module: `excel_toolkit.skills.scenario_builder`

## Command line

```bash
excel-toolkit detect-drivers model.xlsx --sheet Model --max-candidates 10
excel-toolkit build-scenarios model.xlsx --sheet Model --drivers B2,B3,B4 --output-cell B14 --sensitivity '{"row_driver": "B2", "col_driver": "B3"}'
```
`--drivers` also takes a JSON list of driver objects, and `--drivers` and `--sensitivity` take `@file.json`.

Every command prints one JSON object (always under 8,000 characters) and exits 0; a bad input prints `{"error": ..., "type": ...}` and exits 1. Add `--recalc off` to skip the LibreOffice recalculation where a command offers it.

## Steps
1. Run `detect_driver_candidates(path, sheet_name)`. It ranks typed numbers on the sheet by how many formulas sit downstream of them (`total_dependents`), with a label taken from the nearest text to the left. Numbers read only inside multi-cell ranges (data columns feeding a SUM) are skipped and counted in `skipped_range_only`.
2. Show the user the top candidates and confirm which drivers to move, the output cell, and any Upside/Downside values. Defaults are live formulas at Base x (1 +/- 10%); set `higher_is_better: false` for costs so Upside goes down.
3. Run `build_scenario_model(path, sheet_name, drivers, output_cell, sensitivity_spec=None)`.
   - `drivers`: coordinates or dicts like `{"cell": "B4", "label": "Unit cost", "flex_pct": 0.15, "higher_is_better": false}` or `{"cell": "B2", "upside": 30, "downside": 20}`.
   - `output_cell`: a formula cell, `"B14"` on the model sheet or `"Summary!C5"`.
   - `sensitivity_spec`: `{"row_driver": "B2", "col_driver": "B3"}` gives 5 x 5 headers at -20%..+20% of the Active values (live); pass `row_values` / `col_values` for typed headers, or `steps` / `step_pct`.
4. Check `passed` in the JSON. If it is false, report `verification.new_issues` and `audit_top`; do not hand the file over as finished.
5. Hand back `<name>_scenarios.xlsx` (written via `safe_save`; the source is untouched).

## What the Assumptions tab holds
- `B2`: active scenario, `Base` by default, with a data-validation dropdown `Base,Upside,Downside`.
- Row 4 headers; one row per driver from row 5: Driver, Source cell, Base, Upside, Downside, and `Active = INDEX($C:$E, MATCH($B$2, $C$4:$E$4, 0))`.
- Each driver cell on the model sheet now reads `=Assumptions!$F$<row>`.
- An output row with the output under Base, Upside and Downside at once, the Active output, a live link to the model's own output cell, and a Check column that should read 0.
- Optional sensitivity grid: row driver down column B, column driver across, every cell a live formula, red-to-green color scale (green = higher, unless `output_higher_is_better` is false).

## How the grid stays live
The output formula is expanded through its precedents with the two drivers replaced by the grid headers, so each grid cell is an ordinary formula. No Data Tables or macros. If the chain cannot be expanded safely (a range that depends on a driver is read by a lookup, `INDEX`, `SUMIF`, `OFFSET` and so on, an external link, an array formula, a circular reference, or a formula longer than Excel's 8,192 characters), the call raises `UnsupportedFormula` with the reason instead of building a wrong grid. Without a sensitivity spec it still builds the scenario switch and notes that the per-scenario output columns were skipped.

## Notes
- Move every input of an input block, not just some: the Model Health auditor flags a typed number left between linked inputs as HIGH (`AUD001`).
- The audit can list MEDIUM `inconsistent_formula` notes where grid headers share a column with grid formulas; those are expected.
- `passed` is strict: any CRITICAL or HIGH audit issue in the output fails it, including one that was already in the source.
- Typed values only ever go in Base (and in Upside/Downside or headers when the user gives them). Everything else is a formula (CLAUDE.md rule 3).
