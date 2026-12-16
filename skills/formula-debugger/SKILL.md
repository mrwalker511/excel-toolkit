---
name: formula-debugger
description: Explain what one Excel formula depends on, find structural traps (mixed-type lookup keys, unanchored ranges, VLOOKUP/HLOOKUP, deeply nested IFs, volatile or external references), and apply a safer replacement formula to a copy with verification. Use when a formula returns the wrong answer or an error, or someone wants to modernise lookups.
---

# Formula Debugger & Upgrader

Python module: `excel_toolkit.skills.formula_debugger`

## Command line

```bash
excel-toolkit inspect-formula model.xlsx --sheet Sales --cell F2
excel-toolkit upgrade-formula model.xlsx --sheet Sales --cell F2 --formula '=INDEX(Prices!$B:$B,MATCH(A2,Prices!$A:$A,0))' --fill-down-to 200
excel-toolkit verify model.xlsx model_upgraded.xlsx
```

Every command prints one JSON object (always under 8,000 characters) and exits 0; a bad input prints `{"error": ..., "type": ...}` and exits 1. Add `--recalc off` to skip the LibreOffice recalculation where a command offers it.

## Inspect
`inspect_cell_formula(path, sheet_name, cell_coord)` returns a `FormulaInspection`:
- `formula` and `cached_value` (None when the file holds no stored result)
- `precedents`: every referenced cell, range or defined name, including other sheets, with up to 5 sample values each, whether it is anchored, and whether it exists
- `traps`: `MIXED_KEY_TYPES`, `NUMBERS_AS_TEXT_KEYS`, `UNANCHORED_RANGE`, `DEPRECATED_LOOKUP`, `APPROXIMATE_MATCH`, `NESTED_IF` (3 or more levels), `VOLATILE_FUNCTION`, `EXTERNAL_LINK`, `BROKEN_REFERENCE`
- `suggested_formula` (XLOOKUP, written `_xlfn.XLOOKUP` as Excel stores it) and `alternative_formula` (INDEX/MATCH) for a VLOOKUP, with table ranges anchored

## Upgrade
`apply_formula_upgrade(path, sheet_name, cell_coord, new_formula, fill_down_to=None)`:
1. `new_formula` must start with `=`; computed numbers are refused (CLAUDE.md rule 3).
2. With `fill_down_to` (a row number or a cell in the same column) the formula is copied down with relative references shifted, as Excel's fill-down does.
3. The result is written with `safe_save` (suffix `_upgraded`) and checked with `verify_workbook`. `passed` is False if any new Excel error appears; report those cells and do not present the file as fixed.

## Workflow
1. Inspect the cell and tell the user the cause in one or two sentences, naming the trap and the precedent behind it.
2. Propose the replacement formula and explain what changes. Prefer INDEX/MATCH when the file must open in Excel 2019 or earlier, or in LibreOffice older than 24.8, which shows `#NAME?` for XLOOKUP.
3. Apply it to a copy only when the user agrees, then share the verification result.

## Notes
- Fix key type mismatches at the source (convert text numbers to numbers, or wrap with `VALUE`/`TEXT`) rather than hiding them with `IFERROR`.
- Responses stay under 8 KB; long precedent lists are truncated and counted in `precedents_truncated`.
