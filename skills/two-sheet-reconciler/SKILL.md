---
name: two-sheet-reconciler
description: Reconcile two lists (ledger vs bank, invoices vs payments, system A vs system B) by a key column, explain every cent of difference with an exact bridge, and deliver a 5-tab workbook whose summary is live formulas. Use when someone asks why two reports don't agree or wants a reconciliation.
---

# Two-Sheet Reconciler

Python module: `excel_toolkit.skills.reconciler`

## Command line

```bash
excel-toolkit suggest-keys ledger.xlsx bank.xlsx --top 5
excel-toolkit reconcile ledger.xlsx bank.xlsx --key-a "Invoice #" --amount-a Amount --key-b Reference --amount-b Value --tolerance 0.00
```
For lists that do not start in row 1 or are not on the first sheet, add `--sheet-a`, `--sheet-b`, `--header-row-a` and `--header-row-b`.

Every command prints one JSON object (always under 8,000 characters) and exits 0; a bad input prints `{"error": ..., "type": ...}` and exits 1.

## Steps
1. If the key columns are not obvious, run `suggest_join_keys(path_a, path_b)`. Score = 0.25 x header similarity + 0.50 x value overlap + 0.25 x uniqueness. Present the top pair and ask the user to confirm it, together with the amount column on each side.
2. Run `reconcile_sheets(path_a, path_b, key_a, amount_a, key_b=None, amount_b=None, tolerance="0.00")`.
3. Report the totals, the difference and the bridge from the JSON result. `unexplained` is always `0.00`; if it is not, stop and say so.
4. Hand back `<A>_reconciliation.xlsx` (written next to A via `safe_save`):
   - `Summary`: Total A, Total B, Difference, bridge lines, Unexplained difference and counts, all live `SUM`/`COUNTA` formulas over the detail tabs
   - `Matched`, `Variances`: key, amount A, amount B, row counts and a live `Difference (A-B)` formula
   - `Only_In_A`, `Only_In_B`: key, amount and row count

## How matching works
- Keys are compared trimmed and case-insensitive; `1001`, `1001.0` and `"1001"` are the same key.
- Amounts are exact decimals rounded to cents; accounting text such as `"(400.00)"` is read as a number.
- Duplicate keys on one side are summed into one line and reported in `duplicate_keys_a` / `duplicate_keys_b`.
- Rows with a blank key are skipped and counted in `blank_keys_skipped`.
- Differences within `tolerance` count as matched and get their own bridge line, so the bridge still closes exactly.

## Notes
- Never type totals into the summary; it must stay formulas (CLAUDE.md rule 3).
- Neither input file is modified.
