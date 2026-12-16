---
name: excel-toolkit-router
description: Start here for any Excel workbook request from a business user. Routes the request to the right excel-toolkit skill (normalize a messy export, build an executive summary, audit a model, debug a formula, reconcile two lists, add scenarios) and runs the standard multi-skill chains such as messy export to board tab, pre-flight CFO check and ledger discrepancy. Use when someone shares a spreadsheet and asks for help without naming a specific tool.
---

# Excel Toolkit Router

This skill decides which excel-toolkit skill (or chain of skills) answers a spreadsheet request, then runs them through the `excel-toolkit` command line. It adds no new commands of its own.

## Ground rules for every route
- Never change the user's file. Every command writes a new copy next to it (`_clean`, `_summary`, `_audited`, `_upgraded`, `_reconciliation`, `_scenarios`) and leaves the source untouched.
- Every total, KPI and scenario output stays a live Excel formula. Never type a calculated number into a workbook to "fix" it.
- Every command prints one JSON object under 8,000 characters. Read the JSON, then tell the user what it means in plain words; do not paste it.
- If a command prints `{"error": ..., "type": ...}`, explain the problem and ask for what is missing (usually a sheet or column name). Do not retry blindly.
- When you have not seen a workbook before, run `excel-toolkit profile <file>` first to learn its sheets, headers and size.

## Route by request

| The user says something like | Skill | First command |
|---|---|---|
| "This export is a mess", "clean this up", "make this filterable", "turn this into a table" | `messy-export-normalizer` | `excel-toolkit analyze-export <file>` |
| "Give me a one-pager", "executive summary", "dashboard tab", "KPI scorecard", "board tab" | `executive-summary-builder` | `excel-toolkit build-summary <file> --data-sheet ... --group-by ... --value ...` |
| "Can I trust this model?", "audit this", "find hardcodes", "is this safe to send?" | `model-health-auditor` | `excel-toolkit audit <file>` |
| "This formula is wrong", "why #N/A?", "replace this VLOOKUP", "fix this lookup" | `formula-debugger` | `excel-toolkit inspect-formula <file> --sheet ... --cell ...` |
| "Why don't these two reports agree?", "reconcile ledger to bank", "match invoices to payments" | `two-sheet-reconciler` | `excel-toolkit suggest-keys <a> <b>` |
| "Add scenarios", "what if price goes up 10%", "base/upside/downside", "sensitivity table" | `scenario-sensitivity-builder` | `excel-toolkit detect-drivers <file> --sheet ...` |

If the request matches one of the chains below, run the whole chain rather than stopping after the first skill. If it matches nothing, profile the workbook and ask one short question about what they want to end up with.

## Standard chains

### 1. Messy export to board tab
`messy-export-normalizer` -> `executive-summary-builder` -> `model-health-auditor`

For "turn this ERP export into something I can show the board".

```bash
excel-toolkit analyze-export export.xlsx
excel-toolkit normalize export.xlsx
excel-toolkit build-summary export_clean.xlsx --data-sheet "Sales Export" --group-by Region --value Amount --date "Invoice Date"
excel-toolkit audit export_clean_summary.xlsx
```

1. `analyze-export`, then confirm anything surprising (rows that will be dropped as subtotals, a day-first date column).
2. `normalize`. Take `output_path` and `sheet` from its JSON for the next step, and keep `power_query_path`: the Power Query script always goes back to the user with the clean file.
3. `build-summary` on the clean file and sheet. Agree the group-by, value and date columns (and any `--kpis`) with the user first. Check `passed` is true and `hardcoded_number_cells` is 0.
4. `audit` the summary workbook. Hand it over only with zero CRITICAL and zero HIGH issues. MEDIUM `inconsistent_formula` notes on the generated summary sheet are expected layout notes; mention them in one line.
5. Deliver three files: `_clean.xlsx`, the `.pq` script and `_clean_summary.xlsx`.

### 2. Pre-flight CFO check
`model-health-auditor` -> `formula-debugger` -> re-audit

For "I'm sending this model to the CFO, check it first".

```bash
excel-toolkit audit model.xlsx
excel-toolkit inspect-formula model.xlsx --sheet Model --cell D14
excel-toolkit upgrade-formula model.xlsx --sheet Model --cell D14 --formula '=SUM(D5:D13)'
excel-toolkit audit model_upgraded.xlsx
```

1. `audit` the model. List CRITICAL and HIGH findings by cell (`Sheet!A1`).
2. For each CRITICAL or HIGH formula finding, `inspect-formula` the cell and explain the cause in a sentence.
3. Propose the replacement formula. Apply it with `upgrade-formula` only after the user agrees; add `--fill-down-to` when the whole column needs it. Each upgrade writes a new `_upgraded` copy, so chain later fixes on the newest copy.
4. Re-run `audit` on the final copy and report the before and after counts. A typed number flagged as `hardcoded_override` needs the user to say what the formula should be; never guess one.
5. If they want the remaining flags marked in the file, run `excel-toolkit annotate <final copy>`.

### 3. Ledger discrepancy
`messy-export-normalizer` -> `two-sheet-reconciler`

For "the ledger and the bank statement don't match".

```bash
excel-toolkit normalize ledger.xlsx
excel-toolkit normalize bank.xlsx
excel-toolkit suggest-keys ledger_clean.xlsx bank_clean.xlsx
excel-toolkit reconcile ledger_clean.xlsx bank_clean.xlsx --key-a "Invoice #" --amount-a Amount --key-b Reference --amount-b Amount
```

1. Normalize each side that is report-shaped (banners, subtotals, currency text). A side that is already a clean list can go straight to step 2.
2. `suggest-keys` and confirm the key pair and the amount column on each side with the user.
3. `reconcile`. Report Total A, Total B, the difference and each bridge line from the JSON. `unexplained` must be `0.00`; if it is not, stop and say so.
4. Deliver `<A>_reconciliation.xlsx` (Summary, Matched, Variances, Only_In_A, Only_In_B), plus the `.pq` scripts if exports were normalized.

## Notes
- LibreOffice (`soffice`) lets the tools recalculate copies to catch new Excel errors. Without it, results say `"mode": "static"` or `"values_source": "cached"`; tell the user the check was structural only.
- `--recalc off` speeds up `audit`, `verify`, `upgrade-formula`, `build-scenarios` and `build-summary` when a recalculation is not needed.
- The scenario builder is not part of a standard chain. Offer it after a clean audit when the user asks what-if questions about a model.
