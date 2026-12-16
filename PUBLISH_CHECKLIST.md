# Publish checklist: excel-toolkit skills for RunLayer

Seven skills, one per folder under `skills/`. Each `SKILL.md` opens with YAML frontmatter (`name`, `description`) and calls only the `excel-toolkit` command line. The full `description` to paste is the frontmatter line in each file; the column below is a one-line summary.

| # | Skill folder | `name` | One-line description | Trigger phrases | CLI commands |
|---|---|---|---|---|---|
| 1 | `skills/excel-toolkit-router/` | `excel-toolkit-router` | Routes any spreadsheet request to the right skill and runs the three standard chains. | "help with this spreadsheet", "turn this export into a board tab", "check this before the CFO sees it", "ledger doesn't match the bank" | `profile` + every command below (chains) |
| 2 | `skills/messy-export-normalizer/` | `messy-export-normalizer` | Cleans a report-style export into an Excel Table and always delivers a Power Query script. | "clean up this export", "this file is a mess", "make this filterable", "ERP/bank/CRM export" | `analyze-export`, `normalize` |
| 3 | `skills/executive-summary-builder/` | `executive-summary-builder` | Adds a front Executive_Summary sheet of live-formula KPIs, breakdown, trend, chart and takeaways. | "executive summary", "one-pager", "dashboard tab", "KPI scorecard", "board tab" | `build-summary` |
| 4 | `skills/model-health-auditor/` | `model-health-auditor` | Audits a model for hardcodes, broken patterns, errors, volatile functions and external links. | "can I trust this model?", "audit this workbook", "find hardcodes", "is this safe to send?" | `profile`, `audit`, `annotate` |
| 5 | `skills/formula-debugger/` | `formula-debugger` | Explains one formula's precedents and traps, then applies a safer formula to a verified copy. | "this formula is wrong", "why #N/A?", "replace this VLOOKUP", "fix this lookup" | `inspect-formula`, `upgrade-formula`, `verify` |
| 6 | `skills/two-sheet-reconciler/` | `two-sheet-reconciler` | Reconciles two lists by key with an exact bridge and a 5-tab live-formula workbook. | "why don't these reports agree?", "reconcile ledger to bank", "match invoices to payments" | `suggest-keys`, `reconcile` |
| 7 | `skills/scenario-sensitivity-builder/` | `scenario-sensitivity-builder` | Adds a Base/Upside/Downside switch on an Assumptions tab and an optional live sensitivity grid. | "add scenarios", "what if price goes up 10%", "base/upside/downside", "sensitivity table" | `detect-drivers`, `build-scenarios` |

## Before publishing

- [ ] Install the package where the plugin runs: `pip install -e .` (Python 3.12) puts `excel-toolkit` on PATH. Check with `excel-toolkit --help`.
- [ ] Install LibreOffice (`soffice`) on that machine if you want recalculation checks; without it, checks are structural only and results say so.
- [ ] Run `pytest` and confirm it is all green (includes `tests/test_skills.py`, which re-checks frontmatter, no server/API references, and every documented flag against `cli.py`).
- [ ] Publish `excel-toolkit-router` alongside the six task skills; the router names them by their `name` values above.
- [ ] Copy each folder whole (`skills/<name>/SKILL.md`). The skills hold no secrets or credentials.

## Command reference

Every command prints one JSON object under 8,000 characters and exits 0; errors print `{"error", "type"}` and exit 1. Run `excel-toolkit <command> --help` for the full flag list.

| Command | What it does | Writes |
|---|---|---|
| `profile` | Token-budgeted overview of a workbook's sheets, columns and samples. | nothing (read-only) |
| `verify` | Check that a modified copy introduces no new Excel errors. | nothing (read-only) |
| `audit` | Model Health audit: hardcodes, broken patterns, errors, volatile functions, links. | nothing (read-only) |
| `annotate` | Write a highlighted, commented copy of a workbook's audit findings. | `_audited.xlsx` |
| `inspect-formula` | Explain one cell's formula, its precedents and traps. | nothing (read-only) |
| `upgrade-formula` | Write a new formula (optionally filled down) to a copy. | `_upgraded.xlsx` |
| `analyze-export` | Read-only analysis of a messy report export. | nothing (read-only) |
| `normalize` | Clean a messy export into an Excel Table plus a Power Query script. | `_clean.xlsx` + `_clean.pq` |
| `suggest-keys` | Rank likely join-key column pairs between two lists. | nothing (read-only) |
| `reconcile` | Reconcile two lists by key with an exact bridge and a 5-tab workbook. | `_reconciliation.xlsx` |
| `detect-drivers` | Rank typed inputs on a sheet by downstream formula fan-out. | nothing (read-only) |
| `build-scenarios` | Add an Assumptions tab with a Base/Upside/Downside switch and an optional sensitivity grid. | `_scenarios.xlsx` |
| `build-summary` | Insert a formula-driven Executive_Summary sheet at the front. | `_summary.xlsx` |
