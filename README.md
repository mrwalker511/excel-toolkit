# excel-toolkit

Safe, token-budgeted Excel tools for agents: workbook profiling and verification (Wave 1) plus six skills: Model Health Auditor, Formula Debugger & Upgrader, Messy Export Normalizer and Two-Sheet Reconciler (Wave 2), and Scenario & Sensitivity Builder and Executive Summary Builder (Wave 3). Wave 4 adds the `excel-toolkit` command line and the `excel-toolkit-router` skill that chains them, packaged for RunLayer (see `PUBLISH_CHECKLIST.md`).

See `CLAUDE.md` for the rules every change follows and `skills/*/SKILL.md` for how each skill is used.

```bash
python3.12 -m venv .venv && .venv/bin/pip install -e .
.venv/bin/pytest
```

## Command line

```bash
excel-toolkit --help
excel-toolkit normalize export.xlsx
excel-toolkit build-summary export_clean.xlsx --data-sheet "Sales Export" --group-by Region --value Amount --date "Invoice Date"
excel-toolkit audit export_clean_summary.xlsx
```

Every command prints one JSON object under 8,000 characters. `python -m excel_toolkit` works the same way.
