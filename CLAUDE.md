# excel-toolkit: rules for every change

These rules are non-negotiable. Read them before touching any code in this repo.

1. **Never mutate source `.xlsx` files.** All writes must use `safe_save()` from `verifier.py`.
2. **Freeze `models.py` after Wave 1.** Additive subclasses only; never break existing fields.
3. **Live formulas only.** Never write static Python-calculated totals into summary, KPI, or scenario cells; always write Excel formulas starting with `=`.
4. **Keep all tool JSON responses under 8KB (~2,000 tokens).** Never return raw full-sheet dumps.
5. **`openpyxl` does not evaluate formulas on save.** Assert formula strings with `data_only=False` in unit tests unless LibreOffice `soffice` is invoked.

## Layout

- `src/excel_toolkit/models.py`: shared Pydantic v2 schemas (frozen after Wave 1)
- `src/excel_toolkit/profiler.py`: builds a token-budgeted `WorkbookManifest`
- `src/excel_toolkit/verifier.py`: `safe_save()` and `verify_workbook()`
- `src/excel_toolkit/skills/`: Wave 2 skills (`auditor`, `formula_debugger`, `normalizer`, `reconciler`); their response models live in `skills/schemas.py`, not in `models.py`
- `skills/<skill-name>/SKILL.md`: how an agent should use each skill
- `tests/`: fixtures are generated programmatically; no binary fixtures are committed

## Dev

```bash
python3.12 -m venv .venv && .venv/bin/pip install -e .
.venv/bin/pytest
```
