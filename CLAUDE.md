# excel-toolkit — Engineering Guardrails

## Stack & Environment
- Python 3.12, Pydantic v2, openpyxl, pandas, FastMCP, FastAPI, pytest.
- Always run `pytest` after every change and fix failures before finishing.

## Non-Negotiable Rules
1. **Never mutate source `.xlsx` files.** All write operations must use `safe_save()` from `verifier.py`.
2. **Freeze `models.py` after Wave 1.** Skills may import from `models.py` or add new subclasses, but never break existing field names or types.
3. **Live formulas only.** Never write static Python-calculated totals into summary, KPI, or scenario output cells—always write Excel formula strings starting with `=`.
4. **Compact JSON outputs.** Every tool response must stay under ~8KB (~2,000 tokens). Never return raw full-sheet row dumps.
5. **openpyxl Formula Evaluation Rule:** `openpyxl` does not calculate formula results on save. In unit tests, assert formula strings using `data_only=False` (or invoke LibreOffice headless `soffice` when installed)—do not expect `data_only=True` to contain newly evaluated values.

## Layout

- `src/excel_toolkit/models.py`: shared Pydantic v2 schemas (frozen after Wave 1)
- `src/excel_toolkit/profiler.py`: builds a token-budgeted `WorkbookManifest`
- `src/excel_toolkit/verifier.py`: `safe_save()` and `verify_workbook()`
- `src/excel_toolkit/skills/`: Wave 2 skills (`auditor`, `formula_debugger`, `normalizer`, `reconciler`) and Wave 3 skills (`scenario_builder`, `summary_builder`); their response models live in `skills/schemas.py`, not in `models.py`
- `src/excel_toolkit/cli.py`: the `excel-toolkit` command line; every subcommand prints one JSON object under 8,000 characters
- `skills/<skill-name>/SKILL.md`: how an agent should use each skill through the CLI; `excel-toolkit-router` routes requests and defines the standard chains. `tests/test_skills.py` checks every documented flag against `cli.py`
- `tests/`: fixtures are generated programmatically; no binary fixtures are committed

## Dev

```bash
python3.12 -m venv .venv && .venv/bin/pip install -e .
.venv/bin/pytest
```
