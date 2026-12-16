# excel-toolkit

Safe, token-budgeted Excel tools for agents: workbook profiling and verification (Wave 1) plus six skills: Model Health Auditor, Formula Debugger & Upgrader, Messy Export Normalizer and Two-Sheet Reconciler (Wave 2), and Scenario & Sensitivity Builder and Executive Summary Builder (Wave 3).

See `CLAUDE.md` for the rules every change follows and `skills/*/SKILL.md` for how each skill is used.

```bash
python3.12 -m venv .venv && .venv/bin/pip install -e .
.venv/bin/pytest
```
