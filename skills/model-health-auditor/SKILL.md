---
name: model-health-auditor
description: Audit an Excel model for overwritten formulas, broken formula patterns, live errors, volatile functions and external links, then hand back a highlighted, commented copy. Use when someone asks whether a workbook or financial model is safe, healthy or trustworthy, or wants its risky cells flagged.
---

# Model Health Auditor

Python module: `excel_toolkit.skills.auditor`

## Command line

```bash
excel-toolkit profile model.xlsx
excel-toolkit audit model.xlsx --max-issues 30
excel-toolkit annotate model.xlsx --suffix _audited
```

Every command prints one JSON object (always under 8,000 characters) and exits 0; a bad input prints `{"error": ..., "type": ...}` and exits 1. Add `--recalc off` to skip the LibreOffice recalculation where a command offers it.

## When to use
- "Can I trust this model?", "audit this workbook", "find hardcodes", "why are the totals off?"
- Before handing a model to someone else, or before editing it.

## Steps
1. Run `profile_workbook(path)` first if you have not seen the workbook, to learn its sheets and shape.
2. Run `audit_workbook(path)`. It returns an `AuditReport` (JSON under 8 KB): counts by severity and rule, plus the most severe issues first.
3. Summarise for the user: the CRITICAL and HIGH findings by cell, then the counts for the rest. Quote cells as `Sheet!A1`.
4. If they want the flags in the file, run `annotate_workbook(path)` (or pass the report). It writes `<name>_audited.xlsx` through `safe_save`: flagged cells get a `#FFF59D` fill and a comment naming the rule. Formulas and values are not changed.

## Rules and severities (deterministic)

| Rule | Name | Finding | Severity |
|---|---|---|---|
| AUD001 | hardcoded_override | Typed number inside a row or column that is at least 70% formulas (a leading seed value is allowed) | HIGH |
| AUD002 | inconsistent_formula | Formula whose R1C1 pattern differs from the line's dominant pattern (at least 60% share); an edge `SUM`/`SUBTOTAL`-style total is allowed | MEDIUM |
| AUD003 | active_error | Formula result is `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!` or `#NULL!`, or formula text holds `#REF!` | CRITICAL |
| AUD003 | active_error | Error value typed into a cell | HIGH |
| AUD004 | volatile_function | `OFFSET`, `INDIRECT`, `RAND`, `RANDBETWEEN`, `RANDARRAY` | MEDIUM |
| AUD004 | volatile_function | `NOW`, `TODAY` | LOW |
| AUD005 | external_link | Reference to another workbook (`[1]Sheet!A1`, `[Book.xlsx]Sheet!A1`) | HIGH |

Ordering is severity, then sheet order, then row and column, so the same file always gives the same report.

## Notes
- Error values need calculated results. If the file has no stored results (for example it was last saved by openpyxl), the auditor recalculates a temporary copy with LibreOffice when `soffice` is installed; `values_source` says which happened.
- openpyxl drops charts, images and some formatting on save. Say so before handing back an annotated copy of a workbook that has them.
- Follow CLAUDE.md: never overwrite the source; never paste a calculated value over a flagged formula as a "fix".
