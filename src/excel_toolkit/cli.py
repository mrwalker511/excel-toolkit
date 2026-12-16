"""``excel-toolkit`` command line: one subcommand per skill function.

Every command prints exactly one compact JSON object on stdout, kept under
8,000 characters (CLAUDE.md rule 4), and exits 0. On a bad input it prints
``{"error": ..., "type": ...}`` and exits 1. Source workbooks are never
modified: every write goes through ``safe_save()`` (CLAUDE.md rule 1).
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Sequence

from ._util import MAX_JSON_BYTES

RECALC = {"auto": "auto", "on": True, "off": False}


# --------------------------------------------------------------------------- output


def _plain(obj: Any) -> Any:
    if hasattr(obj, "model_dump"):
        return obj.model_dump(mode="json")
    if isinstance(obj, Path):
        return str(obj)
    if isinstance(obj, list):
        return [_plain(o) for o in obj]
    if isinstance(obj, dict):
        return {k: _plain(v) for k, v in obj.items()}
    return obj


def _encode(data: Any) -> str:
    return json.dumps(data, separators=(",", ":"), ensure_ascii=False, default=str)


def _longest_list(node: Any) -> list | None:
    best: list | None = None
    stack = [node]
    while stack:
        cur = stack.pop()
        if isinstance(cur, dict):
            stack.extend(cur.values())
        elif isinstance(cur, list):
            if cur and (best is None or len(_encode(cur)) > len(_encode(best))):
                best = cur
            stack.extend(cur)
    return best


def render(result: Any, limit: int = MAX_JSON_BYTES) -> str:
    """Compact JSON under ``limit`` characters; trims the largest list if ever needed."""
    data = _plain(result)
    text = _encode(data)
    while len(text) >= limit:
        target = _longest_list(data)
        if not target:
            break
        target.pop()
        if isinstance(data, dict):
            data["truncated"] = True
        text = _encode(data)
    if len(text) >= limit:  # pragma: no cover - only if a single scalar is huge
        text = _encode({"error": "result too large to print", "type": "OutputTooLarge"})
    return text


def _json_arg(value: str) -> Any:
    """A JSON value given inline or as @file.json."""
    raw = Path(value[1:]).read_text(encoding="utf-8") if value.startswith("@") else value
    try:
        return json.loads(raw)
    except json.JSONDecodeError as exc:
        raise ValueError(f"not valid JSON: {exc.msg} at position {exc.pos}") from exc


def _drivers_arg(value: str) -> list:
    if value.lstrip().startswith(("[", "{", "@")):
        data = _json_arg(value)
        return data if isinstance(data, list) else [data]
    return [v.strip() for v in value.split(",") if v.strip()]


# --------------------------------------------------------------------------- commands


def cmd_profile(a):
    from .profiler import profile_workbook
    return profile_workbook(a.path, max_json_bytes=a.max_bytes)


def cmd_verify(a):
    from .verifier import verify_workbook
    return verify_workbook(a.original, a.modified, recalc=RECALC[a.recalc])


def cmd_audit(a):
    from .skills.auditor import audit_workbook
    return audit_workbook(a.path, max_issues=a.max_issues, recalc=RECALC[a.recalc])


def cmd_annotate(a):
    from .skills.auditor import annotate_workbook
    return {"output_path": annotate_workbook(a.path, suffix=a.suffix)}


def cmd_inspect_formula(a):
    from .skills.formula_debugger import inspect_cell_formula
    return inspect_cell_formula(a.path, a.sheet, a.cell)


def cmd_upgrade_formula(a):
    from .skills.formula_debugger import apply_formula_upgrade
    return apply_formula_upgrade(a.path, a.sheet, a.cell, a.formula, fill_down_to=a.fill_down_to,
                                 suffix=a.suffix, recalc=RECALC[a.recalc])


def cmd_analyze_export(a):
    from .skills.normalizer import analyze_messy_export
    return analyze_messy_export(a.path, sheet_name=a.sheet)


def cmd_normalize(a):
    from .skills.normalizer import normalize_export
    return normalize_export(a.path, sheet_name=a.sheet, suffix=a.suffix, table_name=a.table_name,
                            drop_duplicates=not a.keep_duplicates)


def cmd_suggest_keys(a):
    from .skills.reconciler import suggest_join_keys
    return {"candidates": suggest_join_keys(a.path_a, a.path_b, sheet_a=a.sheet_a, sheet_b=a.sheet_b,
                                            header_row_a=a.header_row_a, header_row_b=a.header_row_b,
                                            top_n=a.top)}


def cmd_reconcile(a):
    from .skills.reconciler import reconcile_sheets
    return reconcile_sheets(a.path_a, a.path_b, a.key_a, a.amount_a, key_b=a.key_b, amount_b=a.amount_b,
                            sheet_a=a.sheet_a, sheet_b=a.sheet_b, header_row_a=a.header_row_a,
                            header_row_b=a.header_row_b, tolerance=a.tolerance, suffix=a.suffix)


def cmd_detect_drivers(a):
    from .skills.scenario_builder import detect_driver_candidates
    return detect_driver_candidates(a.path, a.sheet, max_candidates=a.max_candidates,
                                    min_total_dependents=a.min_dependents)


def cmd_build_scenarios(a):
    from .skills.scenario_builder import build_scenario_model
    sens = _json_arg(a.sensitivity) if a.sensitivity else None
    return build_scenario_model(a.path, a.sheet, _drivers_arg(a.drivers), a.output_cell, sens,
                                suffix=a.suffix, recalc=RECALC[a.recalc])


def cmd_build_summary(a):
    from .skills.summary_builder import build_executive_summary
    kpis = _json_arg(a.kpis) if a.kpis else None
    return build_executive_summary(
        a.path, a.data_sheet, kpis, a.group_by, a.value, date_col=a.date, commentary_bullets=a.bullet,
        period=a.period, max_groups=a.max_groups, value_format=a.value_format, chart_type=a.chart,
        header_row=a.header_row, suffix=a.suffix, recalc=RECALC[a.recalc],
    )


# --------------------------------------------------------------------------- parser


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="excel-toolkit",
        allow_abbrev=False,
        description="Safe Excel workbook tools. Each command prints one JSON object (< 8,000 characters).",
    )
    sub = p.add_subparsers(dest="command", required=True, metavar="COMMAND")

    def add(name: str, func, help_text: str) -> argparse.ArgumentParser:
        sp = sub.add_parser(name, help=help_text, description=help_text, allow_abbrev=False)
        sp.set_defaults(func=func)
        return sp

    def recalc(sp):
        sp.add_argument("--recalc", choices=sorted(RECALC), default="auto",
                        help="Recalculate with LibreOffice: auto (if installed), on or off.")

    sp = add("profile", cmd_profile, "Token-budgeted overview of a workbook's sheets, columns and samples.")
    sp.add_argument("path")
    sp.add_argument("--max-bytes", type=int, default=MAX_JSON_BYTES)

    sp = add("verify", cmd_verify, "Check that a modified copy introduces no new Excel errors.")
    sp.add_argument("original")
    sp.add_argument("modified")
    recalc(sp)

    sp = add("audit", cmd_audit, "Model Health audit: hardcodes, broken patterns, errors, volatile functions, links.")
    sp.add_argument("path")
    sp.add_argument("--max-issues", type=int, default=30)
    recalc(sp)

    sp = add("annotate", cmd_annotate, "Write a highlighted, commented copy of a workbook's audit findings.")
    sp.add_argument("path")
    sp.add_argument("--suffix", default="_audited")

    sp = add("inspect-formula", cmd_inspect_formula, "Explain one cell's formula, its precedents and traps.")
    sp.add_argument("path")
    sp.add_argument("--sheet", required=True)
    sp.add_argument("--cell", required=True)

    sp = add("upgrade-formula", cmd_upgrade_formula, "Write a new formula (optionally filled down) to a copy.")
    sp.add_argument("path")
    sp.add_argument("--sheet", required=True)
    sp.add_argument("--cell", required=True)
    sp.add_argument("--formula", required=True)
    sp.add_argument("--fill-down-to", default=None, help="Last row number or a cell such as D50.")
    sp.add_argument("--suffix", default="_upgraded")
    recalc(sp)

    sp = add("analyze-export", cmd_analyze_export, "Read-only analysis of a messy report export.")
    sp.add_argument("path")
    sp.add_argument("--sheet", default=None)

    sp = add("normalize", cmd_normalize, "Clean a messy export into an Excel Table plus a Power Query script.")
    sp.add_argument("path")
    sp.add_argument("--sheet", default=None)
    sp.add_argument("--suffix", default="_clean")
    sp.add_argument("--table-name", default=None)
    sp.add_argument("--keep-duplicates", action="store_true")

    def two_sheet(sp):
        sp.add_argument("path_a")
        sp.add_argument("path_b")
        sp.add_argument("--sheet-a", default=None)
        sp.add_argument("--sheet-b", default=None)
        sp.add_argument("--header-row-a", type=int, default=1)
        sp.add_argument("--header-row-b", type=int, default=1)

    sp = add("suggest-keys", cmd_suggest_keys, "Rank likely join-key column pairs between two lists.")
    two_sheet(sp)
    sp.add_argument("--top", type=int, default=5)

    sp = add("reconcile", cmd_reconcile, "Reconcile two lists by key with an exact bridge and a 5-tab workbook.")
    two_sheet(sp)
    sp.add_argument("--key-a", required=True)
    sp.add_argument("--amount-a", required=True)
    sp.add_argument("--key-b", default=None)
    sp.add_argument("--amount-b", default=None)
    sp.add_argument("--tolerance", default="0.00")
    sp.add_argument("--suffix", default="_reconciliation")

    sp = add("detect-drivers", cmd_detect_drivers, "Rank typed inputs on a sheet by downstream formula fan-out.")
    sp.add_argument("path")
    sp.add_argument("--sheet", required=True)
    sp.add_argument("--max-candidates", type=int, default=10)
    sp.add_argument("--min-dependents", type=int, default=2)

    sp = add("build-scenarios", cmd_build_scenarios,
             "Add an Assumptions tab with a Base/Upside/Downside switch and an optional sensitivity grid.")
    sp.add_argument("path")
    sp.add_argument("--sheet", required=True)
    sp.add_argument("--drivers", required=True, help="Comma-separated cells (B2,B3) or JSON list, or @file.json.")
    sp.add_argument("--output-cell", required=True)
    sp.add_argument("--sensitivity", default=None, help='JSON such as {"row_driver":"B2","col_driver":"B3"} or @file.')
    sp.add_argument("--suffix", default="_scenarios")
    recalc(sp)

    sp = add("build-summary", cmd_build_summary, "Insert a formula-driven Executive_Summary sheet at the front.")
    sp.add_argument("path")
    sp.add_argument("--data-sheet", required=True)
    sp.add_argument("--group-by", required=True)
    sp.add_argument("--value", required=True)
    sp.add_argument("--date", default=None)
    sp.add_argument("--kpis", default=None, help="JSON list of 3 to 5 KPI specs, or @file.json.")
    sp.add_argument("--bullet", action="append", default=None, help="A Key Takeaways bullet; repeat for more.")
    sp.add_argument("--period", choices=["month", "quarter", "year"], default="month")
    sp.add_argument("--max-groups", type=int, default=12)
    sp.add_argument("--value-format", choices=["currency", "number", "integer"], default="currency")
    sp.add_argument("--chart", choices=["auto", "bar", "line"], default="auto")
    sp.add_argument("--header-row", type=int, default=None)
    sp.add_argument("--suffix", default="_summary")
    recalc(sp)
    return p


def main(argv: Sequence[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        result = args.func(args)
    except Exception as exc:  # report every failure as JSON so agents can read it
        print(render({"error": str(exc)[:1000], "type": type(exc).__name__}))
        return 1
    print(render(result))
    return 0


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
