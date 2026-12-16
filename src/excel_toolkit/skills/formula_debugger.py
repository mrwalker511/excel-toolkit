"""Formula Debugger & Upgrader: explain one formula, then rewrite it safely."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import coordinate_from_string, range_boundaries
from openpyxl.worksheet.worksheet import Worksheet

from .._util import MAX_JSON_BYTES, clip, is_formula, json_size
from ..verifier import safe_save, verify_workbook
from ._formula import (
    RANGE_SENSITIVE,
    VOLATILE_FUNCTIONS,
    Call,
    anchoring,
    if_depth,
    is_cell_address,
    is_external,
    parse,
    range_operands,
    render,
    rows_unanchored,
    split_ref,
)
from .schemas import FormulaInspection, FormulaTrap, PrecedentRef, UpgradeResult

MAX_PRECEDENTS = 20
MAX_SAMPLES = 5
MAX_KEY_SCAN = 5000
NESTED_IF_LIMIT = 3


def _open(path: Path, sheet_name: str) -> tuple[openpyxl.Workbook, openpyxl.Workbook, Worksheet, Worksheet]:
    wb_f = openpyxl.load_workbook(path, data_only=False)
    wb_v = openpyxl.load_workbook(path, data_only=True)
    if sheet_name not in wb_f.sheetnames:
        raise KeyError(f"Sheet '{sheet_name}' not found; sheets are {wb_f.sheetnames}")
    return wb_f, wb_v, wb_f[sheet_name], wb_v[sheet_name]


def _bounds(ws: Worksheet, address: str) -> tuple[int, int, int, int] | None:
    try:
        min_col, min_row, max_col, max_row = range_boundaries(address.replace("$", ""))
    except (ValueError, TypeError):
        return None
    min_col = min_col or 1
    min_row = min_row or 1
    max_col = max_col or ws.max_column
    max_row = max_row or ws.max_row
    return min_col, min_row, min(max_col, max(ws.max_column, min_col)), min(max_row, max(ws.max_row, min_row))


def _values(ws_v: Worksheet, ws_f: Worksheet, bounds, limit: int) -> list[Any]:
    """Cell values in a range, row by row: cached value, or formula text if none is stored."""
    min_col, min_row, max_col, max_row = bounds
    out: list[Any] = []
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            v = ws_v.cell(r, c).value
            if v is None:
                v = ws_f.cell(r, c).value
            if v is not None:
                out.append(v)
                if len(out) >= limit:
                    return out
    return out


def _resolve_name(wb: openpyxl.Workbook, ws: Worksheet, name: str) -> list[tuple[str, str]]:
    dn = ws.defined_names.get(name) or wb.defined_names.get(name)
    if dn is None:
        return []
    try:
        return [(s, a) for s, a in dn.destinations]
    except Exception:
        return []


def _precedents(wb_f, wb_v, ws_f, items) -> tuple[list[PrecedentRef], int]:
    refs = list(dict.fromkeys(range_operands(items)))
    out: list[PrecedentRef] = []
    for ref in refs:
        external = is_external(ref)
        sheet, addr = split_ref(ref, ws_f.title)
        targets: list[tuple[str, str]]
        if not external and not is_cell_address(addr):
            targets = _resolve_name(wb_f, ws_f, ref)  # defined name
            if not targets:
                out.append(PrecedentRef(ref=ref, sheet=sheet, address=addr, cross_sheet=False,
                                        exists=False, cell_count=0))
                continue
        else:
            targets = [(sheet, addr)]
        for t_sheet, t_addr in targets:
            exists = (not external) and t_sheet in wb_f.sheetnames
            count, samples = 0, []
            if exists:
                b = _bounds(wb_f[t_sheet], t_addr)
                if b:
                    count = (b[2] - b[0] + 1) * (b[3] - b[1] + 1)
                    samples = [clip(v, 30) for v in _values(wb_v[t_sheet], wb_f[t_sheet], b, MAX_SAMPLES)]
            out.append(PrecedentRef(
                ref=ref, sheet=t_sheet, address=t_addr, cross_sheet=t_sheet != ws_f.title,
                external=external, exists=exists, cell_count=count, anchored=anchoring(t_addr),
                sample_values=samples,
            ))
    return out[:MAX_PRECEDENTS], max(0, len(out) - MAX_PRECEDENTS)


def _key_traps(wb_f, wb_v, ws_f, call: Call, lookup_arg: int, key_arg: int | None) -> list[FormulaTrap]:
    """Check a lookup's key range for mixed text/number keys and numbers stored as text."""
    if lookup_arg >= len(call.args):
        return []
    refs = range_operands(call.args[lookup_arg])
    if not refs or is_external(refs[0]):
        return []
    sheet, addr = split_ref(refs[0], ws_f.title)
    if sheet not in wb_f.sheetnames:
        return []
    b = _bounds(wb_f[sheet], addr)
    if not b:
        return []
    min_col, min_row, max_col, max_row = b
    if call.name == "VLOOKUP":
        max_col = min_col  # first column holds the keys
    elif call.name == "HLOOKUP":
        max_row = min_row
    vals = _values(wb_v[sheet], wb_f[sheet], (min_col, min_row, max_col, max_row), MAX_KEY_SCAN)
    nums = sum(1 for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool))
    texts = [v for v in vals if isinstance(v, str)]
    numeric_texts = sum(1 for v in texts if re.fullmatch(r"\s*-?\d+(\.\d+)?\s*", v))
    traps: list[FormulaTrap] = []
    if nums and texts:
        traps.append(FormulaTrap(code="MIXED_KEY_TYPES", ref=refs[0], message=(
            f"{call.name} key range mixes {nums} numbers and {len(texts)} text values; "
            "matches silently fail when types differ.")))
    if numeric_texts:
        traps.append(FormulaTrap(code="NUMBERS_AS_TEXT_KEYS", ref=refs[0], message=(
            f"{numeric_texts} key(s) are numbers stored as text in {refs[0]}.")))
    return traps


def _suggest_upgrades(call: Call) -> tuple[str, str] | None:
    """VLOOKUP(key, table, n, FALSE) -> (XLOOKUP form, INDEX/MATCH form).

    XLOOKUP is written with the ``_xlfn.`` prefix that Excel needs in the file;
    INDEX/MATCH works in every Excel version and in LibreOffice.
    """
    if call.name != "VLOOKUP" or len(call.args) < 3:
        return None
    exact = len(call.args) >= 4 and render(call.args[3]).strip().upper() in ("FALSE", "0")
    table = render(call.args[1])
    try:
        n = int(render(call.args[2]))
    except ValueError:
        return None
    prefix, _, addr = table.rpartition("!")
    prefix = prefix + "!" if prefix else ""
    m = re.fullmatch(r"(\$?)([A-Za-z]{1,3})(\$?)(\d+):(\$?)([A-Za-z]{1,3})(\$?)(\d+)", addr)
    if not m or n < 1:
        return None
    _, c1, _, r1, _, _, _, r2 = m.groups()
    ret_col = get_column_letter(column_index_from_string(c1.upper()) + n - 1)
    # Table ranges are always anchored in the suggestion so it can be filled down safely.
    key_rng = f"{prefix}${c1.upper()}${r1}:${c1.upper()}${r2}"
    ret_rng = f"{prefix}${ret_col}${r1}:${ret_col}${r2}"
    key = render(call.args[0])
    xl = f"_xlfn.XLOOKUP({key},{key_rng},{ret_rng}" + ("" if exact else ",,-1") + ")"
    im = f"INDEX({ret_rng},MATCH({key},{key_rng},{0 if exact else 1}))"
    return xl, im


def _render_with(items, target: Call, replacement: str) -> str:
    out: list[str] = []
    for it in items:
        if it is target:
            out.append(replacement)
        elif isinstance(it, Call):
            out.append(f"{it.name}(" + ",".join(_render_with(a, target, replacement) for a in it.args) + ")")
        else:
            out.append(it.value)
    return "".join(out)


def inspect_cell_formula(path: str | Path, sheet_name: str, cell_coord: str) -> FormulaInspection:
    """Explain one cell: formula, cached value, precedents with samples, and structural traps."""
    path = Path(path)
    wb_f, wb_v, ws_f, ws_v = _open(path, sheet_name)
    try:
        coord = cell_coord.replace("$", "").upper()
        raw = ws_f[coord].value
        cached = ws_v[coord].value
        if not is_formula(raw):
            return FormulaInspection(file_name=path.name, sheet=sheet_name, cell=coord, formula=None,
                                     cached_value=clip(raw, 60))
        items, calls = parse(raw)
        precedents, extra = _precedents(wb_f, wb_v, ws_f, items)
        traps: list[FormulaTrap] = []
        suggestion: str | None = None
        alternative: str | None = None
        names = [c.name for c in calls]

        for call in calls:
            if call.name in ("VLOOKUP", "HLOOKUP"):
                traps.append(FormulaTrap(code="DEPRECATED_LOOKUP", message=(
                    f"{call.name} breaks when columns are inserted and only looks one way; "
                    "prefer XLOOKUP or INDEX/MATCH.")))
                last = render(call.args[3]).strip().upper() if len(call.args) >= 4 else ""
                if last in ("", "TRUE", "1"):
                    traps.append(FormulaTrap(code="APPROXIMATE_MATCH", message=(
                        f"{call.name} has no FALSE match flag, so it does an approximate match "
                        "on sorted data and can return a wrong row.")))
                traps += _key_traps(wb_f, wb_v, ws_f, call, 1, 0)
                if call.name == "VLOOKUP" and suggestion is None:
                    upgrades = _suggest_upgrades(call)
                    if upgrades:
                        suggestion = "=" + _render_with(items, call, upgrades[0])
                        alternative = "=" + _render_with(items, call, upgrades[1])
            elif call.name in ("XLOOKUP", "MATCH", "XMATCH", "LOOKUP"):
                traps += _key_traps(wb_f, wb_v, ws_f, call, 1, 0)

            sensitive = RANGE_SENSITIVE.get(call.name, ())
            arg_ids = range(len(call.args)) if sensitive is None else sensitive
            for i in arg_ids:
                if i >= len(call.args):
                    continue
                for ref in range_operands(call.args[i]):
                    _, addr = split_ref(ref, sheet_name)
                    if rows_unanchored(addr):
                        traps.append(FormulaTrap(code="UNANCHORED_RANGE", ref=ref, message=(
                            f"{ref} in {call.name} has no $ on its rows, so it shifts when the formula "
                            "is filled down; use absolute references.")))

        depth = if_depth(calls)
        if depth >= NESTED_IF_LIMIT:
            traps.append(FormulaTrap(code="NESTED_IF", message=(
                f"{depth} IFs nested inside each other; consider IFS, SWITCH or a lookup table.")))
        volatile = sorted({n for n in names if n in VOLATILE_FUNCTIONS})
        if volatile:
            traps.append(FormulaTrap(code="VOLATILE_FUNCTION", message=f"Uses volatile {', '.join(volatile)}."))
        for p in precedents:
            if p.external:
                traps.append(FormulaTrap(code="EXTERNAL_LINK", ref=p.ref, message="Reads from another workbook."))
            elif not p.exists:
                traps.append(FormulaTrap(code="BROKEN_REFERENCE", ref=p.ref,
                                         message=f"'{p.ref}' points to a sheet or name that does not exist."))
        if "#REF!" in raw.upper():
            traps.append(FormulaTrap(code="BROKEN_REFERENCE", message="Formula contains #REF!."))

        # de-duplicate traps while keeping order
        seen: set[tuple[str, str | None]] = set()
        traps = [t for t in traps if not ((t.code, t.ref) in seen or seen.add((t.code, t.ref)))]

        result = FormulaInspection(
            file_name=path.name, sheet=sheet_name, cell=coord, formula=raw, cached_value=clip(cached, 60),
            functions=list(dict.fromkeys(names)), if_nesting_depth=depth, precedents=precedents,
            precedents_truncated=extra, traps=traps, suggested_formula=suggestion,
            alternative_formula=alternative,
        )
        while json_size(result) > MAX_JSON_BYTES and result.precedents:
            result.precedents = result.precedents[:-1]
            result.precedents_truncated += 1
        return result
    finally:
        wb_f.close()
        wb_v.close()


def _fill_rows(start: str, fill_down_to: int | str | None) -> tuple[str, int, int]:
    col, row = coordinate_from_string(start)
    if fill_down_to is None:
        return col, row, row
    if isinstance(fill_down_to, str):
        f_col, end = coordinate_from_string(fill_down_to.replace("$", "").upper())
        if f_col != col:
            raise ValueError(f"fill_down_to {fill_down_to} must be in column {col}")
    else:
        end = int(fill_down_to)
    if end < row:
        raise ValueError("fill_down_to must be at or below the target cell")
    return col, row, end


def apply_formula_upgrade(
    path: str | Path,
    sheet_name: str,
    cell_coord: str,
    new_formula: str,
    fill_down_to: int | str | None = None,
    suffix: str = "_upgraded",
    recalc: bool | str = "auto",
) -> UpgradeResult:
    """Write ``new_formula`` (and its relative fill-down copies) to a safe-saved copy, then verify it.

    The source file is never modified. ``fill_down_to`` is a last row number or a
    coordinate in the same column (e.g. ``"D50"``).
    """
    path = Path(path)
    if not isinstance(new_formula, str) or not is_formula(new_formula.strip()):
        raise ValueError("new_formula must be a live Excel formula starting with '=' (CLAUDE.md rule 3)")
    new_formula = new_formula.strip()
    coord = cell_coord.replace("$", "").upper()
    col, first, last = _fill_rows(coord, fill_down_to)

    wb = openpyxl.load_workbook(path)
    if sheet_name not in wb.sheetnames:
        raise KeyError(f"Sheet '{sheet_name}' not found")
    ws = wb[sheet_name]
    old = ws[coord].value
    written: list[str] = []
    for r in range(first, last + 1):
        target = f"{col}{r}"
        formula = new_formula if r == first else Translator(new_formula, origin=coord).translate_formula(target)
        ws[target] = formula
        written.append(target)
    out = safe_save(wb, path, suffix=suffix)
    verification = verify_workbook(path, out, recalc=recalc)
    return UpgradeResult(
        source_file=path.name, output_path=str(out), sheet=sheet_name,
        cells_written=written[:20], cells_written_count=len(written),
        old_formula=clip(old, 120) if old is not None else None, new_formula=new_formula,
        passed=verification.passed, verification=verification,
    )
