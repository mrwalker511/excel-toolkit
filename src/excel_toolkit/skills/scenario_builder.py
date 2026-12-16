"""Scenario & Sensitivity Builder.

``detect_driver_candidates`` ranks typed numeric inputs by how many formulas sit
downstream of them. ``build_scenario_model`` moves chosen drivers onto a new
``Assumptions`` tab with Base / Upside / Downside / Active columns, rewires the
model to the Active column, and optionally adds a 2-way sensitivity grid.

Everything written is a live formula (CLAUDE.md rule 3). The sensitivity grid
and the per-scenario output row are built by *inlining*: the output formula is
expanded through its precedents, with the chosen drivers replaced by the grid's
headers, so every cell recalculates in Excel or LibreOffice without Data Tables
or macros. Structures that cannot be inlined safely raise ``UnsupportedFormula``
instead of producing a wrong grid.
"""

from __future__ import annotations

from collections import deque
from pathlib import Path
from typing import Any, Iterable, Sequence

import openpyxl
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.formula.tokenizer import Token
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string, range_boundaries
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

from .._util import clip, is_formula
from ..verifier import safe_save
from ._build import BOX, INPUT_FILL, INPUT_FONT, autofit, fit_json, quote_sheet, run_checks, style_header
from ._formula import is_external, normalize_name, split_ref, tokens
from .schemas import (
    DriverCandidate,
    DriverScan,
    DriverSpec,
    ScenarioBuildResult,
    ScenarioDriverRow,
    SensitivityInfo,
    SensitivitySpec,
)

ASSUMPTIONS = "Assumptions"
SCENARIOS = ("Base", "Upside", "Downside")
SCENARIO_COLS = ("C", "D", "E")
ACTIVE_COL = "F"
FIRST_DRIVER_ROW = 5
MAX_DRIVERS = 30
MAX_FORMULA_LEN = 8000  # Excel's hard limit is 8,192 characters
MAX_RANGE_ARGS = 255  # Excel's limit on function arguments
VARIADIC = frozenset({"SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA", "PRODUCT"})
RED, YELLOW, GREEN = "FFF8696B", "FFFFEB84", "FF63BE7B"

Key = tuple[str, int, int]  # (sheet, row, col)
Box = tuple[str, int, int, int, int]  # (sheet, min_row, min_col, max_row, max_col)


class UnsupportedFormula(ValueError):
    """The output's formula chain cannot be expanded into a safe live formula."""


def _is_number(v: Any) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _formula_text(v: Any) -> str | None:
    if is_formula(v):
        return v
    text = getattr(v, "text", None)  # ArrayFormula
    return text if is_formula(text) else None


def _absolute(addr: str) -> str:
    """'B5:C$9' -> '$B$5:$C$9'; 'A:A' -> '$A:$A'."""
    parts = []
    for part in addr.replace("$", "").split(":"):
        letters = "".join(ch for ch in part if ch.isalpha())
        digits = part[len(letters):]
        parts.append((f"${letters}" if letters else "") + (f"${digits}" if digits else ""))
    return ":".join(parts)


class _Graph:
    """Precedent graph over every sheet of a workbook (formula text, not results)."""

    def __init__(self, wb: openpyxl.Workbook):
        self.wb = wb
        self.sheets = {ws.title: ws for ws in wb.worksheets if isinstance(ws, Worksheet)}
        self.cells: dict[Key, Any] = {}
        self.by_sheet: dict[str, list[tuple[int, int]]] = {}
        self.formulas: dict[str, list[tuple[int, int]]] = {}
        for name, ws in self.sheets.items():
            cells, forms = [], []
            for row in ws.iter_rows():
                for c in row:
                    if c.value is None:
                        continue
                    self.cells[(name, c.row, c.column)] = c.value
                    cells.append((c.row, c.column))
                    if _formula_text(c.value):
                        forms.append((c.row, c.column))
            self.by_sheet[name] = cells
            self.formulas[name] = forms
        self.unresolved: set[str] = set()
        self._boxes: dict[Key, list[tuple[str, list[Box] | None]]] = {}
        self._kids: dict[Key, list[Key]] = {}
        self._memo: dict[frozenset, dict[Key, bool]] = {}

    # ---------------------------------------------------------------- resolution

    def resolve(self, ref: str, sheet: str) -> list[Box] | None:
        if is_external(ref):
            return None
        sh, addr = split_ref(ref, sheet)
        if sh in self.sheets:
            try:
                min_col, min_row, max_col, max_row = range_boundaries(addr.replace("$", ""))
            except (ValueError, TypeError):
                min_col = None
                min_row = max_row = max_col = None
                if "!" in ref:
                    return None
            else:
                ws = self.sheets[sh]
                if min_row is None:
                    min_row, max_row = 1, max(ws.max_row, 1)
                if min_col is None:
                    min_col, max_col = 1, max(ws.max_column, 1)
                return [(sh, min_row, min_col, max_row, max_col)]
        # a defined name (workbook scope)
        dn = self.wb.defined_names.get(ref)
        if dn is None:
            return None
        boxes: list[Box] = []
        try:
            for dsheet, dcoord in dn.destinations:
                got = self.resolve(f"{quote_sheet(dsheet)}!{dcoord}", sheet)
                if not got:
                    return None
                boxes.extend(got)
        except Exception:
            return None
        return boxes or None

    def boxes(self, key: Key) -> list[tuple[str, list[Box] | None]]:
        """(operand text, resolved boxes or None) for each range operand in the cell's formula."""
        if key not in self._boxes:
            text = _formula_text(self.cells.get(key))
            out: list[tuple[str, list[Box] | None]] = []
            if text:
                for t in tokens(text):
                    if t.type == Token.OPERAND and t.subtype == Token.RANGE:
                        got = self.resolve(t.value, key[0])
                        if got is None:
                            self.unresolved.add(t.value)
                        out.append((t.value, got))
            self._boxes[key] = out
        return self._boxes[key]

    def cells_in(self, box: Box, formulas_only: bool = False) -> list[Key]:
        sh, r0, c0, r1, c1 = box
        pool = self.formulas[sh] if formulas_only else self.by_sheet[sh]
        return [(sh, r, c) for r, c in pool if r0 <= r <= r1 and c0 <= c <= c1]

    def kids(self, key: Key) -> list[Key]:
        """Formula cells this cell's formula reads."""
        if key not in self._kids:
            found: list[Key] = []
            for _text, bxs in self.boxes(key):
                for b in bxs or []:
                    found.extend(self.cells_in(b, formulas_only=True))
            self._kids[key] = found
        return self._kids[key]

    # ---------------------------------------------------------------- dependency

    def _hits_target(self, key: Key, targets: frozenset) -> bool:
        for _text, bxs in self.boxes(key):
            for sh, r0, c0, r1, c1 in bxs or []:
                for tsh, tr, tc in targets:
                    if tsh == sh and r0 <= tr <= r1 and c0 <= tc <= c1:
                        return True
        return False

    def depends(self, start: Key, targets: frozenset) -> bool:
        """True when ``start`` is one of ``targets`` or reads one, directly or indirectly."""
        memo = self._memo.setdefault(targets, {})
        if start in memo:
            return memo[start]
        stack, on_path = [start], set()
        while stack:
            k = stack[-1]
            if k in memo:
                stack.pop()
                continue
            if k in targets:
                memo[k] = True
                stack.pop()
                continue
            if not _formula_text(self.cells.get(k)):
                memo[k] = False
                stack.pop()
                continue
            if self._hits_target(k, targets):
                memo[k] = True
                stack.pop()
                continue
            kids = self.kids(k)
            pending = [c for c in kids if c not in memo and c not in on_path]
            if pending and k not in on_path:
                on_path.add(k)
                stack.extend(pending)
                continue
            memo[k] = any(memo.get(c, False) for c in kids)
            on_path.discard(k)
            stack.pop()
        return memo[start]

    # ---------------------------------------------------------------- inlining

    def abs_ref(self, key: Key) -> str:
        sh, r, c = key
        return f"{quote_sheet(sh)}!${get_column_letter(c)}${r}"

    def qualified(self, text: str, sheet: str) -> str:
        """Absolute, sheet-qualified form of a reference that does not need expanding."""
        if "!" not in text and self.wb.defined_names.get(text) is not None:
            return text  # a workbook-scope name is valid on any sheet
        sh, addr = split_ref(text, sheet)
        return f"{quote_sheet(sh)}!{_absolute(addr)}"

    def inline(self, start: Key, subs: dict[Key, str]) -> str:
        """Expression for ``start`` with each key in ``subs`` replaced by its text."""
        try:
            return _Inliner(self, subs).expand(start)
        except RecursionError as exc:
            raise UnsupportedFormula("dependency chain is too deep to expand") from exc


class _Inliner:
    def __init__(self, graph: _Graph, subs: dict[Key, str]):
        self.g = graph
        self.subs = subs
        self.targets = frozenset(subs)
        self.cache: dict[Key, str] = {}
        self.active: set[Key] = set()

    def dependent(self, key: Key) -> bool:
        return key in self.subs or self.g.depends(key, self.targets)

    def expand(self, key: Key) -> str:
        if key in self.subs:
            return self.subs[key]
        if not self.g.depends(key, self.targets):
            return self.g.abs_ref(key)
        if key in self.cache:
            return self.cache[key]
        where = f"{key[0]}!{get_column_letter(key[2])}{key[1]}"
        if key in self.active:
            raise UnsupportedFormula(f"circular reference through {where}")
        raw = self.g.cells[key]
        if not isinstance(raw, str):
            raise UnsupportedFormula(f"array formula at {where} cannot be expanded")
        self.active.add(key)
        toks = tokens(raw)
        out: list[str] = []
        funcs: list[str] = []
        for i, t in enumerate(toks):
            if t.type == Token.FUNC and t.subtype == Token.OPEN:
                funcs.append(normalize_name(t.value))
                out.append(t.value)
            elif t.type == Token.PAREN and t.subtype == Token.OPEN:
                funcs.append("(")
                out.append(t.value)
            elif t.subtype == Token.CLOSE and t.type in (Token.FUNC, Token.PAREN):
                if funcs:
                    funcs.pop()
                out.append(t.value)
            elif t.type == Token.OPERAND and t.subtype == Token.RANGE:
                out.append(self.operand(key, t.value, toks, i, funcs))
            elif t.type == Token.WSPACE:
                out.append(" ")
            else:
                out.append(t.value)
        self.active.discard(key)
        result = "(" + "".join(out) + ")"
        if len(result) > MAX_FORMULA_LEN:
            raise UnsupportedFormula(
                f"expanded formula would exceed {MAX_FORMULA_LEN} characters (Excel's limit is 8,192)"
            )
        self.cache[key] = result
        return result

    def operand(self, key: Key, text: str, toks: list[Token], i: int, funcs: list[str]) -> str:
        boxes = self.g.resolve(text, key[0])
        if boxes is None:
            raise UnsupportedFormula(f"cannot resolve reference {clip(text, 40)} at {key[0]}")
        if len(boxes) == 1 and boxes[0][1] == boxes[0][3] and boxes[0][2] == boxes[0][4]:
            sh, r, c, _, _ = boxes[0]
            if not self.dependent((sh, r, c)):
                return self.g.qualified(text, key[0])  # keeps a defined name readable
            return self.expand((sh, r, c))
        members = [k for b in boxes for k in self.g.cells_in(b)]
        if not any(self.dependent(k) for k in members):
            return self.g.qualified(text, key[0])
        prev = toks[i - 1] if i else None
        nxt = toks[i + 1] if i + 1 < len(toks) else None
        opens = prev is not None and (
            (prev.type == Token.FUNC and prev.subtype == Token.OPEN)
            or (prev.type == Token.SEP and prev.subtype == Token.ARG)
        )
        closes = nxt is not None and (
            (nxt.type == Token.FUNC and nxt.subtype == Token.CLOSE)
            or (nxt.type == Token.SEP and nxt.subtype == Token.ARG)
        )
        if not (funcs and funcs[-1] in VARIADIC and opens and closes):
            via = funcs[-1] if funcs and funcs[-1] != "(" else "an operator"
            raise UnsupportedFormula(
                f"range {clip(text, 40)} reaches the output through {via}; only whole-range arguments of "
                "SUM, AVERAGE, MIN, MAX, COUNT, COUNTA and PRODUCT can be expanded"
            )
        if len(members) > MAX_RANGE_ARGS:
            raise UnsupportedFormula(f"range {clip(text, 40)} has more than {MAX_RANGE_ARGS} cells to expand")
        return ",".join(self.expand(k) for k in members)


# --------------------------------------------------------------------------- helpers


def _label_for(ws: Worksheet, row: int, col: int) -> str | None:
    """Nearest text to the left on the same row, else just above in the same column."""
    for c in range(col - 1, 0, -1):
        v = ws.cell(row, c).value
        if isinstance(v, str) and v.strip() and not is_formula(v):
            return clip(v.strip(), 40)
    for r in range(row - 1, max(row - 3, 0), -1):
        v = ws.cell(r, col).value
        if isinstance(v, str) and v.strip() and not is_formula(v):
            return clip(v.strip(), 40)
    return None


def _parse_cell(ref: str, default_sheet: str) -> tuple[str, str]:
    sheet, addr = split_ref(ref.strip(), default_sheet)
    addr = addr.replace("$", "").upper()
    try:
        coordinate_from_string(addr)
    except ValueError as exc:
        raise ValueError(f"'{ref}' is not a single cell reference") from exc
    if ":" in addr:
        raise ValueError(f"'{ref}' is a range; give one cell")
    return sheet, addr


def _key(sheet: str, addr: str) -> Key:
    col, row = coordinate_from_string(addr)
    return sheet, row, column_index_from_string(col)


# --------------------------------------------------------------------------- detection


def detect_driver_candidates(
    path: str | Path,
    sheet_name: str,
    max_candidates: int = 10,
    min_total_dependents: int = 2,
    include_range_members: bool = False,
) -> DriverScan:
    """Rank typed numeric inputs on ``sheet_name`` by downstream formula fan-out.

    A candidate is a typed number (not a formula) that at least one formula reads.
    Numbers only ever read inside multi-cell ranges (a data column feeding a SUM)
    are skipped unless ``include_range_members`` is True. Read-only.
    """
    path = Path(path)
    wb = openpyxl.load_workbook(path, data_only=False)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"sheet '{sheet_name}' not found; sheets are {wb.sheetnames}")
        g = _Graph(wb)
        ws = g.sheets[sheet_name]
        inputs = {(r, c): g.cells[(sheet_name, r, c)] for r, c in g.by_sheet[sheet_name]
                  if _is_number(g.cells[(sheet_name, r, c)])}
        direct: dict[tuple[int, int], set[Key]] = {}
        singles: set[tuple[int, int]] = set()
        rev: dict[Key, set[Key]] = {}
        for sh, forms in g.formulas.items():
            for r, c in forms:
                fkey = (sh, r, c)
                for _text, bxs in g.boxes(fkey):
                    for b in bxs or []:
                        bsh, r0, c0, r1, c1 = b
                        if bsh == sheet_name:
                            if r0 == r1 and c0 == c1:
                                if (r0, c0) in inputs:
                                    direct.setdefault((r0, c0), set()).add(fkey)
                                    singles.add((r0, c0))
                            else:
                                for rc in inputs:
                                    if r0 <= rc[0] <= r1 and c0 <= rc[1] <= c1:
                                        direct.setdefault(rc, set()).add(fkey)
                        for k in g.cells_in(b, formulas_only=True):
                            rev.setdefault(k, set()).add(fkey)

        found: list[DriverCandidate] = []
        skipped = 0
        for rc, deps in direct.items():
            if rc not in singles and not include_range_members:
                skipped += 1
                continue
            seen: set[Key] = set(deps)
            queue = deque(deps)
            while queue and len(seen) < 100_000:
                for nxt in rev.get(queue.popleft(), ()):
                    if nxt not in seen:
                        seen.add(nxt)
                        queue.append(nxt)
            if len(seen) < min_total_dependents:
                continue
            cell = ws.cell(*rc)
            sample = sorted(deps, key=lambda k: (k[0] != sheet_name, k[0], k[1], k[2]))[:5]
            found.append(DriverCandidate(
                sheet=sheet_name, cell=cell.coordinate, label=_label_for(ws, *rc), value=float(inputs[rc]),
                number_format=cell.number_format or "General",
                direct_dependents=len(deps), total_dependents=len(seen),
                sample_dependents=[
                    (f"{k[0]}!" if k[0] != sheet_name else "") + f"{get_column_letter(k[2])}{k[1]}" for k in sample
                ],
            ))
        found.sort(key=lambda d: (-d.total_dependents, -d.direct_dependents,
                                  coordinate_from_string(d.cell)[1], d.cell))
        notes = []
        if g.unresolved:
            notes.append("Some references could not be resolved (external links, tables or sheet-scoped names); "
                         "fan-out through them is not counted.")
        scan = DriverScan(
            file_name=path.name, sheet=sheet_name, numeric_inputs_scanned=len(inputs),
            candidates=found[:max_candidates], candidate_count=len(found), skipped_range_only=skipped,
            unresolved_refs=sorted(clip(u, 60) for u in g.unresolved)[:10], notes=notes,
        )
        return fit_json(scan, [(scan, "candidates")])
    finally:
        wb.close()


# --------------------------------------------------------------------------- building


def _flex_formula(row: int, flex: float, up: bool) -> str:
    sign = "+" if up else "-"
    return f"=C{row}*(1{sign}{flex:g})"


def _header_offsets(steps: int, step_pct: float) -> list[float]:
    mid = (steps - 1) / 2
    return [round((i - mid) * step_pct, 10) for i in range(steps)]


def build_scenario_model(
    path: str | Path,
    sheet_name: str,
    drivers: Sequence[DriverSpec | dict | str],
    output_cell: str,
    sensitivity_spec: SensitivitySpec | dict | None = None,
    suffix: str = "_scenarios",
    recalc: bool | str = "auto",
) -> ScenarioBuildResult:
    """Add an Assumptions tab with a live scenario switch and rewire the model to it.

    ``drivers`` are cells on ``sheet_name`` holding typed numbers (a coordinate
    string, a dict or a ``DriverSpec``). ``output_cell`` is the formula cell to
    report on ('B20' on ``sheet_name`` or 'Sheet!B20'). The source file is never
    modified; the result is saved via ``safe_save(..., suffix)`` and then checked
    with ``verify_workbook`` and ``audit_workbook``.
    """
    path = Path(path)
    specs = [DriverSpec(cell=d) if isinstance(d, str) else d if isinstance(d, DriverSpec)
             else DriverSpec.model_validate(d) for d in drivers]
    if not 1 <= len(specs) <= MAX_DRIVERS:
        raise ValueError(f"give between 1 and {MAX_DRIVERS} drivers")
    sens = (sensitivity_spec if isinstance(sensitivity_spec, SensitivitySpec) or sensitivity_spec is None
            else SensitivitySpec.model_validate(sensitivity_spec))

    wb = openpyxl.load_workbook(path, data_only=False)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"sheet '{sheet_name}' not found; sheets are {wb.sheetnames}")
    if ASSUMPTIONS in wb.sheetnames:
        raise ValueError(f"the workbook already has an '{ASSUMPTIONS}' sheet; rename it first")
    g = _Graph(wb)
    model = g.sheets[sheet_name]
    notes: list[str] = []

    out_sheet, out_addr = _parse_cell(output_cell, sheet_name)
    if out_sheet not in g.sheets:
        raise ValueError(f"output sheet '{out_sheet}' not found")
    out_key = _key(out_sheet, out_addr)
    if not _formula_text(g.cells.get(out_key)):
        raise ValueError(f"output cell {out_sheet}!{out_addr} must hold a formula")
    out_label = _label_for(g.sheets[out_sheet], out_key[1], out_key[2]) or out_addr

    keys: list[Key] = []
    for spec in specs:
        dsheet, daddr = _parse_cell(spec.cell, sheet_name)
        if dsheet != sheet_name:
            raise ValueError(f"driver {spec.cell} must be on '{sheet_name}'")
        k = _key(sheet_name, daddr)
        if k in keys:
            raise ValueError(f"driver {daddr} is listed twice")
        value = g.cells.get(k)
        if not _is_number(value):
            kind = "a formula" if _formula_text(value) else "empty" if value is None else "not a number"
            raise ValueError(f"driver {daddr} must hold a typed number; it is {kind}")
        keys.append(k)
    targets = frozenset(keys)
    if not g.depends(out_key, targets):
        raise ValueError(f"output {out_sheet}!{out_addr} does not depend on any of the drivers")
    for k in keys:
        if not g.depends(out_key, frozenset([k])):
            notes.append(f"Driver {get_column_letter(k[2])}{k[1]} does not feed the output; "
                         "switching scenarios will not move it through that driver.")

    sens_keys: tuple[Key, Key] | None = None
    if sens is not None:
        rs, ra = _parse_cell(sens.row_driver, sheet_name)
        cs, ca = _parse_cell(sens.col_driver, sheet_name)
        rk, ck = _key(rs, ra), _key(cs, ca)
        for k, name in ((rk, sens.row_driver), (ck, sens.col_driver)):
            if k not in keys:
                raise ValueError(f"sensitivity driver {name} must also be one of the drivers")
            if not g.depends(out_key, frozenset([k])):
                raise ValueError(f"sensitivity driver {name} does not feed the output, so the grid would be flat")
        if rk == ck:
            raise ValueError("row_driver and col_driver must be different cells")
        sens_keys = (rk, ck)

    # ---- Assumptions tab
    ws = wb.create_sheet(ASSUMPTIONS)
    ws["A1"] = "Scenario Assumptions"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = "Active scenario"
    ws["A2"].font = Font(bold=True)
    ws["B2"] = SCENARIOS[0]
    ws["B2"].font = Font(bold=True, color="FF0000FF")
    ws["B2"].fill = INPUT_FILL
    ws["B2"].border = BOX
    ws["C2"] = "Pick Base, Upside or Downside in B2"
    ws["C2"].font = Font(italic=True, color="FF7F7F7F")
    dv = DataValidation(
        type="list", formula1='"' + ",".join(SCENARIOS) + '"', allow_blank=False,
        showErrorMessage=True, errorTitle="Scenario", error="Pick Base, Upside or Downside.",
        showInputMessage=True, promptTitle="Scenario", prompt="Pick the active scenario.",
    )
    dv.add("B2")
    ws.add_data_validation(dv)
    for col, head in zip("ABCDEF", ("Driver", "Source cell", *SCENARIOS, "Active")):
        ws[f"{col}4"] = head
        style_header(ws[f"{col}4"])

    rows: list[ScenarioDriverRow] = []
    for i, (spec, k) in enumerate(zip(specs, keys)):
        r = FIRST_DRIVER_ROW + i
        src = model.cell(k[1], k[2])
        fmt = src.number_format or "General"
        base = float(spec.base) if spec.base is not None else float(src.value)
        label = spec.label or _label_for(model, k[1], k[2]) or src.coordinate
        up_live, down_live = spec.upside is None, spec.downside is None
        flex = spec.flex_pct
        up_val = spec.upside if not up_live else base * (1 + flex if spec.higher_is_better else 1 - flex)
        down_val = spec.downside if not down_live else base * (1 - flex if spec.higher_is_better else 1 + flex)
        ws[f"A{r}"] = label
        ws[f"B{r}"] = f"{sheet_name}!{src.coordinate}"
        ws[f"C{r}"] = base
        ws[f"D{r}"] = _flex_formula(r, flex, spec.higher_is_better) if up_live else spec.upside
        ws[f"E{r}"] = _flex_formula(r, flex, not spec.higher_is_better) if down_live else spec.downside
        ws[f"F{r}"] = f"=INDEX($C{r}:$E{r},MATCH($B$2,$C$4:$E$4,0))"
        for col in "CDEF":
            ws[f"{col}{r}"].number_format = fmt
            ws[f"{col}{r}"].border = BOX
        for col, live in (("C", False), ("D", up_live), ("E", down_live)):
            if not live:
                ws[f"{col}{r}"].font = INPUT_FONT
        ws[f"F{r}"].font = Font(bold=True)
        if base == 0 and (up_live or down_live):
            notes.append(f"{label} has a Base of 0, so its percentage Upside and Downside are also 0.")
        src.value = f"={ASSUMPTIONS}!$F${r}"  # rewire the model to the Active column
        rows.append(ScenarioDriverRow(
            label=clip(label, 40), source_cell=f"{sheet_name}!{src.coordinate}", assumptions_row=r,
            base=round(base, 10), upside=round(float(up_val), 10), downside=round(float(down_val), 10), upside_live=up_live, downside_live=down_live,
        ))

    # ---- live output row: Base / Upside / Downside / Active
    r_out = FIRST_DRIVER_ROW + len(keys) + 1
    out_fmt = g.sheets[out_sheet].cell(out_key[1], out_key[2]).number_format or "General"
    out_ref = g.abs_ref(out_key)
    ws[f"A{r_out}"] = f"Output: {out_label}"
    ws[f"A{r_out}"].font = Font(bold=True)
    ws[f"B{r_out}"] = f"{out_sheet}!{out_addr}"
    scenario_outputs = None
    try:
        for col in SCENARIO_COLS:
            subs = {k: f"${col}${FIRST_DRIVER_ROW + i}" for i, k in enumerate(keys)}
            ws[f"{col}{r_out}"] = "=" + g.inline(out_key, subs)
        ws[f"F{r_out}"] = f"=INDEX($C{r_out}:$E{r_out},MATCH($B$2,$C$4:$E$4,0))"
        ws[f"G{r_out}"] = f"={out_ref}"
        ws[f"H{r_out}"] = f"=G{r_out}-F{r_out}"
        ws["G4"], ws["H4"] = "Model output", "Check (0 = tied)"
        style_header(ws["G4"])
        style_header(ws["H4"])
        scenario_outputs = f"{ASSUMPTIONS}!C{r_out}:F{r_out}"
        for col in "CDEFGH":
            ws[f"{col}{r_out}"].number_format = out_fmt
            ws[f"{col}{r_out}"].border = BOX
            ws[f"{col}{r_out}"].font = Font(bold=True)
    except UnsupportedFormula as exc:
        if sens_keys is not None:
            wb.close()
            raise
        for col in SCENARIO_COLS:
            ws[f"{col}{r_out}"] = None
        ws[f"F{r_out}"] = f"={out_ref}"
        ws[f"F{r_out}"].number_format = out_fmt
        notes.append(f"Per-scenario output columns skipped: {exc}. The Active output is linked live.")

    # ---- 2-way sensitivity grid
    sens_info = None
    if sens is not None and sens_keys is not None:
        rk, ck = sens_keys
        r_row = FIRST_DRIVER_ROW + keys.index(rk)
        c_row = FIRST_DRIVER_ROW + keys.index(ck)
        rlabel, clabel = rows[keys.index(rk)].label, rows[keys.index(ck)].label
        top = r_out + 3
        h = top + 1  # header row
        ws[f"A{top}"] = f"Sensitivity: {out_label}"
        ws[f"A{top}"].font = Font(bold=True, size=12)
        ws[f"A{h}"] = f"{rlabel} (down) by {clabel} (across)"
        ws[f"A{h}"].font = Font(italic=True)
        ws[f"B{h}"] = f"=$F${r_out}"
        ws[f"B{h}"].number_format = out_fmt
        ws[f"B{h}"].font = Font(bold=True)
        r_fmt = ws[f"C{r_row}"].number_format
        c_fmt = ws[f"C{c_row}"].number_format
        live_rows = sens.row_values is None
        live_cols = sens.col_values is None
        row_vals: list[Any] = (
            [f"=$F${r_row}*(1{o:+g})" for o in _header_offsets(sens.steps, sens.step_pct)]
            if live_rows else list(sens.row_values)
        )
        col_vals: list[Any] = (
            [f"=$F${c_row}*(1{o:+g})" for o in _header_offsets(sens.steps, sens.step_pct)]
            if live_cols else list(sens.col_values)
        )
        first_col = 3
        last_col = first_col + len(col_vals) - 1
        for j, v in enumerate(col_vals):
            cell = ws.cell(h, first_col + j, v)
            style_header(cell)
            cell.number_format = c_fmt
        for i, v in enumerate(row_vals):
            cell = ws.cell(h + 1 + i, 2, v)
            style_header(cell)
            cell.number_format = r_fmt
        # The other drivers stay as model references, which read the Active column.
        template = g.inline(out_key, {rk: "\x00R\x00", ck: "\x00C\x00"})
        for i in range(len(row_vals)):
            r = h + 1 + i
            for j in range(len(col_vals)):
                col = get_column_letter(first_col + j)
                cell = ws[f"{col}{r}"]
                cell.value = "=" + template.replace("\x00R\x00", f"$B{r}").replace("\x00C\x00", f"{col}${h}")
                cell.number_format = out_fmt
                cell.border = BOX
        if live_rows and live_cols and len(row_vals) % 2 and len(col_vals) % 2:
            mid = ws.cell(h + 1 + len(row_vals) // 2, first_col + len(col_vals) // 2)
            mid.font = Font(bold=True)
        grid = f"C{h + 1}:{get_column_letter(last_col)}{h + len(row_vals)}"
        lo, hi = (RED, GREEN) if sens.output_higher_is_better else (GREEN, RED)
        ws.conditional_formatting.add(grid, ColorScaleRule(
            start_type="min", start_color=lo, mid_type="percentile", mid_value=50, mid_color=YELLOW,
            end_type="max", end_color=hi))
        sens_info = SensitivityInfo(
            range=f"{ASSUMPTIONS}!{grid}", row_driver=rows[keys.index(rk)].source_cell,
            col_driver=rows[keys.index(ck)].source_cell,
            row_headers=f"{ASSUMPTIONS}!B{h + 1}:B{h + len(row_vals)}",
            col_headers=f"{ASSUMPTIONS}!C{h}:{get_column_letter(last_col)}{h}",
            headers_live=live_rows and live_cols, formula_length=len(template),
        )

    autofit(ws)
    ws.column_dimensions["A"].width = max(ws.column_dimensions["A"].width or 0, 22)
    ws.freeze_panes = "A5"
    out_path = safe_save(wb, path, suffix=suffix)
    wb.close()

    verification, counts, top, passed = run_checks(path, out_path, recalc)
    left = [i.cell for i in top if i.rule_id == "AUD001" and i.sheet == sheet_name
            and _is_number(g.cells.get(_key(sheet_name, i.cell)))]
    if left:
        notes.append(f"{', '.join(left)} still hold typed inputs next to the moved drivers, so the audit flags "
                     "them HIGH. Add them as drivers to clear it.")
    result = ScenarioBuildResult(
        source_file=path.name, output_path=str(out_path), sheet=sheet_name,
        output_cell=f"{out_sheet}!{out_addr}", drivers=rows,
        rewired_cells=[r.source_cell for r in rows], scenario_outputs=scenario_outputs,
        sensitivity=sens_info, verification=verification, audit_counts=counts, audit_top=top,
        passed=passed, notes=notes,
    )
    return fit_json(result, [(verification, "new_issues"), (result, "audit_top"), (result, "drivers"),
                             (result, "rewired_cells"), (result, "notes")])
