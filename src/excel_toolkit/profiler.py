"""Workbook profiler: a compact, token-budgeted WorkbookManifest for an .xlsx file.

The workbook is opened twice, read-only in effect (nothing is ever saved):
- data_only=False to see formula text,
- data_only=True to see the cached results Excel (or LibreOffice) last stored.
"""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet

from ._util import (
    MAX_JSON_BYTES,
    approx_tokens,
    clip,
    col_letter,
    error_token,
    formula_to_r1c1,
    is_formula,
    json_size,
)
from .models import ColumnProfile, InferredType, SheetProfile, WorkbookManifest

MAX_SCAN_ROWS = 5000
MAX_SCAN_COLS = 200
MAX_SAMPLE_ROWS = 5
MAX_PATTERNS = 5
MAX_COLUMNS = 40
MAX_DEFINED_NAMES = 20
HEADER_SEARCH_ROWS = 10


@dataclass(frozen=True)
class _Level:
    name: str
    columns: int
    samples: int
    patterns: int
    clip: int


# Each step is tried in order until the manifest fits the byte budget.
_LEVELS: tuple[_Level, ...] = (
    _Level("full", MAX_COLUMNS, MAX_SAMPLE_ROWS, MAX_PATTERNS, 40),
    _Level("samples<=3,clip=24", MAX_COLUMNS, 3, MAX_PATTERNS, 24),
    _Level("columns<=20,patterns<=3", 20, 3, 3, 24),
    _Level("samples<=1,clip=16", 20, 1, 3, 16),
    _Level("columns<=10", 10, 1, 2, 16),
    _Level("no samples,patterns<=1", 10, 0, 1, 16),
    _Level("columns<=5", 5, 0, 1, 12),
)


def _infer_type(counts: Counter[str], total: int) -> InferredType:
    non_null = total - counts.get("empty", 0)
    if non_null <= 0:
        return "empty"
    typed = {k: v for k, v in counts.items() if k != "empty"}
    top, top_n = max(typed.items(), key=lambda kv: kv[1])
    if top_n / non_null >= 0.8:
        return top  # type: ignore[return-value]
    numeric = typed.get("int", 0) + typed.get("float", 0)
    if numeric / non_null >= 0.8:
        return "float"
    return "mixed"


def _value_kind(value: Any) -> str:
    if value is None or (isinstance(value, str) and not value.strip()):
        return "empty"
    if error_token(value):
        return "error"
    if isinstance(value, bool):
        return "bool"
    if isinstance(value, int):
        return "int"
    if isinstance(value, float):
        return "float"
    if hasattr(value, "isoformat"):
        return "datetime"
    return "str"


def _cell_kind(formula_value: Any, cached_value: Any) -> str:
    if is_formula(formula_value):
        return "formula" if cached_value is None else _value_kind(cached_value)
    return _value_kind(formula_value)


def _detect_header(grid: list[list[Any]], first_row: int) -> int | None:
    """Return the 1-based row of the first mostly-text row near the top, if any."""
    for offset, row in enumerate(grid[:HEADER_SEARCH_ROWS]):
        filled = [v for v in row if v is not None and str(v).strip()]
        if not filled:
            continue
        texts = [v for v in filled if isinstance(v, str) and not is_formula(v) and not error_token(v)]
        if len(texts) / len(filled) >= 0.5:
            return first_row + offset
        return None  # first non-empty row is data, not a header
    return None


@dataclass
class _RawSheet:
    profile: SheetProfile  # built with the most generous limits
    all_columns: list[ColumnProfile]
    all_patterns: list[tuple[str, int]]
    samples_raw: list[list[Any]]


def _profile_sheet(ws_f: Worksheet, ws_v: Worksheet | None) -> tuple[_RawSheet, bool, bool]:
    """Profile one sheet. Returns (raw, has_formulas, has_cached_formula_values)."""
    max_row = ws_f.max_row or 0
    max_col = min(ws_f.max_column or 0, MAX_SCAN_COLS)
    scan_rows = min(max_row, MAX_SCAN_ROWS)

    f_grid: list[list[Any]] = []
    v_grid: list[list[Any]] = []
    if scan_rows and max_col:
        f_grid = [list(r) for r in ws_f.iter_rows(1, scan_rows, 1, max_col, values_only=True)]
        if ws_v is not None:
            v_grid = [list(r) for r in ws_v.iter_rows(1, scan_rows, 1, max_col, values_only=True)]
    if not v_grid:
        v_grid = [[None] * max_col for _ in range(scan_rows)]

    # Bounding box of non-empty cells in the scanned region.
    rows_hit = [i for i, row in enumerate(f_grid) if any(v is not None for v in row)]
    cols_hit = [j for j in range(max_col) if any(row[j] is not None for row in f_grid)]
    if not rows_hit:
        empty = SheetProfile(name=ws_f.title, bounding_box=None, n_rows=0, n_cols=0, rows_scanned=scan_rows)
        return _RawSheet(empty, [], [], []), False, False

    r0, r1 = rows_hit[0], rows_hit[-1]
    c0, c1 = cols_hit[0], cols_hit[-1]
    last_row = max_row if max_row > scan_rows else r1 + 1  # declared extent beyond the scan
    bbox = f"{col_letter(c0 + 1)}{r0 + 1}:{col_letter(c1 + 1)}{last_row}"

    sub_f = [row[c0 : c1 + 1] for row in f_grid[r0 : r1 + 1]]
    sub_v = [row[c0 : c1 + 1] for row in v_grid[r0 : r1 + 1]]
    header_row = _detect_header(sub_f, r0 + 1)
    data_start = (header_row - (r0 + 1) + 1) if header_row else 0
    data_f, data_v = sub_f[data_start:], sub_v[data_start:]

    formula_count = non_empty = 0
    any_cached = False
    patterns: Counter[str] = Counter()
    errors: Counter[str] = Counter()
    for i, row in enumerate(sub_f):
        for j, fv in enumerate(row):
            if fv is None:
                continue
            non_empty += 1
            cv = sub_v[i][j]
            if is_formula(fv):
                formula_count += 1
                any_cached = any_cached or cv is not None
                patterns[formula_to_r1c1(fv, r0 + 1 + i, c0 + 1 + j)] += 1
                tok = error_token(cv)
            else:
                tok = error_token(fv)
            if tok:
                errors[tok] += 1

    columns: list[ColumnProfile] = []
    n_data = len(data_f)
    for j in range(c1 - c0 + 1):
        kinds: Counter[str] = Counter(_cell_kind(data_f[i][j], data_v[i][j]) for i in range(n_data))
        n_formula = sum(1 for i in range(n_data) if is_formula(data_f[i][j]))
        header_val = sub_f[header_row - (r0 + 1)][j] if header_row else None
        columns.append(
            ColumnProfile(
                letter=col_letter(c0 + 1 + j),
                header=None if header_val is None else str(clip(header_val, 40)),
                inferred_type=_infer_type(kinds, n_data),
                null_pct=round(100 * kinds.get("empty", 0) / n_data, 1) if n_data else 100.0,
                formula_ratio=round(n_formula / n_data, 3) if n_data else 0.0,
            )
        )

    samples_raw: list[list[Any]] = []
    for i in range(min(MAX_SAMPLE_ROWS, n_data)):
        samples_raw.append(
            [data_v[i][j] if (is_formula(data_f[i][j]) and data_v[i][j] is not None) else data_f[i][j]
             for j in range(c1 - c0 + 1)]
        )

    profile = SheetProfile(
        name=ws_f.title,
        bounding_box=bbox,
        n_rows=last_row - r0,
        n_cols=c1 - c0 + 1,
        header_row=header_row,
        formula_count=formula_count,
        formula_ratio=round(formula_count / non_empty, 3) if non_empty else 0.0,
        error_counts=dict(sorted(errors.items())),
        rows_scanned=scan_rows,
    )
    return _RawSheet(profile, columns, patterns.most_common(), samples_raw), formula_count > 0, any_cached


def _render_sheet(raw: _RawSheet, level: _Level) -> SheetProfile:
    cols = raw.all_columns[: level.columns]
    width = len(cols)
    clipped_cols = [
        c if c.header is None else c.model_copy(update={"header": str(clip(c.header, level.clip))})
        for c in cols
    ]
    return raw.profile.model_copy(
        update={
            "columns": clipped_cols,
            "columns_truncated": len(raw.all_columns) - width,
            "formula_patterns": {clip(p, max(level.clip, 32) + 28): n for p, n in raw.all_patterns[: level.patterns]},
            "sample_rows": [[clip(v, level.clip) for v in row[:width]] for row in raw.samples_raw[: level.samples]],
        }
    )


def profile_workbook(path: str | Path, max_json_bytes: int = MAX_JSON_BYTES) -> WorkbookManifest:
    """Profile an .xlsx file into a WorkbookManifest whose JSON fits ``max_json_bytes``.

    The source file is only read, never written.
    """
    path = Path(path)
    wb_f = openpyxl.load_workbook(path, data_only=False)
    wb_v = openpyxl.load_workbook(path, data_only=True)
    try:
        raws: list[_RawSheet] = []
        any_formulas = any_cached = False
        for name in wb_f.sheetnames:
            ws_f = wb_f[name]
            if not isinstance(ws_f, Worksheet):  # chartsheet
                raws.append(_RawSheet(SheetProfile(name=name, bounding_box=None, n_rows=0, n_cols=0), [], [], []))
                continue
            ws_v = wb_v[name] if name in wb_v.sheetnames else None
            raw, has_f, has_c = _profile_sheet(ws_f, ws_v)
            raws.append(raw)
            any_formulas |= has_f
            any_cached |= has_c
        defined = sorted(wb_f.defined_names.keys())[:MAX_DEFINED_NAMES]
    finally:
        wb_f.close()
        wb_v.close()

    base = dict(
        file_name=path.name,
        file_size_bytes=path.stat().st_size,
        sheet_count=len(raws),
        defined_names=defined,
        has_cached_values=(not any_formulas) or any_cached,
    )

    def build(level: _Level, n_sheets: int, actions: list[str]) -> WorkbookManifest:
        m = WorkbookManifest(
            **base,
            sheets=[_render_sheet(r, level) for r in raws[:n_sheets]],
            sheets_truncated=len(raws) - n_sheets,
            budget_actions=actions,
        )
        m.approx_tokens = approx_tokens(json_size(m) + 8)
        return m

    actions: list[str] = []
    manifest = build(_LEVELS[0], len(raws), actions)
    for level in _LEVELS[1:]:
        if json_size(manifest) <= max_json_bytes:
            return manifest
        actions = actions + [level.name]
        manifest = build(level, len(raws), actions)

    n = len(raws)
    while json_size(manifest) > max_json_bytes and n > 1:
        n -= 1
        manifest = build(_LEVELS[-1], n, actions + [f"sheets<={n}"])
    if json_size(manifest) > max_json_bytes:
        raise ValueError(f"Manifest for {path.name} cannot fit {max_json_bytes} bytes")
    return manifest
