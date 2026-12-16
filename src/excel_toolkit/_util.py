"""Internal helpers: JSON budget accounting and formula normalisation."""

from __future__ import annotations

import json
import math
import re
from datetime import date, datetime, time, timedelta
from typing import Any

from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.utils import column_index_from_string, get_column_letter

from .models import EXCEL_ERRORS

MAX_JSON_BYTES = 8000  # CLAUDE.md rule 4: tool responses < 8 KB (~2,000 tokens)

_CELL_RE = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")


def json_size(payload: Any) -> int:
    """Byte length of the compact JSON encoding of a model or plain object."""
    if hasattr(payload, "model_dump_json"):
        return len(payload.model_dump_json().encode("utf-8"))
    return len(json.dumps(payload, default=str, separators=(",", ":")).encode("utf-8"))


def approx_tokens(n_bytes: int) -> int:
    return math.ceil(n_bytes / 4)


def clip(value: Any, limit: int = 40) -> Any:
    """Make a cell value JSON-friendly and short."""
    if value is None or isinstance(value, (bool, int)):
        return value
    if isinstance(value, float):
        return round(value, 6) if math.isfinite(value) else str(value)
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, timedelta):
        return str(value)
    text = str(value)
    return text if len(text) <= limit else text[: limit - 1] + "…"


def is_formula(value: Any) -> bool:
    return isinstance(value, str) and value.startswith("=") and len(value) > 1


def error_token(value: Any) -> str | None:
    """Return the Excel error token if the value is one, else None."""
    if isinstance(value, str):
        stripped = value.strip()
        if stripped in EXCEL_ERRORS:
            return stripped
    return None


def _ref_to_r1c1(ref: str, row: int, col: int) -> str:
    m = _CELL_RE.match(ref)
    if not m:
        return ref
    col_abs, col_letters, row_abs, row_digits = m.groups()
    try:
        c = column_index_from_string(col_letters.upper())
    except ValueError:
        return ref
    if c > 16384:
        return ref
    r = int(row_digits)
    r_part = f"R{r}" if row_abs else ("R" if r == row else f"R[{r - row}]")
    c_part = f"C{c}" if col_abs else ("C" if c == col else f"C[{c - col}]")
    return r_part + c_part


def _range_operand_to_r1c1(value: str, row: int, col: int) -> str:
    prefix, sep, ref = value.rpartition("!")
    if not sep:
        prefix, ref = "", value
    else:
        prefix = prefix + "!"
    parts = [_ref_to_r1c1(p, row, col) for p in ref.split(":")]
    return prefix + ":".join(parts)


def formula_to_r1c1(formula: str, row: int, col: int) -> str:
    """Normalise an A1 formula to relative R1C1 so copied formulas share a pattern.

    =B2*C2 in D2 and =B3*C3 in D3 both become =RC[-2]*RC[-1].
    Falls back to the original text if the formula cannot be tokenised.
    """
    try:
        tok = Tokenizer(formula)
    except Exception:
        return formula
    out = ["="]
    for item in tok.items:
        if item.type == Token.OPERAND and item.subtype == Token.RANGE:
            out.append(_range_operand_to_r1c1(item.value, row, col))
        else:
            out.append(item.value)
    return "".join(out)


def col_letter(idx: int) -> str:
    return get_column_letter(idx)
