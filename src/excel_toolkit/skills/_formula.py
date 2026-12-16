"""Formula parsing helpers shared by the Wave 2 skills."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Union

from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.utils.cell import range_boundaries

VOLATILE_FUNCTIONS = ("OFFSET", "INDIRECT", "NOW", "TODAY", "RAND", "RANDBETWEEN", "RANDARRAY")
LOOKUP_FUNCTIONS = ("VLOOKUP", "HLOOKUP", "XLOOKUP", "MATCH", "XMATCH", "LOOKUP")
AGGREGATES = ("SUM", "SUBTOTAL", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA", "PRODUCT", "AGGREGATE")
# Functions whose range arguments are tables/criteria that usually must stay fixed when filled.
RANGE_SENSITIVE = {
    "VLOOKUP": (1,), "HLOOKUP": (1,), "XLOOKUP": (1, 2), "MATCH": (1,), "XMATCH": (1,),
    "LOOKUP": (1, 2), "INDEX": (0,), "SUMIF": (0, 2), "SUMIFS": None, "COUNTIF": (0,),
    "COUNTIFS": None, "AVERAGEIF": (0, 2), "AVERAGEIFS": None,
}

_EXTERNAL_RE = re.compile(r"\[[^\]]+\]")
_PREFIX_RE = re.compile(r"^(?:_xlfn\.|_xlws\.|_xludf\.)+", re.IGNORECASE)


@dataclass
class Call:
    name: str
    args: list[list["Item"]] = field(default_factory=lambda: [[]])
    depth: int = 0  # number of enclosing calls

    def arg_text(self, i: int) -> str | None:
        return render(self.args[i]) if i < len(self.args) else None


Item = Union[Token, Call]


def normalize_name(raw: str) -> str:
    return _PREFIX_RE.sub("", raw.rstrip("(")).upper()


def tokens(formula: str) -> list[Token]:
    try:
        return [t for t in Tokenizer(formula).items if t.type != Token.WSPACE]
    except Exception:
        return []


def parse(formula: str) -> tuple[list[Item], list[Call]]:
    """Return (top-level items, every call in document order)."""
    root: list[list[Item]] = [[]]
    stack: list[Call] = []
    calls: list[Call] = []
    for tok in tokens(formula):
        if tok.type == Token.FUNC and tok.subtype == Token.OPEN:
            call = Call(normalize_name(tok.value), depth=len(stack))
            calls.append(call)
            stack.append(call)
        elif tok.type == Token.FUNC and tok.subtype == Token.CLOSE and stack:
            call = stack.pop()
            (stack[-1].args[-1] if stack else root[-1]).append(call)
        elif tok.type == Token.SEP and tok.subtype == Token.ARG and stack:
            stack[-1].args.append([])
        else:
            (stack[-1].args[-1] if stack else root[-1]).append(tok)
    while stack:  # unbalanced formula: close what is open
        call = stack.pop()
        (stack[-1].args[-1] if stack else root[-1]).append(call)
    return root[0], calls


def render(items: list[Item]) -> str:
    out: list[str] = []
    for it in items:
        if isinstance(it, Call):
            out.append(f"{it.name}(" + ",".join(render(a) for a in it.args) + ")")
        else:
            out.append(it.value)
    return "".join(out)


def range_operands(items: list[Item]) -> list[str]:
    """Every RANGE operand inside these items, recursively."""
    found: list[str] = []
    for it in items:
        if isinstance(it, Call):
            for arg in it.args:
                found.extend(range_operands(arg))
        elif it.type == Token.OPERAND and it.subtype == Token.RANGE:
            found.append(it.value)
    return found


def all_range_operands(formula: str) -> list[str]:
    return [t.value for t in tokens(formula) if t.type == Token.OPERAND and t.subtype == Token.RANGE]


def function_names(formula: str) -> list[str]:
    return [normalize_name(t.value) for t in tokens(formula) if t.type == Token.FUNC and t.subtype == Token.OPEN]


def if_depth(calls: list[Call]) -> int:
    """Deepest chain of IF calls nested inside one another."""
    best = 0

    def walk(items: list[Item], chain: int) -> None:
        nonlocal best
        for it in items:
            if isinstance(it, Call):
                here = chain + 1 if it.name == "IF" else chain
                best = max(best, here)
                for arg in it.args:
                    walk(arg, here)

    roots = [c for c in calls if c.depth == 0]
    walk(roots, 0)  # type: ignore[arg-type]
    return best


def is_external(ref: str) -> bool:
    return bool(_EXTERNAL_RE.search(ref.split("!")[0])) if "!" in ref else ref.startswith("[")


def strip_string_literals(formula: str) -> str:
    return re.sub(r'"(?:[^"]|"")*"', '""', formula)


def split_ref(ref: str, current_sheet: str) -> tuple[str, str]:
    """('Sheet', 'A1:B2') from "'My Sheet'!A1:B2" or a bare 'A1:B2'."""
    if "!" not in ref:
        return current_sheet, ref
    sheet, _, addr = ref.rpartition("!")
    sheet = _EXTERNAL_RE.sub("", sheet)
    if sheet.startswith("'") and sheet.endswith("'"):
        sheet = sheet[1:-1].replace("''", "'")
    return sheet.strip("'"), addr


def is_cell_address(addr: str) -> bool:
    try:
        range_boundaries(addr.replace("$", ""))
        return True
    except (ValueError, TypeError):
        return False


def anchoring(addr: str) -> str:
    if ":" not in addr and not re.search(r"\d", addr):
        return "n/a"
    parts = addr.split(":")
    flags = []
    for p in parts:
        m = re.match(r"^(\$?)[A-Za-z]{0,3}(\$?)\d*$", p)
        if not m:
            return "n/a"
        has_col = bool(re.search(r"[A-Za-z]", p))
        has_row = bool(re.search(r"\d", p))
        if has_col:
            flags.append(bool(m.group(1)))
        if has_row:
            flags.append(bool(m.group(2)) if has_col else p.startswith("$"))
    if not flags:
        return "n/a"
    if all(flags):
        return "absolute"
    return "relative" if not any(flags) else "mixed"


def rows_unanchored(addr: str) -> bool:
    """True when a multi-cell A1 range has a row part without '$' (shifts on fill-down)."""
    if ":" not in addr:
        return False
    for p in addr.split(":"):
        m = re.match(r"^\$?[A-Za-z]{1,3}(\$?)(\d+)$", p)
        if m and not m.group(1):
            return True
    return False
