"""Copy-on-write saving and post-edit verification.

CLAUDE.md rule 1: source workbooks are never mutated. Every write goes through
``safe_save()``, which refuses to touch the source path and checks the source
bytes are unchanged after writing the copy.
"""

from __future__ import annotations

import hashlib
import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any, Literal

import openpyxl
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from ._util import clip, error_token, is_formula
from .models import CellChange, CellIssue, DiffLog, VerificationResult

MAX_ISSUES = 50
MAX_CHANGES = 100
SOFFICE_TIMEOUT_S = 120

_RECALC_XCU = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
"""

_SHEET_REF_RE = re.compile(r"(?:'((?:[^']|'')+)'|(?<![\]\w.])([A-Za-z_][\w.]*))!")
_STRING_LIT_RE = re.compile(r'"(?:[^"]|"")*"')
_DIV_ZERO_RE = re.compile(r"/\s*0+(?:\.0*)?(?![\d.\w])")


class SourceMutationError(RuntimeError):
    """Raised when a save would overwrite, or has altered, the source workbook."""


# --------------------------------------------------------------------------- saving


def _sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _next_free(path: Path) -> Path:
    if not path.exists():
        return path
    n = 2
    while True:
        candidate = path.with_name(f"{path.stem}_{n}{path.suffix}")
        if not candidate.exists():
            return candidate
        n += 1


def safe_save(
    workbook: Workbook,
    source_path: str | Path,
    suffix: str = "_v2",
    output_dir: str | Path | None = None,
) -> Path:
    """Save ``workbook`` as a new file next to (or beside) ``source_path``; never over it.

    The output is ``<stem><suffix>.xlsx`` (or ``<stem><suffix>_2.xlsx`` and so on if
    that name is taken). The write is atomic (temp file + rename), and the source
    file's hash is checked before and after. Returns the path written.
    """
    if not suffix or not suffix.strip():
        raise ValueError("suffix must be non-empty so the output differs from the source")
    source = Path(source_path).resolve()
    src_hash = _sha256(source) if source.exists() else None

    out_dir = Path(output_dir).resolve() if output_dir else source.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    ext = source.suffix if source.suffix.lower() in {".xlsx", ".xlsm"} else ".xlsx"
    target = _next_free(out_dir / f"{source.stem}{suffix}{ext}")

    if target.resolve() == source:
        raise SourceMutationError(f"Refusing to overwrite source workbook {source}")

    fd, tmp_name = tempfile.mkstemp(prefix=".safe_save_", suffix=ext, dir=out_dir)
    os.close(fd)
    tmp = Path(tmp_name)
    try:
        workbook.save(tmp)
        os.replace(tmp, target)
    finally:
        tmp.unlink(missing_ok=True)

    if src_hash is not None and _sha256(source) != src_hash:
        raise SourceMutationError(f"Source workbook {source} changed during save")
    return target


# --------------------------------------------------------------------------- recalculation


def soffice_path() -> str | None:
    """Path of the LibreOffice binary, or None if it is not installed."""
    return shutil.which("soffice") or shutil.which("libreoffice")


def recalculate(path: str | Path, out_dir: str | Path, timeout: int = SOFFICE_TIMEOUT_S) -> Path:
    """Recalculate a workbook with headless LibreOffice and write the result into ``out_dir``.

    Uses a throwaway LibreOffice profile set to always recalculate on load, so the
    user's own LibreOffice settings are untouched. The input file is only read.
    """
    binary = soffice_path()
    if binary is None:
        raise FileNotFoundError("soffice not found")
    src = Path(path).resolve()
    out = Path(out_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="xltk_lo_") as profile:
        user_dir = Path(profile) / "user"
        user_dir.mkdir(parents=True)
        (user_dir / "registrymodifications.xcu").write_text(_RECALC_XCU, encoding="utf-8")
        # Copy first so LibreOffice never opens (or locks) the caller's file.
        staged_dir = Path(profile) / "in"
        staged_dir.mkdir()
        staged = staged_dir / src.name
        shutil.copy2(src, staged)
        proc = subprocess.run(
            [
                binary, "--headless", "--norestore", "--nolockcheck",
                f"-env:UserInstallation={Path(profile).as_uri()}",
                "--convert-to", "xlsx", "--outdir", str(out), str(staged),
            ],
            capture_output=True, text=True, timeout=timeout, check=False,
        )
    result = out / (src.stem + ".xlsx")
    if proc.returncode != 0 or not result.exists():
        raise RuntimeError(f"LibreOffice recalculation failed: {proc.stderr.strip()[:300]}")
    return result


# --------------------------------------------------------------------------- error scanning

IssueKey = tuple[str, str]  # (sheet, cell)


def _static_formula_issue(formula: str, sheetnames: set[str]) -> tuple[str, str] | None:
    """Cheap text checks for errors a recalculation would surface."""
    formula = _STRING_LIT_RE.sub('""', formula)  # ignore text inside string literals
    if "#REF!" in formula.upper():
        return "#REF!", "formula contains a #REF! reference"
    for quoted, bare in _SHEET_REF_RE.findall(formula):
        name = quoted.replace("''", "'") if quoted else bare
        if name and name not in sheetnames and not name.startswith("["):
            return "#REF!", f"references missing sheet '{name}'"
    if _DIV_ZERO_RE.search(formula.replace(" ", "")):
        return "#DIV/0!", "divides by a literal zero"
    return None


def _scan_errors(
    formula_path: Path, values_path: Path, detected_by: Literal["recalc", "cached"], static: bool
) -> dict[IssueKey, CellIssue]:
    """Map (sheet, cell) -> CellIssue for every error cell in the workbook."""
    wb_f = openpyxl.load_workbook(formula_path, data_only=False)
    wb_v = openpyxl.load_workbook(values_path, data_only=True)
    found: dict[IssueKey, CellIssue] = {}
    try:
        names = set(wb_f.sheetnames)
        for ws_f in wb_f.worksheets:
            if not isinstance(ws_f, Worksheet):
                continue
            ws_v = wb_v[ws_f.title] if ws_f.title in wb_v.sheetnames else None
            for row in ws_f.iter_rows():
                for cell in row:
                    value = cell.value
                    if value is None:
                        continue
                    key = (ws_f.title, cell.coordinate)
                    if is_formula(value):
                        cached = ws_v[cell.coordinate].value if ws_v is not None else None
                        tok = error_token(cached)
                        if tok:
                            found[key] = CellIssue(
                                sheet=key[0], cell=key[1], error=tok, formula=clip(value, 80),
                                detected_by=detected_by,
                            )
                        elif static and cached is None:
                            hit = _static_formula_issue(value, names)
                            if hit:
                                found[key] = CellIssue(
                                    sheet=key[0], cell=key[1], error=hit[0], formula=clip(value, 80),
                                    detected_by="static", message=hit[1],
                                )
                    else:
                        tok = error_token(value)
                        if tok:
                            found[key] = CellIssue(sheet=key[0], cell=key[1], error=tok, detected_by="literal")
    finally:
        wb_f.close()
        wb_v.close()
    return found


def verify_workbook(
    original_path: str | Path,
    modified_path: str | Path,
    recalc: bool | Literal["auto"] = "auto",
) -> VerificationResult:
    """Check that ``modified_path`` introduces no Excel errors absent from ``original_path``.

    With ``recalc="auto"`` (default) both files are recalculated in headless
    LibreOffice when ``soffice`` is installed; otherwise, or if recalculation
    fails, cached values plus static formula-text checks are used. Neither input
    file is modified.
    """
    original, modified = Path(original_path), Path(modified_path)
    available = soffice_path() is not None
    use_lo = available if recalc == "auto" else bool(recalc)
    notes: list[str] = []
    mode: Literal["libreoffice", "static"] = "static"
    orig_errs = mod_errs = None

    if use_lo:
        if not available:
            notes.append("soffice requested but not installed; used static checks")
        else:
            try:
                with tempfile.TemporaryDirectory(prefix="xltk_verify_") as tmp:
                    o_calc = recalculate(original, Path(tmp) / "orig")
                    m_calc = recalculate(modified, Path(tmp) / "mod")
                    orig_errs = _scan_errors(original, o_calc, "recalc", static=False)
                    mod_errs = _scan_errors(modified, m_calc, "recalc", static=False)
                mode = "libreoffice"
            except (RuntimeError, OSError, subprocess.SubprocessError) as exc:
                notes.append(f"LibreOffice recalculation failed, used static checks: {clip(str(exc), 120)}")

    if orig_errs is None or mod_errs is None:
        orig_errs = _scan_errors(original, original, "cached", static=True)
        mod_errs = _scan_errors(modified, modified, "cached", static=True)
        notes.append("static mode: formulas without cached values were checked by text only")

    new = [issue for key, issue in mod_errs.items() if key not in orig_errs or orig_errs[key].error != issue.error]
    resolved = sum(1 for key in orig_errs if key not in mod_errs)
    new.sort(key=lambda i: (i.sheet, i.cell))
    if len(new) > MAX_ISSUES:
        notes.append(f"showing first {MAX_ISSUES} of {len(new)} new issues")

    return VerificationResult(
        original_file=original.name,
        modified_file=modified.name,
        passed=not new,
        mode=mode,
        soffice_available=available,
        original_error_count=len(orig_errs),
        modified_error_count=len(mod_errs),
        resolved_error_count=resolved,
        new_issue_count=len(new),
        new_issues=new[:MAX_ISSUES],
        notes=notes,
    )


# --------------------------------------------------------------------------- diffing


def _cells(path: Path) -> tuple[list[str], dict[IssueKey, Any]]:
    wb = openpyxl.load_workbook(path, data_only=False)
    try:
        cells = {
            (ws.title, c.coordinate): c.value
            for ws in wb.worksheets
            if isinstance(ws, Worksheet)
            for row in ws.iter_rows()
            for c in row
            if c.value is not None
        }
        return list(wb.sheetnames), cells
    finally:
        wb.close()


def diff_workbooks(source_path: str | Path, output_path: str | Path, max_changes: int = MAX_CHANGES) -> DiffLog:
    """Cell-level diff (formula text, not results) between a source and its copy."""
    src, out = Path(source_path), Path(output_path)
    s_sheets, s_cells = _cells(src)
    o_sheets, o_cells = _cells(out)
    changes: list[CellChange] = []
    for key in sorted(set(s_cells) | set(o_cells)):
        before, after = s_cells.get(key), o_cells.get(key)
        if before == after:
            continue
        if before is None:
            kind = "added"
        elif after is None:
            kind = "removed"
        elif is_formula(before) or is_formula(after):
            kind = "formula"
        else:
            kind = "value"
        changes.append(CellChange(sheet=key[0], cell=key[1], kind=kind, before=clip(before, 60), after=clip(after, 60)))
    return DiffLog(
        source_file=src.name,
        output_file=out.name,
        sheets_added=[s for s in o_sheets if s not in s_sheets],
        sheets_removed=[s for s in s_sheets if s not in o_sheets],
        change_count=len(changes),
        changes=changes[:max_changes],
    )
