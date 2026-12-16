"""Shared Pydantic v2 schemas for excel-toolkit.

FROZEN after Wave 1 (see CLAUDE.md rule 2): later waves may add subclasses or
new models, but must never rename, remove or retype an existing field.
"""

from __future__ import annotations

from datetime import datetime, timezone
from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field

SCHEMA_VERSION = "1.0"

ExcelError = Literal["#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"]
EXCEL_ERRORS: tuple[str, ...] = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")

InferredType = Literal[
    "empty", "int", "float", "bool", "datetime", "str", "formula", "error", "mixed"
]


class _Base(BaseModel):
    model_config = ConfigDict(extra="forbid", populate_by_name=True)


class ColumnProfile(_Base):
    """One column of a sheet's used range, as seen below the header row."""

    letter: str = Field(description="Column letter, e.g. 'C'.")
    header: str | None = Field(default=None, description="Header text, truncated.")
    inferred_type: InferredType = "empty"
    null_pct: float = Field(ge=0, le=100, description="Percent of empty data cells.")
    formula_ratio: float = Field(ge=0, le=1, description="Share of data cells holding a formula.")


class SheetProfile(_Base):
    """Compact profile of one worksheet."""

    name: str
    bounding_box: str | None = Field(description="Used range in A1 notation, e.g. 'A1:F120'; None if empty.")
    n_rows: int = Field(ge=0)
    n_cols: int = Field(ge=0)
    header_row: int | None = Field(default=None, description="1-based row index of the detected header row.")
    columns: list[ColumnProfile] = Field(default_factory=list)
    columns_truncated: int = Field(default=0, ge=0, description="Columns omitted to fit the token budget.")
    formula_count: int = Field(default=0, ge=0)
    formula_ratio: float = Field(default=0.0, ge=0, le=1, description="Formula cells / non-empty cells.")
    formula_patterns: dict[str, int] = Field(
        default_factory=dict, description="Top R1C1-normalised formula patterns -> occurrence count."
    )
    error_counts: dict[str, int] = Field(default_factory=dict, description="Excel error token -> count.")
    sample_rows: list[list[Any]] = Field(default_factory=list, max_length=5)
    rows_scanned: int = Field(default=0, ge=0, description="Rows actually read; < n_rows means sampled.")


class WorkbookManifest(_Base):
    """Token-budgeted overview of a workbook (target: JSON < 8 KB)."""

    schema_version: str = SCHEMA_VERSION
    file_name: str
    file_size_bytes: int = Field(ge=0)
    sheet_count: int = Field(ge=0)
    sheets: list[SheetProfile] = Field(default_factory=list)
    sheets_truncated: int = Field(default=0, ge=0, description="Sheets omitted to fit the token budget.")
    defined_names: list[str] = Field(default_factory=list)
    has_cached_values: bool = Field(
        description="False when formula cells carry no cached results (e.g. last saved by openpyxl)."
    )
    approx_tokens: int = Field(default=0, ge=0, description="len(JSON) / 4, rounded up.")
    budget_actions: list[str] = Field(default_factory=list, description="Reductions applied to fit the budget.")


class CellIssue(_Base):
    """One Excel error found in a cell."""

    sheet: str
    cell: str = Field(description="A1 coordinate.")
    error: ExcelError
    formula: str | None = Field(default=None, description="Formula text, truncated.")
    detected_by: Literal["recalc", "cached", "literal", "static"] = Field(
        description="recalc=LibreOffice result, cached=stored value, literal=error typed into cell, static=formula text check."
    )
    message: str | None = None


class VerificationResult(_Base):
    """Outcome of comparing a modified workbook against its source."""

    schema_version: str = SCHEMA_VERSION
    original_file: str
    modified_file: str
    passed: bool = Field(description="True when no new Excel errors were introduced.")
    mode: Literal["libreoffice", "static"]
    soffice_available: bool
    original_error_count: int = Field(ge=0)
    modified_error_count: int = Field(ge=0)
    resolved_error_count: int = Field(default=0, ge=0)
    new_issue_count: int = Field(ge=0)
    new_issues: list[CellIssue] = Field(default_factory=list, description="Capped list; see new_issue_count.")
    notes: list[str] = Field(default_factory=list)


class CellChange(_Base):
    """One cell that differs between two workbooks."""

    sheet: str
    cell: str
    kind: Literal["added", "removed", "value", "formula"]
    before: Any = None
    after: Any = None


class DiffLog(_Base):
    """Cell-level change log between a source workbook and its safe-saved copy."""

    schema_version: str = SCHEMA_VERSION
    source_file: str
    output_file: str
    created_at: datetime = Field(default_factory=lambda: datetime.now(timezone.utc))
    sheets_added: list[str] = Field(default_factory=list)
    sheets_removed: list[str] = Field(default_factory=list)
    change_count: int = Field(default=0, ge=0)
    changes: list[CellChange] = Field(default_factory=list, description="Capped list; see change_count.")
