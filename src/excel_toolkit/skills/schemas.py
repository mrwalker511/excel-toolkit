"""Wave 2 response schemas.

These live outside ``models.py`` so that Wave 1's frozen schemas stay untouched
(CLAUDE.md rule 2). They reuse Wave 1 models by composition only.
"""

from __future__ import annotations

from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field

from ..models import SCHEMA_VERSION, VerificationResult

Severity = Literal["CRITICAL", "HIGH", "MEDIUM", "LOW"]
SEVERITY_RANK: dict[str, int] = {"CRITICAL": 0, "HIGH": 1, "MEDIUM": 2, "LOW": 3}


class _Base(BaseModel):
    model_config = ConfigDict(extra="forbid", populate_by_name=True)


# --------------------------------------------------------------------------- auditor


class AuditIssue(_Base):
    rule_id: str = Field(description="Stable rule id, e.g. 'AUD001'.")
    rule: str = Field(description="Short rule name, e.g. 'hardcoded_override'.")
    severity: Severity
    sheet: str
    cell: str
    formula: str | None = None
    value: Any = None
    message: str


class AuditReport(_Base):
    schema_version: str = SCHEMA_VERSION
    file_name: str
    issue_count: int = Field(ge=0)
    counts_by_severity: dict[str, int] = Field(default_factory=dict)
    counts_by_rule: dict[str, int] = Field(default_factory=dict)
    issues: list[AuditIssue] = Field(default_factory=list, description="Most severe first; capped.")
    values_source: Literal["cached", "libreoffice", "none"] = Field(
        description="Where error values came from: stored results, a LibreOffice recalc, or none available."
    )
    notes: list[str] = Field(default_factory=list)


# --------------------------------------------------------------------------- formula debugger


class PrecedentRef(_Base):
    ref: str = Field(description="Reference as written in the formula.")
    sheet: str
    address: str = Field(description="Resolved A1 address or range on that sheet.")
    cross_sheet: bool
    external: bool = False
    exists: bool = Field(description="False when the sheet (or name) does not exist.")
    cell_count: int = Field(ge=0)
    anchored: Literal["absolute", "mixed", "relative", "n/a"] = "n/a"
    sample_values: list[Any] = Field(default_factory=list, max_length=5)


class FormulaTrap(_Base):
    code: Literal[
        "MIXED_KEY_TYPES",
        "NUMBERS_AS_TEXT_KEYS",
        "UNANCHORED_RANGE",
        "DEPRECATED_LOOKUP",
        "APPROXIMATE_MATCH",
        "NESTED_IF",
        "VOLATILE_FUNCTION",
        "EXTERNAL_LINK",
        "BROKEN_REFERENCE",
    ]
    message: str
    ref: str | None = None


class FormulaInspection(_Base):
    schema_version: str = SCHEMA_VERSION
    file_name: str
    sheet: str
    cell: str
    formula: str | None = Field(description="Raw formula text, or None for a constant.")
    cached_value: Any = None
    functions: list[str] = Field(default_factory=list)
    if_nesting_depth: int = 0
    precedents: list[PrecedentRef] = Field(default_factory=list)
    precedents_truncated: int = 0
    traps: list[FormulaTrap] = Field(default_factory=list)
    suggested_formula: str | None = Field(
        default=None, description="Modern equivalent (XLOOKUP, _xlfn-prefixed for the file), when derivable."
    )
    alternative_formula: str | None = Field(
        default=None, description="Backward-compatible equivalent (INDEX/MATCH), when derivable."
    )


class UpgradeResult(_Base):
    schema_version: str = SCHEMA_VERSION
    source_file: str
    output_path: str
    sheet: str
    cells_written: list[str] = Field(default_factory=list, description="Capped list of coordinates written.")
    cells_written_count: int = 0
    old_formula: str | None = None
    new_formula: str
    passed: bool
    verification: VerificationResult


# --------------------------------------------------------------------------- normalizer


class ExportColumn(_Base):
    index: int = Field(ge=1, description="1-based column index in the source sheet.")
    header: str
    clean_header: str
    inferred_type: Literal["date", "currency", "number", "text", "empty"]
    null_count: int = 0
    date_formats: dict[str, int] = Field(default_factory=dict, description="Date format label -> count.")
    currency_strings: int = 0
    parenthesis_negatives: int = 0
    numbers_as_text: int = 0
    whitespace_issues: int = 0


class ExportAnalysis(_Base):
    schema_version: str = SCHEMA_VERSION
    file_name: str
    sheet: str
    header_row: int | None
    title_rows: list[int] = Field(default_factory=list)
    data_first_row: int | None = None
    data_last_row: int | None = None
    merged_ranges: list[str] = Field(default_factory=list)
    merged_count: int = 0
    subtotal_rows: list[int] = Field(default_factory=list)
    footer_rows: list[int] = Field(default_factory=list)
    blank_rows: int = 0
    duplicate_rows: list[int] = Field(default_factory=list, description="Source row numbers repeating an earlier row; capped.")
    duplicate_count: int = 0
    columns: list[ExportColumn] = Field(default_factory=list)
    recommendations: list[str] = Field(default_factory=list)


class NormalizeResult(_Base):
    schema_version: str = SCHEMA_VERSION
    source_file: str
    output_path: str
    power_query_path: str
    sheet: str
    table_name: str
    table_ref: str
    rows_in: int
    rows_out: int
    removed_subtotals: int
    removed_footers: int
    removed_blank: int
    removed_duplicates: int
    filled_merged_cells: int
    columns: dict[str, str] = Field(description="Clean header -> output type.")
    unparsed_values: int = Field(default=0, description="Cells left as text because they could not be parsed.")


# --------------------------------------------------------------------------- reconciler


class JoinKeyCandidate(_Base):
    column_a: str
    column_b: str
    score: float = Field(ge=0, le=1)
    header_similarity: float = Field(ge=0, le=1)
    value_overlap_pct: float = Field(ge=0, le=100)
    uniqueness_a: float = Field(ge=0, le=1)
    uniqueness_b: float = Field(ge=0, le=1)


class BridgeLine(_Base):
    label: str
    amount: str = Field(description="Exact decimal amount with 2 places, as text.")
    count: int = 0


class VarianceSample(_Base):
    key: str
    amount_a: str
    amount_b: str
    difference: str


class ReconciliationResult(_Base):
    schema_version: str = SCHEMA_VERSION
    file_a: str
    file_b: str
    output_path: str
    key_a: str
    key_b: str
    amount_a: str
    amount_b: str
    matched: int
    variances: int
    only_in_a: int
    only_in_b: int
    duplicate_keys_a: int = 0
    duplicate_keys_b: int = 0
    blank_keys_skipped: int = 0
    total_a: str
    total_b: str
    difference: str
    bridge: list[BridgeLine] = Field(default_factory=list)
    unexplained: str = Field(description="Always '0.00' when the bridge is complete.")
    top_variances: list[VarianceSample] = Field(default_factory=list, max_length=10)
    notes: list[str] = Field(default_factory=list)
