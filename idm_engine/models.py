"""Data models for IDM Verification V2."""

from __future__ import annotations

from dataclasses import dataclass, field as dc_field
from typing import Any

DATA_TYPE_OPTIONS: list[str] = [
    "String",
    "String (Numeric Only)",
    "AlphaNumeric",
    "Integer",
    "Long",
    "Number",
    "Decimal",
    "Boolean",
    "Date",
    "Datetime",
    "OpenEnum",
    "ClosedEnum",
    "NC",
    "Array",
]

MANDATORY_OPTIONS: list[str] = ["M", "O", "C", "N"]
LOCATION_OPTIONS: list[str] = ["Body", "Header"]

REGEX_PRESETS: dict[str, str] = {
    "None": "",
    "Numeric Only": r"^\d+$",
    "AlphaNumeric": r"^[A-Za-z0-9]+$",
    "Alpha Only": r"^[A-Za-z]+$",
    "ISO Date (YYYY-MM-DD)": r"^\d{4}-\d{2}-\d{2}$",
    "ISO Datetime": r"^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}.*$",
    "Email": r"^[^@\s]+@[^@\s]+\.[^@\s]+$",
    "UUID": r"^[0-9a-fA-F-]{36}$",
    "Y/N Flag": r"^[YN]$",
    "Custom": "",
}


def preset_name_for_pattern(pattern: str) -> str:
    """Return matching REGEX_PRESETS key for a given pattern string."""
    p = (pattern or "").strip()
    if not p:
        return "None"
    for name, regex in REGEX_PRESETS.items():
        if name not in ("None", "Custom") and regex == p:
            return name
    return "Custom"


@dataclass
class RequestIdConfig:
    """Configuration for Request-ID / CIMB_RqUID generation per test call."""

    mode: str = "prefix_random"  # "prefix_random" | "uuid" | "static"
    prefix: str = "QA-IDM-"
    random_digits: int = 3
    static_value: str = ""



@dataclass
class FieldRule:
    """Normalized validation & mapping rule for a single request or response field."""

    order: int
    side: str  # "input" | "output"
    location: str  # "Header" | "Body"
    field_name: str
    path: str  # e.g. "$.system.terminalId" or "/CIMB_AcctSummSvc/..."
    data_type: str = "String"
    length: str = ""
    min_length: int | None = None
    max_length: int | None = None
    mandatory: str = "O"  # "M" | "O" | "C" | ""
    lov_id: str = ""
    lov_values: list[str] = dc_field(default_factory=list)
    pattern: str = ""
    nullable: bool = False
    enum_values: list[str] = dc_field(default_factory=list)
    example: str = ""
    description: str = ""
    include: bool = True

    @property
    def is_mandatory(self) -> bool:
        return self.mandatory.strip().upper().startswith("M")

    @property
    def is_header(self) -> bool:
        return self.location.strip().lower() == "header"

    @property
    def has_lov(self) -> bool:
        return bool(self.lov_id.strip() and self.lov_id.strip().lower() not in ("nan", "none", "-"))


@dataclass
class SpecBundle:
    """Complete parsed metadata, rules, and sample payloads from an IDM workbook or JSON."""

    source_name: str = ""
    sheet_name: str = ""
    band_used: str = ""
    available_sheets: list[str] = dc_field(default_factory=list)
    available_bands: list[str] = dc_field(default_factory=list)
    service_name: str = ""
    interface_id: str = ""
    proc_code: str = ""
    endpoint: str = ""
    existing_endpoint: str = ""
    format_mode: str = "JSON"  # "JSON" | "XML"
    sample_request: str = ""
    sample_response: str = ""
    sample_headers: dict[str, str] = dc_field(default_factory=dict)
    input_rules: list[FieldRule] = dc_field(default_factory=list)
    output_rules: list[FieldRule] = dc_field(default_factory=list)
    lov_catalog: dict[str, list[str]] = dc_field(default_factory=dict)
    warnings: list[str] = dc_field(default_factory=list)


@dataclass
class TestCaseSpec:
    """One generated test case ready for preview or execution."""

    case_id: int
    location: str
    field_name: str
    target_path: str
    test_case: str
    mutation_type: str  # positive | positive_mandatory_only | header_protocol | missing | empty | null | invalid_type | min_len | max_len | regex | lov
    scenario_type: str  # Positive | Negative
    format_mode: str  # JSON | XML | XML-Header
    expected_http_status: str
    expected_status_code: str
    expected_status_desc: str
    field_order: int = 0
    mutated_value_preview: str = ""
    original_value_preview: str = ""
    include: bool = True


@dataclass
class SchemaCheckItem:
    """Result of validating one IDM Output rule against an actual 200 OK response."""

    path: str
    field_name: str
    mandatory: str
    status: str  # "PRESENT" | "MISSING_MANDATORY" | "OPTIONAL_ABSENT" | "LENGTH_EXCEEDED"
    actual_value: str = ""
    note: str = ""


@dataclass
class ExecutionResult:
    """Result of executing a single TestCaseSpec against an endpoint."""

    case_id: int
    location: str
    field_name: str
    target_path: str
    test_case: str
    mutation_type: str
    scenario_type: str
    expected_http_status: str
    expected_status_code: str
    expected_status_desc: str
    actual_http_status: int
    actual_status_code: str
    actual_status_desc: str
    latency_ms: float
    result: str  # "SUCCESS" | "FAIL"
    notes: str
    request_url: str
    request_method: str
    request_headers: dict[str, str]
    request_body: str
    response_headers: dict[str, str]
    response_body: str
    curl_command: str
    request_id: str = ""
    mutation_diff: str = ""
    schema_checks: list[SchemaCheckItem] = dc_field(default_factory=list)
    field_order: int = 0
    extra: dict[str, Any] = dc_field(default_factory=dict)
