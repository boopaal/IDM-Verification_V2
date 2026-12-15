"""Smart test case generator, exact-path JSON/XML mutator, and cURL builder."""

from __future__ import annotations

import copy
from datetime import datetime, timedelta, timezone
import io
import json
import random
import re
import shlex
import uuid
import xml.etree.ElementTree as ET
from typing import Any

from .models import FieldRule, RequestIdConfig, TestCaseSpec

WIB_TZ = timezone(timedelta(hours=7))


def get_cimb_timestamp() -> str:
    return datetime.now(WIB_TZ).strftime("%Y-%m-%dT%H:%M:%S+07:00")


def generate_request_id(cfg: RequestIdConfig | None) -> str:
    """Generate a Request-ID / CIMB_RqUID according to RequestIdConfig."""
    if cfg is None:
        return ""
    mode = (cfg.mode or "static").strip().lower()
    if mode == "uuid":
        return str(uuid.uuid4())
    if mode == "prefix_random":
        digits = max(1, min(int(cfg.random_digits or 3), 12))
        upper = (10 ** digits) - 1
        suffix = f"{random.randint(0, upper):0{digits}d}"
        return f"{cfg.prefix}{suffix}"
    return cfg.static_value


HEADER_PROTOCOL_TEMPLATES = [
    {
        "Test Case": "Header Invalid Validation",
        "Format": "JSON",
        "Target Field": "CIMB-APIKey",
        "Expected HTTP Status": "401 Unauthorized",
        "Expected Status Code": "401",
        "Expected Status Description": "Invalid client id or secret.",
    },
    {
        "Test Case": "Request-ID Invalid Validation",
        "Format": "JSON",
        "Target Field": "Request-ID",
        "Expected HTTP Status": "400 Bad Request",
        "Expected Status Code": "400",
        "Expected Status Description": "API Specification validation failed. Request headers do not match with API headers.",
    },
    {
        "Test Case": "Timestamp Invalid Format",
        "Format": "JSON",
        "Target Field": "CIMB-Timestamp",
        "Expected HTTP Status": "400 Bad Request",
        "Expected Status Code": "400",
        "Expected Status Description": "Header CIMB-Timestamp is missing or invalid",
    },
    {
        "Test Case": "Timestamp Time Validation",
        "Format": "JSON",
        "Target Field": "CIMB-Timestamp",
        "Expected HTTP Status": "400 Bad Request",
        "Expected Status Code": "400",
        "Expected Status Description": "Invalid Time / Request Time:",
    },
    {
        "Test Case": "Invalid Content-Type",
        "Format": "JSON",
        "Target Field": "Content-Type",
        "Expected HTTP Status": "400 Bad Request",
        "Expected Status Code": "400",
        "Expected Status Description": "Request Content-type application/xml is invalid",
    },
    {
        "Test Case": "Invalid Content-Type",
        "Format": "XML",
        "Target Field": "Content-Type",
        "Expected HTTP Status": "200 OK",
        "Expected Status Code": "-",
        "Expected Status Description": "API Specification validation failed",
    },
    {
        "Test Case": "Invalid Consumer ID or Business Service ID",
        "Format": "XML-Header",
        "Target Field": "CIMB_ConsumerId",
        "Expected HTTP Status": "200 OK",
        "Expected Status Code": "2002",
        "Expected Status Description": "Invalid Consumer ID or Business Service ID doesn't exist",
    },
    {
        "Test Case": "Invalid Service ID",
        "Format": "XML-Header",
        "Target Field": "CIMB_ServiceName",
        "Expected HTTP Status": "200 OK",
        "Expected Status Code": "2003",
        "Expected Status Description": "error invalid Service Name",
    },
    {
        "Test Case": "Authentication failure for the user",
        "Format": "XML-Header",
        "Target Field": "CIMB_ConsumerPasswd",
        "Expected HTTP Status": "200 OK",
        "Expected Status Code": "2010",
        "Expected Status Description": "invalid username password",
    },
]

AVAILABLE_SCENARIO_CATEGORIES = [
    "Positive - Happy Path",
    "Positive - Mandatory Only",
    "Header Protocol",
    "Missing Mandatory Field",
    "Empty / Null Mandatory Field",
    "Invalid Data Type",
    "Minimum Length",
    "Maximum Length",
    "Format / Regex Violation",
    "Error LOV Mapping",
]


def _has_format_constraint(rule: FieldRule) -> bool:
    if rule.pattern:
        return True
    dt = rule.data_type.lower()
    return any(k in dt for k in ("numeric", "date", "time", "decimal", "number", "int", "bool"))


def _location_priority(loc: str) -> int:
    s = (loc or "").strip().lower()
    if s == "header":
        return 0
    if s == "body":
        return 1
    return 2


def expand_test_cases(
    input_rules: list[FieldRule],
    format_mode: str = "JSON",
    selected_categories: list[str] | None = None,
) -> list[TestCaseSpec]:
    """Generate Positive, Header, and Field-level Negative TestCaseSpec list."""
    cats = set(selected_categories) if selected_categories is not None else set(AVAILABLE_SCENARIO_CATEGORIES)
    fmt = format_mode.upper()
    cases: list[TestCaseSpec] = []
    active_rules = [r for r in input_rules if r.include]

    # 1. Positive scenarios
    if "Positive - Happy Path" in cats:
        cases.append(
            TestCaseSpec(
                case_id=0,
                location="All",
                field_name="ALL_FIELDS",
                target_path="$",
                test_case="Positive - Happy Path (All Fields)",
                mutation_type="positive",
                scenario_type="Positive",
                format_mode=fmt,
                expected_http_status="200 OK",
                expected_status_code="0",
                expected_status_desc="SUCCESS",
                field_order=-10,
            )
        )

    if "Positive - Mandatory Only" in cats and any(not r.is_mandatory and not r.is_header for r in active_rules):
        cases.append(
            TestCaseSpec(
                case_id=0,
                location="Body",
                field_name="OPTIONAL_FIELDS",
                target_path="$",
                test_case="Positive - Mandatory Fields Only (Omit Optional)",
                mutation_type="positive_mandatory_only",
                scenario_type="Positive",
                format_mode=fmt,
                expected_http_status="200 OK",
                expected_status_code="0",
                expected_status_desc="SUCCESS",
                field_order=-9,
            )
        )

    # 2. Header protocol scenarios
    if "Header Protocol" in cats:
        for tpl in HEADER_PROTOCOL_TEMPLATES:
            if fmt in tpl["Format"].upper():
                cases.append(
                    TestCaseSpec(
                        case_id=0,
                        location="Header",
                        field_name=tpl["Target Field"],
                        target_path=tpl["Target Field"],
                        test_case=tpl["Test Case"],
                        mutation_type="header_protocol",
                        scenario_type="Negative",
                        format_mode=tpl["Format"],
                        expected_http_status=tpl["Expected HTTP Status"],
                        expected_status_code=tpl["Expected Status Code"],
                        expected_status_desc=tpl["Expected Status Description"],
                        field_order=-5,
                    )
                )

    # 3. Per-field negative scenarios (Body + Header fields from spec)
    exp_http = "400 Bad Request" if fmt == "JSON" else "200 OK"
    for rule in active_rules:
        if rule.is_header:
            # Header protocol cases already cover Request-ID / CIMB-APIKey / CIMB-Timestamp
            continue

        if rule.is_mandatory and "Missing Mandatory Field" in cats:
            cases.append(
                TestCaseSpec(
                    case_id=0,
                    location=rule.location,
                    field_name=rule.field_name,
                    target_path=rule.path,
                    test_case=f"Missing Mandatory Field - {rule.field_name}",
                    mutation_type="missing",
                    scenario_type="Negative",
                    format_mode=fmt,
                    expected_http_status=exp_http,
                    expected_status_code="400" if fmt == "JSON" else "2077",
                    expected_status_desc="has missing required properties" if fmt == "JSON" else "Insufficient mandatory fields",
                    field_order=rule.order,
                )
            )

        if rule.is_mandatory and "Empty / Null Mandatory Field" in cats and fmt == "JSON":
            cases.append(
                TestCaseSpec(
                    case_id=0,
                    location=rule.location,
                    field_name=rule.field_name,
                    target_path=rule.path,
                    test_case=f"Empty / Null Mandatory Field - {rule.field_name}",
                    mutation_type="empty",
                    scenario_type="Negative",
                    format_mode=fmt,
                    expected_http_status=exp_http,
                    expected_status_code="400",
                    expected_status_desc="is too short" if (rule.min_length or 1) > 0 else "does not match",
                    field_order=rule.order,
                )
            )

        if "Invalid Data Type" in cats and fmt == "JSON":
            cases.append(
                TestCaseSpec(
                    case_id=0,
                    location=rule.location,
                    field_name=rule.field_name,
                    target_path=rule.path,
                    test_case=f"Invalid Data Type - {rule.field_name}",
                    mutation_type="invalid_type",
                    scenario_type="Negative",
                    format_mode=fmt,
                    expected_http_status=exp_http,
                    expected_status_code="400",
                    expected_status_desc="does not match any allowed primitive type",
                    field_order=rule.order,
                )
            )

        if "Minimum Length" in cats and (rule.min_length is not None and rule.min_length > 1):
            cases.append(
                TestCaseSpec(
                    case_id=0,
                    location=rule.location,
                    field_name=rule.field_name,
                    target_path=rule.path,
                    test_case=f"Minimum Length - {rule.field_name}",
                    mutation_type="min_len",
                    scenario_type="Negative",
                    format_mode=fmt,
                    expected_http_status=exp_http,
                    expected_status_code="400" if fmt == "JSON" else "2077",
                    expected_status_desc="is too short" if fmt == "JSON" else "Insufficient mandatory fields",
                    field_order=rule.order,
                )
            )

        if "Maximum Length" in cats and (rule.max_length is not None and rule.max_length > 0):
            cases.append(
                TestCaseSpec(
                    case_id=0,
                    location=rule.location,
                    field_name=rule.field_name,
                    target_path=rule.path,
                    test_case=f"Maximum Length - {rule.field_name}",
                    mutation_type="max_len",
                    scenario_type="Negative",
                    format_mode=fmt,
                    expected_http_status=exp_http,
                    expected_status_code="400" if fmt == "JSON" else "2078",
                    expected_status_desc="is too long" if fmt == "JSON" else "Insufficient format fields",
                    field_order=rule.order,
                )
            )

        if "Format / Regex Violation" in cats and _has_format_constraint(rule):
            cases.append(
                TestCaseSpec(
                    case_id=0,
                    location=rule.location,
                    field_name=rule.field_name,
                    target_path=rule.path,
                    test_case=f"Format / Regex Violation - {rule.field_name}",
                    mutation_type="regex",
                    scenario_type="Negative",
                    format_mode=fmt,
                    expected_http_status=exp_http,
                    expected_status_code="400" if fmt == "JSON" else "2078",
                    expected_status_desc="does not match input string" if fmt == "JSON" else "Insufficient format fields",
                    field_order=rule.order,
                )
            )

        if "Error LOV Mapping" in cats and rule.has_lov:
            cases.append(
                TestCaseSpec(
                    case_id=0,
                    location=rule.location,
                    field_name=rule.field_name,
                    target_path=rule.path,
                    test_case=f"Error LOV Mapping - {rule.field_name}",
                    mutation_type="lov",
                    scenario_type="Negative",
                    format_mode=fmt,
                    expected_http_status=exp_http,
                    expected_status_code="2071",
                    expected_status_desc="ESBLOVId=",
                    field_order=rule.order,
                )
            )

    cases.sort(key=lambda c: (_location_priority(c.location), c.field_order, c.field_name, c.test_case))
    for i, c in enumerate(cases, start=1):
        c.case_id = i
    return cases


# --------------------------------------------------------------------------- #
# Exact-Path JSON Mutation Helpers
# --------------------------------------------------------------------------- #
def _parse_segments(path_str: str) -> list[tuple[str, bool]]:
    p = (path_str or "").strip()
    if p.startswith("$."):
        p = p[2:]
    elif p.startswith("$"):
        p = p[1:]
    segs: list[tuple[str, bool]] = []
    for raw in p.split("."):
        raw = raw.strip()
        if not raw:
            continue
        is_arr = False
        if raw.endswith("[]"):
            raw, is_arr = raw[:-2], True
        elif raw.endswith("[*]"):
            raw, is_arr = raw[:-3], True
        else:
            m = re.match(r"^(.*)\[\d+\]$", raw)
            if m:
                raw, is_arr = m.group(1), True
        segs.append((raw, is_arr))
    return segs


def _compute_mutated_value(orig_val: Any, mut_type: str, rule: FieldRule | None) -> Any:
    dtype = (rule.data_type if rule else "").lower()
    is_numeric_str = "numeric" in dtype
    if mut_type == "empty":
        return ""
    if mut_type == "invalid_type":
        if isinstance(orig_val, (int, float)) or "int" in dtype or "number" in dtype or "bool" in dtype:
            return "INVALID_TYPE_STR"
        return 123456
    if mut_type == "min_len":
        target_len = max((rule.min_length or 2) - 1, 0) if rule else 0
        if target_len == 0:
            return ""
        ch = "1" if is_numeric_str else "A"
        return ch * target_len
    if mut_type == "max_len":
        target_len = (rule.max_length + 1) if (rule and rule.max_length) else 255
        ch = "9" if is_numeric_str else "X"
        return ch * target_len
    if mut_type == "regex":
        candidates: list[str] = []
        if "numeric" in dtype or "int" in dtype or "number" in dtype or "long" in dtype:
            candidates.extend(["ABC_INVALID", "@@@INVALID!!!"])
        elif "date" in dtype or "time" in dtype:
            candidates.extend(["9999-99-99", "NOT-A-DATE"])
        elif "bool" in dtype:
            candidates.extend(["NOT_A_BOOL", "999"])
        candidates.extend(["@@@INVALID_REGEX!!!", "ABC_INVALID", "123456", "invalid-format"])

        pattern = (rule.pattern if rule else "").strip()
        if pattern:
            try:
                rx = re.compile(pattern)
                for cand in candidates:
                    if not rx.fullmatch(cand):
                        return cand
            except re.error:
                pass
        return candidates[0]
    if mut_type == "lov":
        return "INVALID_LOV_999"
    return orig_val


def mutate_json_by_path(
    obj: Any,
    target_path: str,
    mut_type: str,
    rule: FieldRule | None = None,
) -> tuple[Any, str, str]:
    """Mutate only the node at `target_path` (e.g. $.system.terminalId).

    Returns (mutated_obj, original_preview, mutated_preview).
    """
    cloned = copy.deepcopy(obj)
    segments = _parse_segments(target_path)
    if not segments:
        return cloned, "", ""

    orig_preview = ""
    mut_preview = ""

    def apply_at(node: Any, idx: int) -> None:
        nonlocal orig_preview, mut_preview
        key, is_arr = segments[idx]
        is_last = idx == len(segments) - 1

        if not isinstance(node, dict):
            return

        if is_last:
            if mut_type == "missing":
                if key in node:
                    orig_preview = repr(node[key])
                    del node[key]
                    mut_preview = "<DELETED>"
                return
            orig_val = node.get(key)
            orig_preview = repr(orig_val)
            new_val = _compute_mutated_value(orig_val, mut_type, rule)
            node[key] = new_val
            mut_preview = repr(new_val)
            return

        if key not in node:
            return
        nxt = node[key]
        if is_arr and isinstance(nxt, list):
            for elem in nxt:
                apply_at(elem, idx + 1)
        elif isinstance(nxt, list) and nxt:
            apply_at(nxt[0], idx + 1)
        else:
            apply_at(nxt, idx + 1)

    apply_at(cloned, 0)
    return cloned, orig_preview, mut_preview


def strip_optional_fields_json(obj: Any, input_rules: list[FieldRule]) -> Any:
    """Remove all optional ('O') fields from a JSON payload for Mandatory-Only positive testing."""
    cloned = copy.deepcopy(obj)
    for rule in input_rules:
        if not rule.is_header and not rule.is_mandatory and rule.path.startswith("$"):
            cloned, _, _ = mutate_json_by_path(cloned, rule.path, "missing", rule)
    return cloned


def _xml_local_tag(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def mutate_xml_element(
    xml_str: str,
    target_path_or_tag: str,
    mode: str = "missing",
    new_text: str | None = None,
    rule: FieldRule | None = None,
) -> tuple[str, str, str]:
    """Mutate an XML element by exact XPath (/Root/Parent/Tag) or local tag name."""
    try:
        namespaces = dict(
            node for _, node in ET.iterparse(io.StringIO(xml_str), events=["start-ns"])
        )
        for prefix, uri in namespaces.items():
            ET.register_namespace(prefix, uri)
        root = ET.fromstring(xml_str)
        use_xpath = target_path_or_tag.startswith("/")
        target_norm = target_path_or_tag.strip()
        orig_preview = ""
        mut_preview = ""
        found = False

        def walk(elem: ET.Element, parent: ET.Element | None, cur_path: str) -> None:
            nonlocal orig_preview, mut_preview, found
            if found:
                return
            local_name = _xml_local_tag(elem.tag)
            this_path = f"{cur_path}/{local_name}"
            matched = (this_path == target_norm) if use_xpath else (local_name == target_norm)
            if matched:
                found = True
                orig_preview = repr(elem.text or "")
                if new_text is not None:
                    elem.text = new_text
                    mut_preview = repr(new_text)
                elif mode == "missing":
                    if parent is not None:
                        parent.remove(elem)
                    mut_preview = "<DELETED>"
                else:
                    val = str(_compute_mutated_value(elem.text or "", mode, rule))
                    elem.text = val
                    mut_preview = repr(val)
                return
            for child in list(elem):
                walk(child, elem, this_path)

        walk(root, None, "")
        return ET.tostring(root, encoding="unicode"), orig_preview, mut_preview
    except Exception:
        return xml_str, "", ""


def strip_optional_fields_xml(xml_str: str, input_rules: list[FieldRule]) -> str:
    out = xml_str
    for rule in input_rules:
        if not rule.is_header and not rule.is_mandatory:
            target = rule.path if rule.path.startswith("/") else rule.field_name
            out, _, _ = mutate_xml_element(out, target, mode="missing", rule=rule)
    return out


def build_mutated_request(
    tc: TestCaseSpec,
    base_headers: dict[str, str],
    base_body: str,
    rules_by_path: dict[str, FieldRule] | None = None,
    all_rules: list[FieldRule] | None = None,
    format_mode: str = "JSON",
    auto_uuid_request_id: bool = False,
    request_id_cfg: RequestIdConfig | None = None,
) -> tuple[dict[str, str], str, str, str]:
    """Build (headers, body_str, orig_preview, mut_preview) for a TestCaseSpec."""
    headers = dict(base_headers)
    effective_rid_cfg = request_id_cfg
    if effective_rid_cfg is None and auto_uuid_request_id:
        effective_rid_cfg = RequestIdConfig(mode="uuid")
    generated_rid = generate_request_id(effective_rid_cfg) if effective_rid_cfg else ""

    if format_mode.upper() == "JSON":
        if "CIMB-Timestamp" in headers:
            headers["CIMB-Timestamp"] = get_cimb_timestamp()
        if generated_rid:
            headers["Request-ID"] = generated_rid

    rule = (rules_by_path or {}).get(tc.target_path)
    tc_lower = tc.test_case.lower()

    if format_mode.upper() == "JSON":
        raw_clean = base_body.strip() if base_body else "{}"
        try:
            body_obj = json.loads(raw_clean)
        except Exception:
            body_obj = {}

        if tc.mutation_type == "positive":
            return headers, json.dumps(body_obj, ensure_ascii=False), "-", "Valid Base Payload"

        if tc.mutation_type == "positive_mandatory_only":
            stripped = strip_optional_fields_json(body_obj, all_rules or [])
            return headers, json.dumps(stripped, ensure_ascii=False), "All Fields", "Optional Fields Stripped"

        if tc.mutation_type == "header_protocol":
            orig = ""
            mut = ""
            if "request-id" in tc_lower:
                orig = repr(headers.get("Request-ID", ""))
                headers["Request-ID"] = ""
                mut = "''"
            elif "header invalid" in tc_lower:
                orig = repr(headers.get("CIMB-APIKey", ""))
                headers.pop("CIMB-APIKey", None)
                mut = "<REMOVED>"
            elif "timestamp invalid format" in tc_lower:
                orig = repr(headers.get("CIMB-Timestamp", ""))
                headers["CIMB-Timestamp"] = "INVALID-TIMESTAMP-FORMAT"
                mut = "'INVALID-TIMESTAMP-FORMAT'"
            elif "timestamp time validation" in tc_lower:
                orig = repr(headers.get("CIMB-Timestamp", ""))
                headers["CIMB-Timestamp"] = "2020-01-01T00:00:00+07:00"
                mut = "'2020-01-01T00:00:00+07:00'"
            elif "invalid content-type" in tc_lower:
                orig = repr(headers.get("Content-Type", ""))
                headers["Content-Type"] = "application/xml"
                mut = "'application/xml'"
            return headers, json.dumps(body_obj, ensure_ascii=False), orig, mut

        mutated_obj, orig_p, mut_p = mutate_json_by_path(
            body_obj, tc.target_path, tc.mutation_type, rule
        )
        return headers, json.dumps(mutated_obj, ensure_ascii=False), orig_p, mut_p

    # XML Mode
    xml_body = base_body
    if generated_rid and "rquid" not in tc_lower:
        xml_body, _, _ = mutate_xml_element(xml_body, "CIMB_RqUID", new_text=generated_rid)

    if tc.mutation_type == "positive":
        return headers, xml_body, "-", "Valid Base Payload"

    if tc.mutation_type == "positive_mandatory_only":
        stripped_xml = strip_optional_fields_xml(xml_body, all_rules or [])
        return headers, stripped_xml, "All Fields", "Optional Fields Stripped"

    if tc.mutation_type == "header_protocol":
        if "invalid content-type" in tc_lower:
            orig = repr(headers.get("Content-Type", ""))
            headers["Content-Type"] = "application/json"
            return headers, xml_body, orig, "'application/json'"
        if "consumer id" in tc_lower:
            b, o, m = mutate_xml_element(xml_body, "CIMB_ConsumerId", new_text="INVALID_CONSUMER_999")
            return headers, b, o, m
        if "service id" in tc_lower:
            b, o, m = mutate_xml_element(xml_body, "CIMB_ServiceName", new_text="INVALID_SERVICE_NAME")
            return headers, b, o, m
        if "authentication" in tc_lower:
            b, o, m = mutate_xml_element(xml_body, "CIMB_ConsumerPasswd", new_text="WRONG_PASSWORD_123")
            return headers, b, o, m

    xml_target = tc.target_path if tc.target_path.startswith("/") else tc.field_name
    b, o, m = mutate_xml_element(xml_body, xml_target, mode=tc.mutation_type, rule=rule)
    return headers, b, o, m


def build_curl_command(method: str, url: str, headers: dict[str, str], body: str) -> str:
    parts = [f"curl -k -X {shlex.quote(method)} {shlex.quote(url)}"]
    for k, v in headers.items():
        parts.append(f"  -H {shlex.quote(f'{k}: {v}')}")
    if body:
        compact_body = body.replace("\n", " ").strip()
        parts.append(f"  -d {shlex.quote(compact_body)}")
    return " \\\n".join(parts)
