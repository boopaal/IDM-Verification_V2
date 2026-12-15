"""HTTP test executor, structured assertion evaluator, and response schema validator."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor, as_completed
from http import HTTPStatus
import json
import re
import ssl
import threading
import time
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
from typing import Any, Callable


def format_http_status(code: int) -> str:
    """Format HTTP status code with reason phrase, e.g. 200 -> '200 OK', 401 -> '401 Unauthorized'."""
    if not code:
        return "0 Connection Error"
    try:
        return f"{code} {HTTPStatus(code).phrase}"
    except ValueError:
        return str(code)


def _extract_xml_rquid(xml_str: str) -> str:
    try:
        root = ET.fromstring(xml_str)
        for elem in root.iter():
            if elem.tag.split("}", 1)[-1].lower() == "cimb_rquid":
                return (elem.text or "").strip()
    except Exception:
        pass
    return ""

try:
    import requests
    import urllib3

    HAS_REQUESTS = True
except ImportError:
    HAS_REQUESTS = False

from .generator import build_curl_command, build_mutated_request
from .models import ExecutionResult, FieldRule, RequestIdConfig, SchemaCheckItem, TestCaseSpec


def _http_call(
    method: str,
    url: str,
    headers: dict[str, str],
    body: str,
    timeout_sec: int,
    ssl_verify: bool | str,
) -> tuple[int, dict[str, str], str]:
    """Perform HTTP request via requests (if available) or urllib.request."""
    clean_headers = {str(k).strip(): str(v).strip() for k, v in headers.items()}
    if not any(k.lower() == "user-agent" for k in clean_headers):
        clean_headers["User-Agent"] = "IDM-Verification/2.0"
    if not any(k.lower() == "accept" for k in clean_headers):
        clean_headers["Accept"] = "*/*"

    if HAS_REQUESTS:
        if ssl_verify is False:
            urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
        with requests.Session() as sess:
            sess.trust_env = False
            resp = sess.request(
                method=method,
                url=url,
                headers=clean_headers,
                data=body.encode("utf-8"),
                timeout=timeout_sec,
                verify=ssl_verify,
            )
            return resp.status_code, dict(resp.headers), resp.text

    ctx = ssl.create_default_context()
    if ssl_verify is False:
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE
    elif isinstance(ssl_verify, str) and ssl_verify:
        ctx.load_verify_locations(cafile=ssl_verify)

    req = urllib.request.Request(
        url=url,
        data=body.encode("utf-8") if method.upper() != "GET" else None,
        headers=clean_headers,
        method=method.upper(),
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout_sec, context=ctx) as resp:
            return resp.status, dict(resp.headers), resp.read().decode("utf-8", errors="replace")
    except urllib.error.HTTPError as err:
        return err.code, dict(err.headers or {}), err.read().decode("utf-8", errors="replace")


def extract_status_fields(body_str: str) -> tuple[str, str, Any | None]:
    """Extract (statusCode, statusDescription, parsed_json_or_None) from response body."""
    s = (body_str or "").strip()
    if not s:
        return "", "", None

    if s.startswith("{") or s.startswith("["):
        try:
            obj = json.loads(s)
            if isinstance(obj, dict):
                code = str(
                    obj.get("statusCode")
                    or obj.get("StatusCode")
                    or obj.get("code")
                    or ""
                ).strip()
                desc = str(
                    obj.get("statusDesc")
                    or obj.get("statusDescription")
                    or obj.get("StatusDesc")
                    or obj.get("message")
                    or obj.get("error")
                    or ""
                ).strip()
                return code, desc, obj
        except Exception:
            pass

    if s.startswith("<"):
        try:
            root = ET.fromstring(s)
            code = ""
            desc = ""
            for elem in root.iter():
                tag = elem.tag.split("}")[-1].lower()
                if tag == "statuscode" and elem.text and not code:
                    code = elem.text.strip()
                elif tag in ("statusdesc", "statusdescription", "faultstring") and elem.text and not desc:
                    desc = elem.text.strip()
            return code, desc, None
        except Exception:
            pass

    return "", "", None


def _get_json_path_values(obj: Any, json_path: str) -> list[Any]:
    """Resolve $.a.b[].c against a parsed JSON object."""
    p = (json_path or "").strip()
    if p.startswith("$."):
        p = p[2:]
    elif p.startswith("$"):
        p = p[1:]
    segs = [s.strip() for s in p.split(".") if s.strip()]
    if not segs:
        return []

    current: list[Any] = [obj]
    for seg in segs:
        is_arr = seg.endswith("[]") or seg.endswith("[*]")
        key = seg[:-2] if seg.endswith("[]") else (seg[:-3] if seg.endswith("[*]") else seg)
        nxt: list[Any] = []
        for item in current:
            if isinstance(item, dict) and key in item:
                val = item[key]
                if is_arr and isinstance(val, list):
                    nxt.extend(val)
                elif isinstance(val, list):
                    nxt.extend(val)
                else:
                    nxt.append(val)
        current = nxt
        if not current:
            break
    return current


def validate_output_schema(
    response_obj: Any,
    output_rules: list[FieldRule],
) -> list[SchemaCheckItem]:
    """Validate an actual 200 OK JSON response against IDM Output rules."""
    if not isinstance(response_obj, dict) or not output_rules:
        return []

    items: list[SchemaCheckItem] = []
    for rule in output_rules:
        if rule.is_header or not rule.path.startswith("$"):
            continue
        vals = _get_json_path_values(response_obj, rule.path)
        non_null_vals = [v for v in vals if v is not None and v != ""]
        if not vals or not non_null_vals:
            if rule.is_mandatory:
                items.append(
                    SchemaCheckItem(
                        path=rule.path,
                        field_name=rule.field_name,
                        mandatory=rule.mandatory,
                        status="MISSING_MANDATORY",
                        note="Mandatory output field missing or empty in 200 response",
                    )
                )
            else:
                items.append(
                    SchemaCheckItem(
                        path=rule.path,
                        field_name=rule.field_name,
                        mandatory=rule.mandatory,
                        status="OPTIONAL_ABSENT",
                        note="Optional field not returned",
                    )
                )
        else:
            sample = str(non_null_vals[0])
            if rule.max_length and len(sample) > rule.max_length:
                items.append(
                    SchemaCheckItem(
                        path=rule.path,
                        field_name=rule.field_name,
                        mandatory=rule.mandatory,
                        status="LENGTH_EXCEEDED",
                        actual_value=sample[:120],
                        note=f"Actual len {len(sample)} > spec max {rule.max_length}",
                    )
                )
            else:
                items.append(
                    SchemaCheckItem(
                        path=rule.path,
                        field_name=rule.field_name,
                        mandatory=rule.mandatory,
                        status="PRESENT",
                        actual_value=sample[:120],
                        note="OK",
                    )
                )
    return items


def evaluate_response(
    tc: TestCaseSpec,
    actual_http: int,
    actual_body_str: str,
    output_rules: list[FieldRule] | None = None,
) -> tuple[str, str, str, str, list[SchemaCheckItem]]:
    """Evaluate HTTP status, statusCode, statusDesc, and (for Positive) response schema."""
    exp_http = (tc.expected_http_status or "").strip()
    exp_code = (tc.expected_status_code or "").strip()
    exp_desc = (tc.expected_status_desc or "").strip()

    actual_code, actual_desc, parsed_json = extract_status_fields(actual_body_str)

    http_ok = True
    if exp_http and exp_http != "-":
        http_ok = str(actual_http) == exp_http.split()[0]

    code_ok = True
    if exp_code and exp_code != "-":
        if actual_code:
            code_ok = actual_code == exp_code or exp_code in actual_code
        else:
            code_ok = exp_code in actual_body_str

    desc_ok = True
    if exp_desc and exp_desc != "-":
        key_phrase = re.split(r"\[\(|\(", exp_desc)[0].strip().lower()
        if key_phrase:
            haystack = (actual_desc or actual_body_str).lower()
            desc_ok = key_phrase in haystack

    schema_checks: list[SchemaCheckItem] = []
    schema_ok = True
    if tc.scenario_type == "Positive" and parsed_json is not None and output_rules:
        schema_checks = validate_output_schema(parsed_json, output_rules)
        missing_mand = [c for c in schema_checks if c.status == "MISSING_MANDATORY"]
        if missing_mand:
            schema_ok = False

    passed = http_ok and code_ok and desc_ok and schema_ok
    notes: list[str] = []
    if not http_ok:
        notes.append(f"HTTP mismatch (Actual: {actual_http}, Expected: {exp_http})")
    if not code_ok:
        notes.append(f"StatusCode '{exp_code}' mismatch (Actual: '{actual_code or 'N/A'}')")
    if not desc_ok:
        notes.append(f"StatusDesc '{exp_desc}' not matched")
    if not schema_ok:
        missing_names = ", ".join(c.field_name for c in schema_checks if c.status == "MISSING_MANDATORY")
        notes.append(f"Response missing mandatory fields: {missing_names}")

    return (
        "SUCCESS" if passed else "FAIL",
        "; ".join(notes) if notes else "Matches expected response",
        actual_code,
        actual_desc,
        schema_checks,
    )


def execute_single_test(
    tc: TestCaseSpec,
    target_url: str,
    http_method: str,
    base_headers: dict[str, str],
    base_body: str,
    rules_by_path: dict[str, FieldRule],
    all_input_rules: list[FieldRule],
    output_rules: list[FieldRule],
    format_mode: str = "JSON",
    timeout_sec: int = 15,
    ssl_verify: bool | str = False,
    dry_run: bool = False,
    auto_uuid_request_id: bool = False,
    request_id_cfg: RequestIdConfig | None = None,
) -> ExecutionResult:
    mut_hdrs, mut_body, orig_p, mut_p = build_mutated_request(
        tc,
        base_headers=base_headers,
        base_body=base_body,
        rules_by_path=rules_by_path,
        all_rules=all_input_rules,
        format_mode=format_mode,
        auto_uuid_request_id=auto_uuid_request_id,
        request_id_cfg=request_id_cfg,
    )
    curl_cmd = build_curl_command(http_method, target_url, mut_hdrs, mut_body)
    diff_str = f"{tc.target_path}: {orig_p} -> {mut_p}" if orig_p or mut_p else ""

    t0 = time.perf_counter()
    resp_hdrs: dict[str, str] = {}
    if not dry_run:
        try:
            actual_http, resp_hdrs, resp_body = _http_call(
                http_method, target_url, mut_hdrs, mut_body, timeout_sec, ssl_verify
            )
        except Exception as exc:
            actual_http = 0
            resp_body = f"Request Error: {exc}"
    else:
        exp_h = (tc.expected_http_status or "200").split()[0]
        actual_http = int(exp_h) if exp_h.isdigit() else 200
        if tc.scenario_type == "Positive" and format_mode.upper() == "JSON":
            resp_body = json.dumps(
                {"statusCode": "0", "subStatusCode": "00", "statusDesc": "SUCCESS"},
                indent=2,
            )
        else:
            resp_body = json.dumps(
                {
                    "httpStatus": actual_http,
                    "statusCode": tc.expected_status_code,
                    "statusDescription": tc.expected_status_desc,
                },
                indent=2,
            )
    latency_ms = round((time.perf_counter() - t0) * 1000.0, 1)

    status_label, note, actual_code, actual_desc, schema_checks = evaluate_response(
        tc, actual_http, resp_body, output_rules=output_rules
    )

    req_id_val = (
        mut_hdrs.get("Request-ID", "")
        if format_mode.upper() == "JSON"
        else _extract_xml_rquid(mut_body)
    )

    return ExecutionResult(
        case_id=tc.case_id,
        location=tc.location,
        field_name=tc.field_name,
        target_path=tc.target_path,
        test_case=tc.test_case,
        mutation_type=tc.mutation_type,
        scenario_type=tc.scenario_type,
        expected_http_status=tc.expected_http_status,
        expected_status_code=tc.expected_status_code,
        expected_status_desc=tc.expected_status_desc,
        actual_http_status=actual_http,
        actual_status_code=actual_code,
        actual_status_desc=actual_desc,
        latency_ms=latency_ms,
        result=status_label,
        notes=note,
        request_url=target_url,
        request_method=http_method,
        request_headers=mut_hdrs,
        request_body=mut_body,
        response_headers=resp_hdrs,
        response_body=resp_body,
        curl_command=curl_cmd,
        request_id=req_id_val,
        mutation_diff=diff_str,
        schema_checks=schema_checks,
        field_order=tc.field_order,
    )


def execute_batch(
    test_cases: list[TestCaseSpec],
    target_url: str,
    http_method: str,
    base_headers: dict[str, str],
    base_body: str,
    input_rules: list[FieldRule],
    output_rules: list[FieldRule],
    format_mode: str = "JSON",
    timeout_sec: int = 15,
    ssl_verify: bool | str = False,
    dry_run: bool = False,
    auto_uuid_request_id: bool = False,
    request_id_cfg: RequestIdConfig | None = None,
    concurrency: int = 5,
    progress_cb: Callable[[int, int], None] | None = None,
    cancel_event: threading.Event | None = None,
    result_cb: Callable[[ExecutionResult], None] | None = None,
) -> list[ExecutionResult]:
    """Execute a list of TestCaseSpec concurrently while supporting cooperative cancellation."""
    active_cases = [tc for tc in test_cases if tc.include]
    if not active_cases:
        return []

    rules_by_path = {r.path: r for r in input_rules}
    total = len(active_cases)
    results_map: dict[int, ExecutionResult] = {}
    workers = max(1, min(concurrency, 20))

    def _run_one(tc: TestCaseSpec) -> ExecutionResult | None:
        if cancel_event is not None and cancel_event.is_set():
            return None
        return execute_single_test(
            tc,
            target_url,
            http_method,
            base_headers,
            base_body,
            rules_by_path,
            input_rules,
            output_rules,
            format_mode,
            timeout_sec,
            ssl_verify,
            dry_run,
            auto_uuid_request_id,
            request_id_cfg,
        )

    pool = ThreadPoolExecutor(max_workers=workers)
    try:
        future_to_idx = {
            pool.submit(_run_one, tc): idx
            for idx, tc in enumerate(active_cases)
        }
        completed = 0
        for fut in as_completed(future_to_idx):
            if cancel_event is not None and cancel_event.is_set():
                for pending in future_to_idx:
                    pending.cancel()
            idx = future_to_idx[fut]
            if fut.cancelled():
                continue
            res = fut.result()
            if res is not None:
                results_map[idx] = res
                completed += 1
                if result_cb:
                    result_cb(res)
                if progress_cb:
                    progress_cb(completed, total)
            if cancel_event is not None and cancel_event.is_set():
                break
    finally:
        pool.shutdown(wait=False, cancel_futures=True)

    return [results_map[i] for i in sorted(results_map.keys())]


class RunJob:
    """Background batch execution controller with live progress and Force Cancel."""

    def __init__(self, total: int, merge_base: list[ExecutionResult] | None = None) -> None:
        self.total = total
        self.completed = 0
        self.passed = 0
        self.failed = 0
        self.done = False
        self.cancelled = False
        self.error: str = ""
        self.results: list[ExecutionResult] = []
        self.merge_base = merge_base
        self.cancel_event = threading.Event()
        self._lock = threading.Lock()
        self._thread: threading.Thread | None = None

    def start(self, **batch_kwargs: Any) -> None:
        def _worker() -> None:
            try:
                def _on_result(res: ExecutionResult) -> None:
                    with self._lock:
                        self.completed += 1
                        if res.result == "SUCCESS":
                            self.passed += 1
                        else:
                            self.failed += 1

                res_list = execute_batch(
                    cancel_event=self.cancel_event,
                    result_cb=_on_result,
                    **batch_kwargs,
                )
                with self._lock:
                    if self.merge_base is not None:
                        by_id = {r.case_id: r for r in res_list}
                        self.results = [by_id.get(r.case_id, r) for r in self.merge_base]
                    else:
                        self.results = res_list
                    self.cancelled = self.cancel_event.is_set()
                    self.done = True
            except Exception as exc:
                with self._lock:
                    self.error = str(exc)
                    self.done = True

        self._thread = threading.Thread(target=_worker, daemon=True)
        self._thread.start()

    def cancel(self) -> None:
        self.cancel_event.set()
        with self._lock:
            self.cancelled = True

    def snapshot(self) -> dict[str, Any]:
        with self._lock:
            return {
                "total": self.total,
                "completed": self.completed,
                "passed": self.passed,
                "failed": self.failed,
                "done": self.done,
                "cancelled": self.cancelled,
                "error": self.error,
                "results": list(self.results),
            }
