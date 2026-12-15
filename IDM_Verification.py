"""IDM Verification V2 — Interactive QA API Test Generator, Executor & Inspector."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any
import xml.dom.minidom as minidom

import pandas as pd
import streamlit as st

from idm_engine.exporter import build_excel_report, build_report_filename
from idm_engine.generator import (
    AVAILABLE_SCENARIO_CATEGORIES,
    build_curl_command,
    build_mutated_request,
    expand_test_cases,
    generate_request_id,
    get_cimb_timestamp,
)
from idm_engine.json_analyzer import analyze_raw_json
from idm_engine.models import (
    DATA_TYPE_OPTIONS,
    LOCATION_OPTIONS,
    MANDATORY_OPTIONS,
    REGEX_PRESETS,
    ExecutionResult,
    FieldRule,
    RequestIdConfig,
    SpecBundle,
    TestCaseSpec,
    preset_name_for_pattern,
)
from idm_engine.runner import RunJob, execute_single_test, format_http_status
from idm_engine.spec_reader import load_idm_workbook, synthesize_json_from_rules
from idm_engine.xml_analyzer import analyze_raw_xml

PRESETS_PATH = Path(__file__).with_name("presets.json")

DEFAULT_RAW_JSON = (
    '{\n'
    '  "system": {\n'
    '    "retrievalReferenceNumber": "032806025975",\n'
    '    "terminalId": "00009441"\n'
    '  },\n'
    '  "accountNumber": "4568781099002868"\n'
    '}'
)

DEFAULT_RAW_XML = (
    '<?xml version="1.0" encoding="UTF-8"?>\n'
    '<CIMB_AcctSummSvc>\n'
    '  <CIMB_SignonRq>\n'
    '    <CIMB_ConsumerId>OCTO</CIMB_ConsumerId>\n'
    '    <CIMB_ConsumerPasswd>SECRET</CIMB_ConsumerPasswd>\n'
    '    <CIMB_ServiceName>AccountSummaryCASA</CIMB_ServiceName>\n'
    '  </CIMB_SignonRq>\n'
    '  <CIMB_AcctSummRq>\n'
    '    <CIMB_RqUID>QA-XML-001</CIMB_RqUID>\n'
    '    <AcctType>CDA</AcctType>\n'
    '    <CustPermId>0000000001234567890</CustPermId>\n'
    '  </CIMB_AcctSummRq>\n'
    '</CIMB_AcctSummSvc>'
)


def load_presets() -> dict[str, dict[str, Any]]:
    if PRESETS_PATH.exists():
        try:
            return json.loads(PRESETS_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {
        "Custom": {"base_url": "http://localhost:8080", "verify_ssl": False, "timeout_sec": 15}
    }


def pretty_body(raw: str) -> tuple[str, str]:
    """Return (formatted_text, language_for_st_code)."""
    s = (raw or "").strip()
    if not s:
        return "", "text"
    if s.startswith("{") or s.startswith("["):
        try:
            return json.dumps(json.loads(s), indent=2), "json"
        except Exception:
            return s, "json"
    if s.startswith("<"):
        try:
            dom = minidom.parseString(s.encode("utf-8"))
            return dom.toprettyxml(indent="  "), "xml"
        except Exception:
            return s, "xml"
    return s, "text"


def rules_to_df(rules: list[FieldRule]) -> pd.DataFrame:
    rows = []
    for r in rules:
        rows.append(
            {
                "Include": r.include,
                "Location": r.location,
                "Field Name": r.field_name,
                "Path": r.path,
                "Data Type": r.data_type,
                "M/O": r.mandatory,
                "Min Len": r.min_length if r.min_length is not None else 0,
                "Max Len": r.max_length if r.max_length is not None else 0,
                "Regex Preset": preset_name_for_pattern(r.pattern),
                "Pattern": r.pattern,
                "LOV ID": r.lov_id,
                "Example": r.example,
            }
        )
    return pd.DataFrame(rows)


def apply_df_edits_to_rules(rules: list[FieldRule], edited_df: pd.DataFrame) -> list[FieldRule]:
    updated: list[FieldRule] = []
    for idx, r in enumerate(rules):
        if idx < len(edited_df):
            row = edited_df.iloc[idx]
            r.include = bool(row["Include"])
            r.location = str(row["Location"])
            r.mandatory = str(row["M/O"])
            r.data_type = str(row["Data Type"])
            min_v = int(row["Min Len"]) if pd.notna(row["Min Len"]) and int(row["Min Len"]) > 0 else None
            max_v = int(row["Max Len"]) if pd.notna(row["Max Len"]) and int(row["Max Len"]) > 0 else None
            r.min_length = min_v
            r.max_length = max_v

            prev_preset = preset_name_for_pattern(r.pattern)
            chosen_preset = str(row.get("Regex Preset") or "None").strip()
            raw_pattern = str(row.get("Pattern") or "").strip()

            if chosen_preset != prev_preset:
                if chosen_preset == "None":
                    r.pattern = ""
                elif chosen_preset == "Custom":
                    r.pattern = raw_pattern
                else:
                    r.pattern = REGEX_PRESETS.get(chosen_preset, raw_pattern)
            else:
                r.pattern = raw_pattern

            r.lov_id = str(row["LOV ID"] or "").strip()
        updated.append(r)
    return updated


def cases_to_df(cases: list[TestCaseSpec]) -> pd.DataFrame:
    return pd.DataFrame(
        [
            {
                "Include": c.include,
                "No": c.case_id,
                "Location": c.location,
                "Field Name": c.field_name,
                "Target Path": c.target_path,
                "Scenario": c.scenario_type,
                "Test Case": c.test_case,
                "Expected HTTP": c.expected_http_status,
                "Expected Code": c.expected_status_code,
                "Expected Desc": c.expected_status_desc,
            }
            for c in cases
        ]
    )


def apply_df_edits_to_cases(cases: list[TestCaseSpec], edited_df: pd.DataFrame) -> list[TestCaseSpec]:
    for idx, c in enumerate(cases):
        if idx < len(edited_df):
            row = edited_df.iloc[idx]
            c.include = bool(row["Include"])
            c.expected_http_status = str(row["Expected HTTP"])
            c.expected_status_code = str(row["Expected Code"])
            c.expected_status_desc = str(row["Expected Desc"])
    return cases


def start_background_run(
    cases_to_run: list[TestCaseSpec],
    target_url: str,
    http_method: str,
    base_headers: dict[str, str],
    base_body: str,
    bundle: SpecBundle,
    timeout_sec: int,
    ssl_verify: bool | str,
    dry_run: bool,
    request_id_cfg: RequestIdConfig,
    concurrency: int,
    merge_base: list[ExecutionResult] | None = None,
) -> None:
    active_cases = [c for c in cases_to_run if c.include]
    job = RunJob(total=len(active_cases), merge_base=merge_base)
    job.start(
        test_cases=active_cases,
        target_url=target_url,
        http_method=http_method,
        base_headers=base_headers,
        base_body=base_body,
        input_rules=bundle.input_rules,
        output_rules=bundle.output_rules,
        format_mode=bundle.format_mode,
        timeout_sec=timeout_sec,
        ssl_verify=ssl_verify,
        dry_run=dry_run,
        request_id_cfg=request_id_cfg,
        concurrency=concurrency,
    )
    st.session_state["active_job"] = job


@st.dialog("Confirm Test Execution")
def confirm_run_dialog(
    cases_to_run: list[TestCaseSpec],
    target_url: str,
    http_method: str,
    base_headers: dict[str, str],
    base_body: str,
    bundle: SpecBundle,
    timeout_sec: int,
    ssl_verify: bool | str,
    dry_run: bool,
    request_id_cfg: RequestIdConfig,
    concurrency: int,
    merge_base: list[ExecutionResult] | None = None,
) -> None:
    active_count = sum(1 for c in cases_to_run if c.include)
    mode_badge = "🧪 DRY-RUN (Simulated)" if dry_run else "🌐 LIVE ENDPOINT HIT"
    st.markdown(f"**Mode:** {mode_badge}")
    st.markdown(f"**Target:** `{http_method}` `{target_url}`")
    st.markdown(f"**Cases to Execute:** **{active_count}** ({bundle.format_mode})")
    st.markdown(f"**Request-ID Sample:** `{generate_request_id(request_id_cfg) or '(empty)'}`")
    if not dry_run:
        st.warning("This will send live HTTP requests to the target endpoint.")

    c_ok, c_cancel = st.columns(2)
    with c_ok:
        if st.button("✅ Confirm & Start", type="primary", use_container_width=True):
            start_background_run(
                cases_to_run=cases_to_run,
                target_url=target_url,
                http_method=http_method,
                base_headers=base_headers,
                base_body=base_body,
                bundle=bundle,
                timeout_sec=timeout_sec,
                ssl_verify=ssl_verify,
                dry_run=dry_run,
                request_id_cfg=request_id_cfg,
                concurrency=concurrency,
                merge_base=merge_base,
            )
            st.rerun()
    with c_cancel:
        if st.button("Cancel", use_container_width=True):
            st.rerun()


@st.fragment(run_every="0.5s")
def render_live_execution_monitor() -> None:
    job: RunJob | None = st.session_state.get("active_job")
    if job is None:
        return

    snap = job.snapshot()
    total = max(snap["total"], 1)
    done_cnt = snap["completed"]

    if not snap["done"]:
        with st.container(border=True):
            col_info, col_stop = st.columns([3.5, 1])
            with col_info:
                st.markdown(
                    f"### ⏳ Executing Test Cases: **{done_cnt} / {snap['total']}** "
                    f"(✅ {snap['passed']} | ❌ {snap['failed']})"
                )
                st.progress(min(done_cnt / total, 1.0))
            with col_stop:
                st.write("")
                if st.button("🛑 Force Cancel", type="primary", use_container_width=True):
                    job.cancel()
                    st.warning("Cancelling remaining requests...")
    else:
        st.session_state["results"] = snap["results"]
        if snap["error"]:
            st.session_state["last_run_banner"] = ("error", f"Execution error: {snap['error']}")
        elif snap["cancelled"]:
            st.session_state["last_run_banner"] = (
                "warning",
                f"Execution cancelled at {done_cnt}/{snap['total']} cases. Partial results saved in Tab 3.",
            )
        else:
            st.session_state["last_run_banner"] = (
                "success",
                f"Completed {len(snap['results'])} test cases! Open Tab 3️⃣ Execution Results & Inspector.",
            )
        st.session_state["active_job"] = None
        st.rerun()


def _sync_bundle_state(sig: str, new_bundle: SpecBundle) -> None:
    """Update session state and bound editor widget keys whenever source/sheet/band changes."""
    hdr_json = json.dumps(new_bundle.sample_headers, indent=2)
    st.session_state["source_sig"] = sig
    st.session_state["bundle"] = new_bundle
    st.session_state["base_headers_text"] = hdr_json
    st.session_state["hdr_editor"] = hdr_json
    st.session_state["base_body_text"] = new_bundle.sample_request
    st.session_state["body_editor"] = new_bundle.sample_request
    st.session_state["results"] = []


st.set_page_config(page_title="IDM Verification V2", layout="wide")
st.title("🧪 IDM Verification V2 — QA API Test Generator & Inspector")
st.caption(
    "Generate positive & negative test cases from IDM Excel workbooks (Generic or Gateway), "
    "Raw Request JSON, or Raw Request XML, execute with live cancellation, and inspect responses in-app."
)

presets = load_presets()

# =========================================================================== #
# SIDEBAR: Input Source, Endpoint, Auth & Advanced Options
# =========================================================================== #
with st.sidebar:
    st.header("1. Input Source")
    input_mode = st.radio(
        "Source Type:",
        ["IDM Excel (.xlsx)", "Raw Request JSON", "Raw Request XML"],
    )

    bundle: SpecBundle | None = None

    if input_mode == "IDM Excel (.xlsx)":
        idm_file = st.file_uploader("Upload Excel IDM (.xlsx / .xlsm)", type=["xlsx", "xlsm"])
        if idm_file is not None:
            file_sig = f"xlsx:{idm_file.name}:{idm_file.size}"
            probe = load_idm_workbook(idm_file, band_choice="AUTO", source_name=idm_file.name)
            sheet_idx = (
                probe.available_sheets.index(probe.sheet_name)
                if probe.sheet_name in probe.available_sheets
                else 0
            )
            chosen_sheet = st.selectbox("Worksheet:", probe.available_sheets, index=sheet_idx)
            # Re-probe chosen sheet so band picker shows the exact bands available on that sheet
            sheet_probe = load_idm_workbook(
                idm_file, sheet_name=chosen_sheet, band_choice="AUTO", source_name=idm_file.name
            )
            band_options = sheet_probe.available_bands or ["GATEWAY", "GENERIC"]
            band_labels = {
                "GATEWAY": "GATEWAY (Translator / Existing)",
                "GENERIC": "GENERIC (ESB Orchestrator)",
            }
            band_choice = st.selectbox(
                "Spec Layer Band:",
                options=band_options,
                format_func=lambda b: band_labels.get(b, b),
            )
            full_sig = f"{file_sig}:{band_choice}:{chosen_sheet}"

            if st.session_state.get("source_sig") != full_sig:
                bundle = load_idm_workbook(
                    idm_file,
                    sheet_name=chosen_sheet,
                    band_choice=band_choice,
                    source_name=idm_file.name,
                )
                _sync_bundle_state(full_sig, bundle)
            else:
                bundle = st.session_state.get("bundle")

    elif input_mode == "Raw Request JSON":
        raw_json_upload = st.file_uploader("Upload Request JSON (Optional)", type=["json"])
        default_json = st.session_state.get("raw_json_input", DEFAULT_RAW_JSON)
        if raw_json_upload is not None:
            default_json = raw_json_upload.read().decode("utf-8", errors="replace")
        raw_json_text = st.text_area("Paste Request JSON:", value=default_json, height=180, key="raw_json_box")
        if st.button("🔍 Parse JSON into Test Rules", type="primary", use_container_width=True):
            try:
                bundle = analyze_raw_json(raw_json_text)
                _sync_bundle_state(f"json:{hash(raw_json_text)}", bundle)
                st.success(f"Extracted {len(bundle.input_rules)} fields from JSON.")
            except Exception as exc:
                st.error(f"Invalid JSON: {exc}")
        bundle = st.session_state.get("bundle")

    else:
        raw_xml_upload = st.file_uploader("Upload Request XML (Optional)", type=["xml"])
        default_xml = st.session_state.get("raw_xml_input", DEFAULT_RAW_XML)
        if raw_xml_upload is not None:
            default_xml = raw_xml_upload.read().decode("utf-8", errors="replace")
        raw_xml_text = st.text_area("Paste Request XML:", value=default_xml, height=180, key="raw_xml_box")
        if st.button("🔍 Parse XML into Test Rules", type="primary", use_container_width=True):
            try:
                bundle = analyze_raw_xml(raw_xml_text)
                _sync_bundle_state(f"xml:{hash(raw_xml_text)}", bundle)
                st.success(f"Extracted {len(bundle.input_rules)} fields from XML.")
            except Exception as exc:
                st.error(f"Invalid XML: {exc}")
        bundle = st.session_state.get("bundle")

    st.divider()
    st.header("2. Endpoint")
    preset_name = st.selectbox("Environment Preset:", list(presets.keys()))
    preset_cfg = presets[preset_name]
    default_base = preset_cfg.get("base_url", "http://localhost:8080").rstrip("/")
    spec_path = (bundle.endpoint if bundle else "") or "/api/service"
    suggested_url = spec_path if spec_path.startswith("http") else f"{default_base}/{spec_path.lstrip('/')}"

    target_url = st.text_input("Target Service URL:", value=suggested_url)
    http_method = st.selectbox("HTTP Method:", ["POST", "GET", "PUT"])

    st.divider()
    st.header("3. Auth & Request-ID")
    cimb_apikey_val = st.text_input("CIMB-APIKey:", value=st.session_state.get("cimb_apikey", ""), key="cimb_apikey")

    rid_mode_label = st.selectbox(
        "Request-ID Mode:",
        ["Prefix + Random Digits", "Auto UUID", "Static"],
        help="Applies to JSON Request-ID header and XML <CIMB_RqUID> tag.",
    )
    if rid_mode_label == "Prefix + Random Digits":
        c_pre, c_dig = st.columns([2, 1])
        with c_pre:
            rid_prefix = st.text_input("Prefix:", value=st.session_state.get("rid_prefix", "QA-IDM-"), key="rid_prefix")
        with c_dig:
            rid_digits = st.number_input("Digits:", min_value=1, max_value=12, value=3, key="rid_digits")
        request_id_cfg = RequestIdConfig(mode="prefix_random", prefix=rid_prefix, random_digits=int(rid_digits))
        st.caption(f"Example: `{rid_prefix}{'0' * (int(rid_digits) - 1)}7` (randomized per call)")
    elif rid_mode_label == "Auto UUID":
        request_id_cfg = RequestIdConfig(mode="uuid")
        st.caption("Generates a fresh UUID v4 per call.")
    else:
        rid_static = st.text_input("Request-ID (Static):", value=st.session_state.get("rid_static", ""), key="rid_static")
        request_id_cfg = RequestIdConfig(mode="static", static_value=rid_static)

    st.text_input("CIMB-Timestamp (live per call):", value=get_cimb_timestamp(), disabled=True)

    st.divider()
    with st.expander("⚙️ Advanced Options", expanded=False):
        concurrency = st.number_input("Threads (Concurrency):", min_value=1, max_value=20, value=5)
        timeout_sec = st.number_input(
            "Timeout (seconds):", min_value=1, max_value=120, value=int(preset_cfg.get("timeout_sec", 15))
        )
        disable_ssl = st.checkbox("Disable SSL Verification", value=not bool(preset_cfg.get("verify_ssl", False)))
        ca_bundle_path = st.text_input("Custom CA Bundle (.pem/.crt):", value="")
        dry_run_mode = st.checkbox(
            "Dry-Run (Simulate Locally)", value=False, help="Simulate responses locally without hitting the URL."
        )

if bundle is None:
    st.info("Upload an **IDM Excel (.xlsx)** or paste a **Raw Request JSON / XML** in the sidebar to begin.")
    st.stop()

# Show live execution monitor (with Force Cancel) ONLY while a job is actively running
if st.session_state.get("active_job") is not None:
    render_live_execution_monitor()

# Show last completion/cancellation banner once
if st.session_state.get("last_run_banner"):
    level, msg = st.session_state.pop("last_run_banner")
    getattr(st, level, st.info)(msg)

# Summary Banner
st.info(
    f"**Source:** `{bundle.source_name}` | **Sheet:** `{bundle.sheet_name or '-'}` | "
    f"**Band:** `{bundle.band_used or '-'}` | **Service:** `{bundle.service_name or '-'}` | "
    f"**Format:** `{bundle.format_mode}` | **Input Fields:** `{len(bundle.input_rules)}` | "
    f"**Output Fields:** `{len(bundle.output_rules)}`"
)
for w in bundle.warnings:
    st.warning(w)

# =========================================================================== #
# MAIN WORKSPACE TABS
# =========================================================================== #
tab_rules, tab_preview, tab_results = st.tabs(
    ["1️⃣ Spec Rules & Base Payload", "2️⃣ Generated Test Cases", "3️⃣ Execution Results & Inspector"]
)

# --------------------------------------------------------------------------- #
# TAB 1: Rules & Base Payload
# --------------------------------------------------------------------------- #
with tab_rules:
    st.session_state.setdefault("hdr_editor", json.dumps(bundle.sample_headers, indent=2))
    st.session_state.setdefault("body_editor", bundle.sample_request)

    c_hdr, c_body = st.columns(2)
    with c_hdr:
        base_headers_text = st.text_area(
            "Base Request Headers (JSON):",
            height=190,
            key="hdr_editor",
        )
        st.session_state["base_headers_text"] = base_headers_text

    with c_body:
        btn_row1, btn_row2, _ = st.columns([1.4, 1, 1])
        with btn_row1:
            if bundle.format_mode == "JSON" and st.button("✨ Auto-Synthesize JSON from Spec"):
                synth = synthesize_json_from_rules(bundle.input_rules, bundle.lov_catalog)
                st.session_state["base_body_text"] = synth
                st.session_state["body_editor"] = synth
                st.rerun()
        with btn_row2:
            if st.button(f"🧹 Format {bundle.format_mode}"):
                raw_cur = st.session_state.get("body_editor", "")
                formatted, _ = pretty_body(raw_cur)
                st.session_state["base_body_text"] = formatted
                st.session_state["body_editor"] = formatted
                st.rerun()

        base_body_text = st.text_area(
            f"Base Request Payload ({bundle.format_mode}):",
            height=190,
            key="body_editor",
        )
        st.session_state["base_body_text"] = base_body_text

    st.subheader(f"Input Field Rules ({len(bundle.input_rules)} fields) — Editable")
    dtype_choices = list(DATA_TYPE_OPTIONS)
    for r in bundle.input_rules:
        if r.data_type and r.data_type not in dtype_choices:
            dtype_choices.append(r.data_type)

    edited_rules_df = st.data_editor(
        rules_to_df(bundle.input_rules),
        use_container_width=True,
        hide_index=True,
        num_rows="fixed",
        column_config={
            "Include": st.column_config.CheckboxColumn("Include"),
            "Location": st.column_config.SelectboxColumn("Location", options=LOCATION_OPTIONS, required=True),
            "Data Type": st.column_config.SelectboxColumn("Data Type", options=dtype_choices, required=True),
            "M/O": st.column_config.SelectboxColumn("M/O", options=MANDATORY_OPTIONS, required=True),
            "Min Len": st.column_config.NumberColumn("Min Len", min_value=0, step=1),
            "Max Len": st.column_config.NumberColumn("Max Len", min_value=0, step=1),
            "Regex Preset": st.column_config.SelectboxColumn(
                "Regex Preset",
                options=list(REGEX_PRESETS.keys()),
                help="Select a preset to auto-fill Pattern, or choose Custom to type your own regex.",
            ),
            "Pattern": st.column_config.TextColumn("Pattern (Regex)"),
        },
        key="input_rules_editor",
    )
    bundle.input_rules = apply_df_edits_to_rules(bundle.input_rules, edited_rules_df)

    if bundle.output_rules:
        with st.expander(f"📤 Output Response Rules ({len(bundle.output_rules)} fields — used for Positive Schema Audit)"):
            st.dataframe(
                rules_to_df(bundle.output_rules).drop(columns=["Include", "Regex Preset"]),
                use_container_width=True,
                hide_index=True,
            )

# Resolve effective base headers
try:
    effective_headers = json.loads(st.session_state.get("base_headers_text", "{}"))
except Exception as exc:
    st.error(f"Base Request Headers is not valid JSON: {exc}")
    st.stop()

if bundle.format_mode == "JSON":
    effective_headers["Content-Type"] = effective_headers.get("Content-Type", "application/json")
    if cimb_apikey_val.strip():
        effective_headers["CIMB-APIKey"] = cimb_apikey_val.strip()
    effective_headers["CIMB-Timestamp"] = get_cimb_timestamp()
else:
    effective_headers["Content-Type"] = effective_headers.get("Content-Type", "application/xml")

effective_body = st.session_state.get("base_body_text", bundle.sample_request)
ssl_verify: bool | str = ca_bundle_path.strip() if ca_bundle_path.strip() else (not disable_ssl)
job_running = st.session_state.get("active_job") is not None

# --------------------------------------------------------------------------- #
# TAB 2: Generated Test Cases & Pre-Run Preview
# --------------------------------------------------------------------------- #
with tab_preview:
    selected_cats = st.multiselect(
        "Scenario Categories to Generate:",
        options=AVAILABLE_SCENARIO_CATEGORIES,
        default=AVAILABLE_SCENARIO_CATEGORIES,
    )
    generated_cases = expand_test_cases(
        bundle.input_rules,
        format_mode=bundle.format_mode,
        selected_categories=selected_cats,
    )

    st.caption(
        f"Generated **{len(generated_cases)}** test cases. Uncheck `Include` or edit expected values below before running."
    )
    edited_cases_df = st.data_editor(
        cases_to_df(generated_cases),
        use_container_width=True,
        hide_index=True,
        num_rows="fixed",
        key="tc_table_editor",
    )
    generated_cases = apply_df_edits_to_cases(generated_cases, edited_cases_df)
    st.session_state["generated_cases"] = generated_cases

    if generated_cases:
        with st.expander("🔎 Pre-Run Payload & cURL Preview (inspect any test case before sending)"):
            preview_idx = st.selectbox(
                "Select Case to Preview:",
                options=list(range(len(generated_cases))),
                format_func=lambda i: f"#{generated_cases[i].case_id} — {generated_cases[i].test_case}",
            )
            prev_tc = generated_cases[preview_idx]
            rules_map = {r.path: r for r in bundle.input_rules}
            p_hdrs, p_body, p_orig, p_mut = build_mutated_request(
                prev_tc,
                effective_headers,
                effective_body,
                rules_by_path=rules_map,
                all_rules=bundle.input_rules,
                format_mode=bundle.format_mode,
                request_id_cfg=request_id_cfg,
            )
            if p_orig or p_mut:
                st.caption(f"Changes: `{prev_tc.target_path}` | `{p_orig}` → `{p_mut}`")
            pc1, pc2 = st.columns(2)
            with pc1:
                st.markdown("**Headers**")
                st.code(json.dumps(p_hdrs, indent=2), language="json")
                st.markdown("**cURL**")
                st.code(build_curl_command(http_method, target_url, p_hdrs, p_body), language="bash")
            with pc2:
                st.markdown("**Mutated Body**")
                fmt_b, lang_b = pretty_body(p_body)
                st.code(fmt_b, language=lang_b)

    active_count = sum(1 for c in generated_cases if c.include)
    if st.button(
        f"🚀 Run {active_count} Selected Test Cases",
        type="primary",
        use_container_width=True,
        disabled=job_running or active_count == 0,
    ):
        confirm_run_dialog(
            cases_to_run=generated_cases,
            target_url=target_url,
            http_method=http_method,
            base_headers=effective_headers,
            base_body=effective_body,
            bundle=bundle,
            timeout_sec=int(timeout_sec),
            ssl_verify=ssl_verify,
            dry_run=dry_run_mode,
            request_id_cfg=request_id_cfg,
            concurrency=int(concurrency),
        )

# --------------------------------------------------------------------------- #
# TAB 3: Execution Results & Interactive Inspector
# --------------------------------------------------------------------------- #
with tab_results:
    results: list[ExecutionResult] = st.session_state.get("results", [])
    if not results:
        st.info("No execution results yet. Click **🚀 Run Selected Test Cases** in Tab 2.")
    else:
        total_cnt = len(results)
        pass_cnt = sum(1 for r in results if r.result == "SUCCESS")
        fail_cnt = total_cnt - pass_cnt
        pass_rate = (pass_cnt / total_cnt * 100.0) if total_cnt else 0.0

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Total", total_cnt)
        k2.metric("Success", pass_cnt)
        k3.metric("Fail", fail_cnt)
        k4.metric("Pass Rate", f"{pass_rate:.1f}%")

        act1, act2, _ = st.columns([1.2, 1.8, 1.6])
        with act1:
            if fail_cnt > 0 and st.button(f"🔄 Re-run {fail_cnt} Failed Only", disabled=job_running):
                failed_ids = {r.case_id for r in results if r.result == "FAIL"}
                cases_map = {c.case_id: c for c in st.session_state.get("generated_cases", [])}
                to_rerun = [cases_map[cid] for cid in failed_ids if cid in cases_map]
                if to_rerun:
                    confirm_run_dialog(
                        cases_to_run=to_rerun,
                        target_url=target_url,
                        http_method=http_method,
                        base_headers=effective_headers,
                        base_body=effective_body,
                        bundle=bundle,
                        timeout_sec=int(timeout_sec),
                        ssl_verify=ssl_verify,
                        dry_run=dry_run_mode,
                        request_id_cfg=request_id_cfg,
                        concurrency=int(concurrency),
                        merge_base=results,
                    )
        with act2:
            excel_bytes = build_excel_report(
                results,
                service_name=bundle.service_name or "IDMService",
                format_mode=bundle.format_mode,
                target_url=target_url,
            )
            report_fname = build_report_filename(
                service_name=bundle.service_name or "IDMService",
                format_mode=bundle.format_mode,
            )
            st.download_button(
                label=f"📥 Download Excel ({report_fname})",
                data=excel_bytes,
                file_name=report_fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

        # Filters
        f1, f2, f3, f4 = st.columns([1, 1, 1, 2])
        with f1:
            f_status = st.selectbox("Result:", ["ALL", "FAIL", "SUCCESS"])
        with f2:
            f_scen = st.selectbox("Scenario:", ["ALL"] + sorted({r.scenario_type for r in results}))
        with f3:
            f_mut = st.selectbox("Mutation:", ["ALL"] + sorted({r.mutation_type for r in results}))
        with f4:
            f_search = st.text_input("Search Field / Test Case / Response:", "")

        filtered = [
            r
            for r in results
            if (f_status == "ALL" or r.result == f_status)
            and (f_scen == "ALL" or r.scenario_type == f_scen)
            and (f_mut == "ALL" or r.mutation_type == f_mut)
            and (
                not f_search.strip()
                or f_search.lower() in r.field_name.lower()
                or f_search.lower() in r.test_case.lower()
                or f_search.lower() in r.response_body.lower()
                or f_search.lower() in r.notes.lower()
            )
        ]

        res_df = pd.DataFrame(
            [
                {
                    "Case #": r.case_id,
                    "Location": r.location,
                    "Field Name": r.field_name,
                    "Scenario Type": "🟢 Positive" if r.scenario_type == "Positive" else "🔴 Negative",
                    "Test Case": r.test_case,
                    "Changes": r.mutation_diff,
                    "Exp HTTP": r.expected_http_status,
                    "Exp Code": r.expected_status_code,
                    "Act HTTP": format_http_status(r.actual_http_status),
                    "Act Code": r.actual_status_code or "-",
                    "Result": "✅ SUCCESS" if r.result == "SUCCESS" else "❌ FAIL",
                    "RequestId": r.request_id,
                    "Notes": r.notes,
                }
                for r in filtered
            ]
        )

        st.caption(f"Showing **{len(filtered)}** of {total_cnt} results. Click a row below to inspect its full Request & Response.")
        event = st.dataframe(
            res_df,
            use_container_width=True,
            hide_index=True,
            on_select="rerun",
            selection_mode="single-row",
            key="results_grid",
        )

        selected_result: ExecutionResult | None = None
        if filtered:
            sel_rows = event.selection.rows if event and hasattr(event, "selection") else []
            default_idx = sel_rows[0] if sel_rows else 0
            picked_idx = st.selectbox(
                "Inspect Case:",
                options=list(range(len(filtered))),
                index=min(default_idx, len(filtered) - 1),
                format_func=lambda i: f"#{filtered[i].case_id} [{filtered[i].result}] {filtered[i].test_case}",
            )
            selected_result = filtered[picked_idx]

        if selected_result is not None:
            st.divider()
            hdr_left, hdr_right = st.columns([3, 1])
            with hdr_left:
                badge = "✅ SUCCESS" if selected_result.result == "SUCCESS" else "❌ FAIL"
                st.subheader(f"{badge} — #{selected_result.case_id}: {selected_result.test_case}")
                if selected_result.mutation_diff:
                    st.code(f"Changes: {selected_result.mutation_diff}", language="text")
            with hdr_right:
                if st.button("🔄 Re-run This Case", use_container_width=True, disabled=job_running):
                    cases_map = {c.case_id: c for c in st.session_state.get("generated_cases", [])}
                    tc_obj = cases_map.get(selected_result.case_id)
                    if tc_obj:
                        single_res = execute_single_test(
                            tc_obj,
                            target_url=target_url,
                            http_method=http_method,
                            base_headers=effective_headers,
                            base_body=effective_body,
                            rules_by_path={r.path: r for r in bundle.input_rules},
                            all_input_rules=bundle.input_rules,
                            output_rules=bundle.output_rules,
                            format_mode=bundle.format_mode,
                            timeout_sec=int(timeout_sec),
                            ssl_verify=ssl_verify,
                            dry_run=dry_run_mode,
                            request_id_cfg=request_id_cfg,
                        )
                        st.session_state["results"] = [
                            single_res if r.case_id == single_res.case_id else r for r in results
                        ]
                        st.rerun()

            a1, a2, a3 = st.columns(3)
            a1.metric("HTTP Status", format_http_status(selected_result.actual_http_status), f"Expected: {selected_result.expected_http_status}", delta_color="off")
            a2.metric("Status Code", f"Actual: {selected_result.actual_status_code or '-'}", f"Expected: {selected_result.expected_status_code}", delta_color="off")
            a3.metric("RequestId", selected_result.request_id or "-", selected_result.notes, delta_color="off")

            req_col, resp_col = st.columns(2)
            with req_col:
                st.markdown("#### 📤 Sent Request")
                st.markdown(f"`{selected_result.request_method}` `{selected_result.request_url}`")
                with st.expander("Request Headers", expanded=False):
                    st.code(json.dumps(selected_result.request_headers, indent=2), language="json")
                req_fmt, req_lang = pretty_body(selected_result.request_body)
                st.code(req_fmt, language=req_lang)
                with st.expander("📋 Copy as cURL"):
                    st.code(selected_result.curl_command, language="bash")

            with resp_col:
                st.markdown("#### 📥 Actual Response")
                st.markdown(f"**{format_http_status(selected_result.actual_http_status)}**")
                with st.expander("Response Headers", expanded=False):
                    st.code(json.dumps(selected_result.response_headers, indent=2), language="json")
                resp_fmt, resp_lang = pretty_body(selected_result.response_body)
                st.code(resp_fmt, language=resp_lang)

            if selected_result.schema_checks:
                st.markdown("#### 🛡️ Response Schema Audit (vs IDM Output Rules)")
                sch_df = pd.DataFrame(
                    [
                        {
                            "Output Path": s.path,
                            "Field Name": s.field_name,
                            "M/O": s.mandatory,
                            "Status": s.status,
                            "Actual Value": s.actual_value,
                            "Note": s.note,
                        }
                        for s in selected_result.schema_checks
                    ]
                )
                st.dataframe(sch_df, use_container_width=True, hide_index=True)
