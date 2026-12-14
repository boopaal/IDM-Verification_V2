from datetime import datetime, timedelta, timezone
import io
import json
import re
import xml.etree.ElementTree as ET
import openpyxl
import pandas as pd
import requests
import streamlit as st
import urllib3

WIB_TZ = timezone(timedelta(hours=7))


def get_cimb_timestamp():
  return datetime.now(WIB_TZ).strftime("%Y-%m-%dT%H:%M:%S+07:00")


st.set_page_config(page_title="IDM API Test Generator & Runner", layout="wide")
st.title("🧪 IDM API Test Case Generator, Executor & Validator")
st.markdown(
    "Generate *test case* untuk **seluruh Field/Parameter IDM**, mutasi"
    " *request*, *hit* URL *service* secara *real-time*, validasi"
    " *response*, lalu **download laporan Excel**."
)

# ==========================================
# ACUAN TEST CASE (Sudah difilter: tanpa No 1-8, 19, 21, 22, 30 & Abnormal)
# ==========================================
BUILTIN_TEST_CASES = [
    {
        "Test Case": "Header Invalid Validation",
        "Scenario Type": "Negative",
        "Format": "JSON",
        "Scope": "HEADER",
        "Expected HTTP Status": "401 Unauthorized",
        "Expected Status Code": "401",
        "Expected Status Description": (
            "Invalid client id or secret."
        ),
    },
    {
        "Test Case": "Request-ID Invalid Validation",
        "Scenario Type": "Negative",
        "Format": "JSON",
        "Scope": "HEADER",
        "Expected HTTP Status": "400 Bad Request",
        "Expected Status Code": "400",
        "Expected Status Description": (
            "API Specification validation failed. Request headers do not match"
            " with API headers."
        ),
    },
    {
        "Test Case": "Timestamp Invalid Format",
        "Scenario Type": "Negative",
        "Format": "JSON",
        "Scope": "HEADER",
        "Expected HTTP Status": "400 Bad Request",
        "Expected Status Code": "400",
        "Expected Status Description": (
            "API Specification validation failed. Request headers do not match"
            " with API headers. Header CIMB-Timestamp is missing or invalid in"
            " the request"
        ),
    },
    {
        "Test Case": "Timestamp Time Validation",
        "Scenario Type": "Negative",
        "Format": "JSON",
        "Scope": "HEADER",
        "Expected HTTP Status": "400 Bad Request",
        "Expected Status Code": "400",
        "Expected Status Description": "Invalid Time / Request Time:",
    },
    {
        "Test Case": "Invalid Content-Type",
        "Scenario Type": "Negative",
        "Format": "JSON",
        "Scope": "HEADER",
        "Expected HTTP Status": "400 Bad Request",
        "Expected Status Code": "400",
        "Expected Status Description": (
            "Request Content-type application/xml is invalid"
        ),
    },
    {
        "Test Case": "Invalid Content-Type",
        "Scenario Type": "Negative",
        "Format": "XML",
        "Scope": "HEADER",
        "Expected HTTP Status": "200 OK",
        "Expected Status Code": "-",
        "Expected Status Description": "API Specification validation failed",
    },
    {
        "Test Case": "Missing Mandatory Field",
        "Scenario Type": "Negative",
        "Format": "JSON",
        "Scope": "PER_FIELD_MANDATORY",
        "Expected HTTP Status": "400 Bad Request",
        "Expected Status Code": "400",
        "Expected Status Description": "has missing required properties",
    },
    {
        "Test Case": "Invalid Mandatory Field",
        "Scenario Type": "Negative",
        "Format": "JSON",
        "Scope": "PER_FIELD_MANDATORY",
        "Expected HTTP Status": "400 Bad Request",
        "Expected Status Code": "400",
        "Expected Status Description": (
            "does not match any allowed primitive type"
        ),
    },
    {
        "Test Case": "Minimum Length",
        "Scenario Type": "Negative",
        "Format": "JSON",
        "Scope": "PER_FIELD_ALL",
        "Expected HTTP Status": "400 Bad Request",
        "Expected Status Code": "400",
        "Expected Status Description": "is too short",
    },
    {
        "Test Case": "Maximum Length",
        "Scenario Type": "Negative",
        "Format": "JSON",
        "Scope": "PER_FIELD_ALL",
        "Expected HTTP Status": "400 Bad Request",
        "Expected Status Code": "400",
        "Expected Status Description": "is too long",
    },
    {
        "Test Case": "REGEX",
        "Scenario Type": "Negative",
        "Format": "JSON",
        "Scope": "PER_FIELD_ALL",
        "Expected HTTP Status": "400 Bad Request",
        "Expected Status Code": "400",
        "Expected Status Description": "does not match input string",
    },
    {
        "Test Case": "Error LOV mapping",
        "Scenario Type": "Negative",
        "Format": "JSON",
        "Scope": "PER_FIELD_LOV",
        "Expected HTTP Status": "400 Bad Request",
        "Expected Status Code": "2071",
        "Expected Status Description": "ESBLOVId=",
    },
    {
        "Test Case": (
            "Invalid Consumer ID or Business Service ID doesn't exist for the"
            " given Consumer ID"
        ),
        "Scenario Type": "Negative",
        "Format": "XML-Header",
        "Scope": "HEADER",
        "Expected HTTP Status": "200 OK",
        "Expected Status Code": "2002",
        "Expected Status Description": (
            "Invalid Consumer ID or Business Service ID doesn't exist"
        ),
    },
    {
        "Test Case": "Invalid Service ID",
        "Scenario Type": "Negative",
        "Format": "XML-Header",
        "Scope": "HEADER",
        "Expected HTTP Status": "200 OK",
        "Expected Status Code": "2003",
        "Expected Status Description": "error invalid Service Name",
    },
    {
        "Test Case": "Authentication failure for the user",
        "Scenario Type": "Negative",
        "Format": "XML-Header",
        "Scope": "HEADER",
        "Expected HTTP Status": "200 OK",
        "Expected Status Code": "2010",
        "Expected Status Description": "invalid username password",
    },
    {
        "Test Case": "Missing Mandatory Field",
        "Scenario Type": "Negative",
        "Format": "XML",
        "Scope": "PER_FIELD_MANDATORY",
        "Expected HTTP Status": "200 OK",
        "Expected Status Code": "2077",
        "Expected Status Description": "Insufficient mandatory fields",
    },
    {
        "Test Case": "Minimum Length",
        "Scenario Type": "Negative",
        "Format": "XML",
        "Scope": "PER_FIELD_ALL",
        "Expected HTTP Status": "200 OK",
        "Expected Status Code": "2077",
        "Expected Status Description": "Insufficient mandatory fields",
    },
    {
        "Test Case": "Maximum Length",
        "Scenario Type": "Negative",
        "Format": "XML",
        "Scope": "PER_FIELD_ALL",
        "Expected HTTP Status": "200 OK",
        "Expected Status Code": "2078",
        "Expected Status Description": "Insufficient format fields",
    },
    {
        "Test Case": "REGEX",
        "Scenario Type": "Negative",
        "Format": "XML",
        "Scope": "PER_FIELD_ALL",
        "Expected HTTP Status": "200 OK",
        "Expected Status Code": "2078",
        "Expected Status Description": "Insufficient format fields",
    },
    {
        "Test Case": "Error LOV Mapping",
        "Scenario Type": "Negative",
        "Format": "XML",
        "Scope": "PER_FIELD_LOV",
        "Expected HTTP Status": "200 OK",
        "Expected Status Code": "2071",
        "Expected Status Description": "ESBLOVId=",
    },
]


def clean_payload_str(val):
  if not val:
    return ""
  s = str(val).strip()
  if s.startswith('"') and s.endswith('"'):
    s = s[1:-1].replace('""', '"')
  return s


def infer_location(path_str, field_name):
  p = str(path_str or "").lower()
  f = str(field_name or "").lower()
  if "header" in p or f.startswith("cimb_") or f.startswith("cimb-"):
    return "Header"
  return "Body"


def load_idm_data(file_obj, mode="XML"):
  wb = openpyxl.load_workbook(file_obj, data_only=True)
  sample_info = {
      "endpoint": "",
      "headers": {},
      "sample_request": "",
      "sample_response": "",
  }

  if "Sample Req Res Payload" in wb.sheetnames:
    ws_s = wb["Sample Req Res Payload"]
    headers_row = [ws_s.cell(1, c).value for c in range(1, ws_s.max_column + 1)]
    row2 = [ws_s.cell(2, c).value for c in range(1, ws_s.max_column + 1)]
    col_map = {
        str(h).strip(): row2[idx]
        for idx, h in enumerate(headers_row)
        if h is not None and idx < len(row2)
    }

    sample_info["endpoint"] = str(
        col_map.get("To Be Enpoints")
        or col_map.get("To Be Endpoints")
        or col_map.get("Existing Endpoints")
        or ""
    ).strip()

    if mode == "XML":
      sample_info["sample_request"] = clean_payload_str(
          col_map.get("Existing Request Payload", "")
      )
      sample_info["sample_response"] = clean_payload_str(
          col_map.get("Existing Response Payload", "")
      )
      sample_info["headers"] = {
          "Content-Type": "application/xml",
      }
    else:
      req_val = col_map.get("Existing Request Payload", "")
      res_val = col_map.get("Existing Response Payload", "")
      sample_info["sample_request"] = clean_payload_str(req_val)
      sample_info["sample_response"] = clean_payload_str(res_val)
      sample_info["headers"] = {
          "Content-Type": "application/json",
          "CIMB-APIKey": "",
          "Request-ID": "",
          "CIMB-Timestamp": get_cimb_timestamp(),
      }

  ws_m = wb.worksheets[0]
  rules = []
  seen_fields = set()

  def add_rule(field_name, path, dtype, length, mand, lov_id):
    fname = field_name.strip()
    p_str = str(path).strip() if path else ""
    key = (fname, p_str)
    if fname and key not in seen_fields:
      seen_fields.add(key)
      rules.append({
          "field_order": len(rules),
          "location": infer_location(p_str, fname),
          "field_name": fname,
          "path": p_str,
          "data_type": str(dtype).strip() if dtype else "String",
          "length": str(length).strip() if length else "",
          "mandatory": str(mand).strip() if mand else "",
          "lov_id": str(lov_id).strip() if lov_id else "",
      })

  for r in range(4, ws_m.max_row + 1):
    vals = [
        ws_m.cell(r, c).value for c in range(1, min(ws_m.max_column + 1, 20))
    ]
    if not any(vals):
      continue

    if mode == "XML":
      direction = str(vals[0]).strip().lower() if vals[0] else ""
      if direction == "input" and vals[1]:
        add_rule(
            vals[1],
            vals[2],
            vals[3],
            vals[4],
            vals[5],
            vals[7] if len(vals) > 7 else "",
        )
    else:
      if (
          vals[0] in ("Input", "Output")
          and len(vals) > 15
          and vals[10] == "Input"
          and vals[11]
      ):
        add_rule(
            vals[11],
            vals[12],
            vals[13],
            vals[14],
            vals[15],
            vals[17] if len(vals) > 17 else "",
        )
      elif (
          len(vals) > 18 and str(vals[12]).strip().lower() == "input" and vals[14]
      ):
        add_rule(vals[14], vals[15], vals[16], vals[17], vals[18], "")

  return sample_info, pd.DataFrame(rules)


def location_priority(loc_val):
  """Header selalu paling atas (0), lalu Body (1), lainnya (2)."""
  s = str(loc_val or "").strip().lower()
  if s == "header":
    return 0
  if s == "body":
    return 1
  return 2


def sort_by_location_and_idm_order(df):
  if df.empty:
    return df
  out = df.copy()
  out["_loc_prio"] = out["Location"].apply(location_priority)
  out["_order_num"] = pd.to_numeric(
      out.get("_field_order", 999999), errors="coerce"
  ).fillna(999999)
  out = out.sort_values(
      by=["_loc_prio", "_order_num", "Field Name", "Test Case"],
      kind="mergesort",
  ).reset_index(drop=True)
  return out.drop(columns=["_loc_prio", "_order_num"], errors="ignore")


def expand_test_cases_for_fields(mode, rules_df, selected_case_names=None):
  """Membuat test case untuk setiap field/parameter sesuai case acuan."""
  if mode == "JSON":
    base_cases = [
        c for c in BUILTIN_TEST_CASES if "JSON" in c["Format"].upper()
    ]
  else:
    base_cases = [
        c for c in BUILTIN_TEST_CASES if "XML" in c["Format"].upper()
    ]

  if selected_case_names:
    base_cases = [
        c for c in base_cases if c["Test Case"] in selected_case_names
    ]

  expanded = []
  for c in base_cases:
    scope = c["Scope"]
    if scope == "HEADER" or rules_df.empty:
      tc_lower = c["Test Case"].lower()
      if "request-id" in tc_lower:
        hdr_field = "Request-ID"
      elif "timestamp" in tc_lower:
        hdr_field = "CIMB-Timestamp"
      elif "content-type" in tc_lower:
        hdr_field = "Content-Type"
      elif "header invalid" in tc_lower:
        hdr_field = "CIMB-APIKey"
      else:
        hdr_field = "Header"

      expanded.append({
          "Location": "Header",
          "Field Name": hdr_field,
          "_field_order": -1,
          "Test Case": c["Test Case"],
          "Target Field": hdr_field,
          "Mutation Type": "header_protocol",
          "Scenario Type": c["Scenario Type"],
          "Format": c["Format"],
          "Expected HTTP Status": c["Expected HTTP Status"],
          "Expected Status Code": c["Expected Status Code"],
          "Expected Status Description": c["Expected Status Description"],
      })
    elif scope == "PER_FIELD_MANDATORY":
      mand_df = rules_df[
          rules_df["mandatory"].astype(str).str.upper().str.startswith("M")
      ]
      target_df = mand_df if not mand_df.empty else rules_df
      mut_mode = (
          "missing" if "missing" in c["Test Case"].lower() else "invalid_type"
      )
      for _, frow in target_df.iterrows():
        fname = frow["field_name"]
        expanded.append({
            "Location": frow.get("location", "Body"),
            "Field Name": fname,
            "_field_order": int(frow["field_order"]),
            "Test Case": f"{c['Test Case']} - {fname}",
            "Target Field": fname,
            "Mutation Type": mut_mode,
            "Scenario Type": c["Scenario Type"],
            "Format": c["Format"],
            "Expected HTTP Status": c["Expected HTTP Status"],
            "Expected Status Code": c["Expected Status Code"],
            "Expected Status Description": c["Expected Status Description"],
        })
    elif scope == "PER_FIELD_ALL":
      tc_lower = c["Test Case"].lower()
      if "minimum" in tc_lower:
        mut_mode = "min_len"
      elif "maximum" in tc_lower:
        mut_mode = "max_len"
      else:
        mut_mode = "regex"

      for _, frow in rules_df.iterrows():
        fname = frow["field_name"]
        expanded.append({
            "Location": frow.get("location", "Body"),
            "Field Name": fname,
            "_field_order": int(frow["field_order"]),
            "Test Case": f"{c['Test Case']} - {fname}",
            "Target Field": fname,
            "Mutation Type": mut_mode,
            "Scenario Type": c["Scenario Type"],
            "Format": c["Format"],
            "Expected HTTP Status": c["Expected HTTP Status"],
            "Expected Status Code": c["Expected Status Code"],
            "Expected Status Description": c["Expected Status Description"],
        })
    elif scope == "PER_FIELD_LOV":
      lov_df = rules_df[
          rules_df["lov_id"]
          .astype(str)
          .str.strip()
          .isin(["", "nan", "None"])
          == False
      ]
      for _, frow in lov_df.iterrows():
        fname = frow["field_name"]
        expanded.append({
            "Location": frow.get("location", "Body"),
            "Field Name": fname,
            "_field_order": int(frow["field_order"]),
            "Test Case": f"{c['Test Case']} - {fname}",
            "Target Field": fname,
            "Mutation Type": "lov",
            "Scenario Type": c["Scenario Type"],
            "Format": c["Format"],
            "Expected HTTP Status": c["Expected HTTP Status"],
            "Expected Status Code": c["Expected Status Code"],
            "Expected Status Description": c["Expected Status Description"],
        })

  return sort_by_location_and_idm_order(pd.DataFrame(expanded))


def mutate_json_nested(obj, target_key, mode="missing"):
  """Mutasi JSON tanpa karakter '/' atau '\n'."""
  if isinstance(obj, dict):
    new_d = {}
    for k, v in obj.items():
      if k == target_key:
        if mode == "missing":
          continue
        elif mode == "invalid_type":
          new_d[k] = 123456 if isinstance(v, str) else "INVALIDTYPE"
        elif mode == "min_len":
          new_d[k] = "" if isinstance(v, str) else 0
        elif mode == "max_len":
          new_d[k] = "X" * 250
        elif mode == "regex":
          new_d[k] = "ABCINVALID123"
        elif mode == "lov":
          new_d[k] = "INVALIDLOV999"
      else:
        new_d[k] = mutate_json_nested(v, target_key, mode)
    return new_d
  elif isinstance(obj, list):
    return [mutate_json_nested(elem, target_key, mode) for elem in obj]
  return obj


def mutate_xml_element(xml_str, tag_name, mode="missing", new_text=None):
  try:
    namespaces = dict([
        node
        for _, node in ET.iterparse(io.StringIO(xml_str), events=["start-ns"])
    ])
    for prefix, uri in namespaces.items():
      ET.register_namespace(prefix, uri)

    root = ET.fromstring(xml_str)
    for elem in root.iter():
      local_name = elem.tag.split("}")[-1]
      if local_name == tag_name:
        if new_text is not None:
          elem.text = new_text
        elif mode == "missing":
          parent = next((p for p in root.iter() if elem in list(p)), None)
          if parent is not None:
            parent.remove(elem)
        elif mode == "min_len":
          elem.text = "A"
        elif mode == "max_len":
          elem.text = "X" * 200
        elif mode == "regex":
          elem.text = "INVALID_REGEX_@#$"
        elif mode == "lov":
          elem.text = "INVALID_LOV_999"
    return ET.tostring(root, encoding="unicode")
  except Exception:
    return xml_str


def build_mutated_request(tc_row, base_headers, base_body, mode="XML"):
  headers = dict(base_headers)
  body = base_body
  tc_title = str(tc_row["Test Case"]).lower()
  target_field = str(tc_row["Target Field"])
  mut_type = str(tc_row["Mutation Type"])

  if mode == "JSON":
    if "CIMB-Timestamp" in headers:
      headers["CIMB-Timestamp"] = get_cimb_timestamp()

    raw_clean = base_body.strip() if base_body else "{}"
    try:
      body_obj = json.loads(raw_clean)
    except Exception:
      body_obj = {}

    if mut_type == "header_protocol":
      if "request-id" in tc_title:
        headers["Request-ID"] = ""
      elif "header invalid" in tc_title:
        headers.pop("CIMB-APIKey", None)
      elif "timestamp invalid format" in tc_title:
        headers["CIMB-Timestamp"] = "INVALID-TIMESTAMP-FORMAT"
      elif "timestamp time validation" in tc_title:
        headers["CIMB-Timestamp"] = "2020-01-01T00:00:00+07:00"
      elif "invalid content-type" in tc_title:
        headers["Content-Type"] = "application/xml"
      body = raw_clean
    else:
      mutated_obj = mutate_json_nested(body_obj, target_field, mut_type)
      body = json.dumps(mutated_obj)
  else:
    if mut_type == "header_protocol":
      if "invalid content-type" in tc_title:
        headers["Content-Type"] = "application/json"
      elif "consumer id" in tc_title:
        body = mutate_xml_element(
            body, "CIMB_ConsumerId", new_text="INVALID_CONSUMER_999"
        )
      elif "service id" in tc_title:
        body = mutate_xml_element(
            body, "CIMB_ServiceName", new_text="INVALID_SERVICE_NAME"
        )
      elif "authentication" in tc_title:
        body = mutate_xml_element(
            body, "CIMB_ConsumerPasswd", new_text="WRONG_PASSWORD_123"
        )
    else:
      body = mutate_xml_element(body, target_field, mode=mut_type)

  return headers, body


def evaluate_response(tc_row, actual_http_status, actual_body_str):
  exp_http = str(tc_row["Expected HTTP Status"]).strip()
  exp_code = str(tc_row["Expected Status Code"]).strip()
  exp_desc = str(tc_row["Expected Status Description"]).strip()

  http_ok = True
  if exp_http:
    http_ok = str(actual_http_status) == exp_http.split()[0]

  code_ok = True
  if exp_code and exp_code != "-":
    code_ok = exp_code in actual_body_str

  desc_ok = True
  if exp_desc and exp_desc != "-":
    key_phrase = re.split(r"\[\(|\(", exp_desc)[0].strip()
    if key_phrase:
      desc_ok = key_phrase.lower() in actual_body_str.lower()

  passed = http_ok and code_ok and desc_ok
  notes = []
  if not http_ok:
    notes.append(
        f"HTTP mismatch (Actual: {actual_http_status}, Expected: {exp_http})"
    )
  if not code_ok:
    notes.append(f"StatusCode '{exp_code}' tidak ditemukan")
  if not desc_ok:
    notes.append(f"StatusDesc '{exp_desc}' tidak sesuai")

  return (
      ("SUCCESS" if passed else "FAIL"),
      ("; ".join(notes) if notes else "Sesuai Expected Response"),
  )


def build_excel_report(summary_df, detail_df):
  out = io.BytesIO()
  with pd.ExcelWriter(out, engine="openpyxl") as writer:
    summary_df.to_excel(writer, index=False, sheet_name="Summary")
    detail_df.to_excel(writer, index=False, sheet_name="Test_Execution_Result")
  return out.getvalue()


# ==========================================
# SIDEBAR: 1. UPLOAD IDM & 2. TARGET URL
# ==========================================
with st.sidebar:
  st.header("1. Upload File Excel IDM")
  idm_file = st.file_uploader("Upload Excel IDM (.xlsx)", type=["xlsx"])

  st.divider()
  st.header("2. Pengaturan Endpoint & SSL")
  api_mode = st.radio("Format Service IDM:", ["XML", "JSON"])
  target_url = st.text_input(
      "Target Service URL:",
      value="http://localhost:8080/api/service",
  )
  http_method = st.selectbox("HTTP Method:", ["POST", "GET", "PUT"])
  timeout_sec = st.number_input(
      "Timeout (detik):", min_value=1, max_value=120, value=15
  )
  disable_ssl_verify = st.checkbox(
      "Disable SSL Verification (Self-Signed / DEV)", value=True
  )
  ca_bundle_path = st.text_input(
      "Custom CA Bundle Path (.pem / .crt) [Opsional]:", value=""
  )
  dry_run_mode = st.checkbox(
      "Simulasi Lokal (Dry-Run jika URL belum aktif)", value=False
  )

if idm_file is not None:
  sample_info, rules_df = load_idm_data(idm_file, mode=api_mode)

  available_case_names = sorted({
      c["Test Case"]
      for c in BUILTIN_TEST_CASES
      if (api_mode in c["Format"].upper())
  })
  selected_cases = st.multiselect(
      "Pilih Jenis Case yang Di-generate per Field:",
      options=available_case_names,
      default=available_case_names,
  )

  tc_df = expand_test_cases_for_fields(
      api_mode, rules_df, selected_case_names=selected_cases
  )

  st.info(
      f"Endpoint IDM: `{sample_info['endpoint'] or '-'}` | Jumlah Field"
      f" Input: **{len(rules_df)}** | Total Generated Test Case:"
      f" **{len(tc_df)}**"
  )

  cimb_apikey_val = ""
  request_id_val = ""
  cimb_timestamp_val = get_cimb_timestamp()

  if api_mode == "JSON":
    st.subheader(
        "🔑 JSON Request Headers (`CIMB-APIKey`, `Request-ID` & `CIMB-Timestamp`)"
    )
    h_col1, h_col2, h_col3 = st.columns(3)
    with h_col1:
      cimb_apikey_val = st.text_input(
          "CIMB-APIKey (Diisi Manual):",
          value=st.session_state.get("cimb_apikey_input", ""),
          key="cimb_apikey_input",
          placeholder="Masukkan CIMB-APIKey...",
      )
    with h_col2:
      request_id_val = st.text_input(
          "Request-ID (Manual / Custom):",
          value=st.session_state.get("request_id_input", ""),
          key="request_id_input",
          placeholder="Masukkan Request-ID custom...",
      )
    with h_col3:
      cimb_timestamp_val = get_cimb_timestamp()
      st.text_input(
          "CIMB-Timestamp (Real-time per Test Script):",
          value=cimb_timestamp_val,
          disabled=True,
          help=(
              "Otomatis diisi timestamp ISO 8601 (YYYY-MM-DDTHH:mm:ss+07:00)"
              " real-time saat masing-masing test script dieksekusi."
          ),
      )

  initial_headers = dict(sample_info["headers"])
  if api_mode == "JSON":
    initial_headers["Content-Type"] = "application/json"
    initial_headers["CIMB-APIKey"] = cimb_apikey_val
    initial_headers["Request-ID"] = request_id_val
    initial_headers["CIMB-Timestamp"] = get_cimb_timestamp()

  col_left, col_right = st.columns(2)
  with col_left:
    base_headers_input = st.text_area(
        "Base Request Headers (JSON):",
        value=json.dumps(initial_headers, indent=2),
        height=130,
    )
  with col_right:
    base_body_input = st.text_area(
        f"Base Sample Request Payload ({api_mode}):",
        value=sample_info["sample_request"],
        height=130,
    )

  preview_tc_df = tc_df.drop(columns=["_field_order"], errors="ignore").copy()
  preview_tc_df.insert(0, "No", range(1, len(preview_tc_df) + 1))
  cols_preview = [
      "No",
      "Location",
      "Field Name",
      "Test Case",
      "Scenario Type",
      "Format",
      "Expected HTTP Status",
      "Expected Status Code",
      "Expected Status Description",
  ]
  st.subheader(f"Daftar Generated Test Cases ({len(preview_tc_df)} Cases)")
  st.dataframe(
      preview_tc_df[cols_preview], use_container_width=True, hide_index=True
  )

  if st.button("🚀 Generate & Jalankan Semua Test Case", type="primary"):
    try:
      base_hdrs = json.loads(base_headers_input)
    except Exception as e:
      st.error(f"Base Request Headers bukan JSON valid: {e}")
      st.stop()

    if api_mode == "JSON":
      base_hdrs["CIMB-APIKey"] = cimb_apikey_val
      base_hdrs["Request-ID"] = request_id_val
      base_hdrs["CIMB-Timestamp"] = get_cimb_timestamp()

    if ca_bundle_path.strip():
      ssl_verify = ca_bundle_path.strip()
    else:
      ssl_verify = not disable_ssl_verify

    if not ssl_verify:
      urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

    execution_rows = []
    progress = st.progress(0)
    total_steps = max(len(tc_df), 1)

    for idx, (_, tc_row) in enumerate(tc_df.iterrows(), start=1):
      mut_hdrs, mut_body = build_mutated_request(
          tc_row, base_hdrs, base_body_input, mode=api_mode
      )

      actual_req_str = json.dumps(
          {
              "url": target_url,
              "method": http_method,
              "headers": mut_hdrs,
              "body": mut_body,
          },
          indent=2,
      )

      if not dry_run_mode:
        try:
          resp = requests.request(
              method=http_method,
              url=target_url,
              headers=mut_hdrs,
              data=mut_body.encode("utf-8"),
              timeout=timeout_sec,
              verify=ssl_verify,
          )
          actual_http = resp.status_code
          actual_res_str = f"HTTP {resp.status_code}\n{resp.text}"
        except Exception as req_err:
          actual_http = 0
          actual_res_str = f"Request Error: {req_err}"
      else:
        exp_h = str(tc_row["Expected HTTP Status"]).split()[0]
        actual_http = int(exp_h) if exp_h.isdigit() else 200
        actual_res_str = json.dumps(
            {
                "httpStatus": actual_http,
                "statusCode": tc_row["Expected Status Code"],
                "statusDescription": tc_row["Expected Status Description"],
            },
            indent=2,
        )

      status_label, note = evaluate_response(
          tc_row, actual_http, actual_res_str
      )
      expected_str = (
          f"HTTP: {tc_row['Expected HTTP Status']} | "
          f"Code: {tc_row['Expected Status Code']} | "
          f"Desc: {tc_row['Expected Status Description']}"
      )

      execution_rows.append({
          "_field_order": int(tc_row["_field_order"]),
          "Location": tc_row["Location"],
          "Field Name": tc_row["Field Name"],
          "Test Case": tc_row["Test Case"],
          "Expected Response": expected_str,
          "Actual Request": actual_req_str,
          "Actual Response": actual_res_str,
          "Result": status_label,
          "Notes": note,
      })
      progress.progress(idx / total_steps)

    detail_df = sort_by_location_and_idm_order(pd.DataFrame(execution_rows))
    if not detail_df.empty:
      detail_df.insert(0, "No", range(1, len(detail_df) + 1))

    total_tc = len(detail_df)
    total_success = int((detail_df["Result"] == "SUCCESS").sum())
    total_fail = int((detail_df["Result"] == "FAIL").sum())

    summary_df = pd.DataFrame([{
        "Total TestCase": total_tc,
        "Success": total_success,
        "Fail": total_fail,
    }])

    export_detail_df = detail_df[[
        "No",
        "Location",
        "Field Name",
        "Test Case",
        "Expected Response",
        "Actual Request",
        "Actual Response",
        "Result",
        "Notes",
    ]]

    st.divider()
    st.subheader("📈 Ringkasan Hasil Validasi")
    c1, c2, c3 = st.columns(3)
    c1.metric("Total TestCase", total_tc)
    c2.metric("Success", total_success)
    c3.metric("Fail", total_fail)

    st.dataframe(summary_df, use_container_width=True, hide_index=True)

    st.subheader("📋 Detail Hasil Eksekusi (Header -> Body, Urut IDM)")
    st.dataframe(export_detail_df, use_container_width=True, hide_index=True)

    excel_bytes = build_excel_report(summary_df, export_detail_df)
    st.download_button(
        label="📥 Download Hasil Validasi (.xlsx)",
        data=excel_bytes,
        file_name=f"API_Test_Validation_Report_{api_mode}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
  st.warning(
      "Silakan upload **File Excel IDM** pada panel kiri (**1. Upload File"
      " Excel IDM**) untuk memulai."
  )