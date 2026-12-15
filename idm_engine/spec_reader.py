"""Standalone IDM Excel spec reader adapted from wmgen/spec.py & wmgen/model.py."""

from __future__ import annotations

import io
import json
import re
from pathlib import Path
from typing import Any, BinaryIO

import openpyxl

from .models import FieldRule, SpecBundle

GENERIC_BANDS = ("GENERIC ESB ORCHESTRATOR", "ESB GENERIC PARAMETER", "ESB PARAMETER")
GATEWAY_BANDS = ("GATEWAY TRANSLATOR LAYER",)
PROVIDER_BAND_HINT = "PROVIDER"

REQUEST = "input"
RESPONSE = "output"
ROW_SIDE = {
    "input": REQUEST,
    "output": RESPONSE,
    "request": REQUEST,
    "response": RESPONSE,
}

STANDARD_HEADERS_JSON = {
    "Content-Type": "application/json",
    "CIMB-APIKey": "",
    "Request-ID": "",
    "CIMB-Timestamp": "",
}


def _txt(cell: Any) -> str:
    if cell is None:
        return ""
    return " ".join(str(cell).replace("\xa0", " ").split())


def _clean_payload_str(val: Any) -> str:
    if not val:
        return ""
    s = str(val).replace("\xa0", " ").strip()
    if s.startswith('"') and s.endswith('"') and len(s) >= 2:
        inner = s[1:-1].replace('""', '"')
        if inner.lstrip().startswith(("{", "[", "<")):
            s = inner
    return s.strip()


def _norm(text: str) -> str:
    return re.sub(r"[^a-z0-9]", "", (text or "").lower())


def _row_values(ws: Any, row_idx: int) -> list[str]:
    rows = ws.iter_rows(min_row=row_idx, max_row=row_idx, values_only=True)
    return [_txt(c) for c in next(rows, ())]


def _scan_bands(ws: Any) -> dict[str, Any] | None:
    """Locate column bands in rows 1..10 of a worksheet."""
    for r in range(1, min(ws.max_row or 10, 10) + 1):
        vals = _row_values(ws, r)
        upper = [v.upper() for v in vals]
        gw = next((i for i, v in enumerate(upper) if any(b in v for b in GATEWAY_BANDS)), None)
        gen = next((i for i, v in enumerate(upper) if any(b in v for b in GENERIC_BANDS)), None)
        if gen is None and gw is None:
            continue
        start_after = max(x for x in (gw, gen) if x is not None)
        prov = next(
            (i for i, v in enumerate(upper) if i > start_after and PROVIDER_BAND_HINT in v and v.strip()),
            None,
        )
        return {
            "row": r,
            "gateway_col": gw,
            "gateway_label": vals[gw] if gw is not None else "",
            "generic_col": gen,
            "generic_label": vals[gen] if gen is not None else "",
            "provider_col": prov if prov is not None else len(vals),
            "provider_label": vals[prov] if prov is not None else "",
        }
    return None


def _locate_header_row(ws: Any, start_row: int, min_col: int) -> int | None:
    for r in range(start_row, min(ws.max_row or start_row + 8, start_row + 8) + 1):
        vals = _row_values(ws, r)
        band = [v.lower() for v in vals[min_col:]]
        if any(v == "field name" for v in band):
            return r
    return None


def _sheet_title(ws: Any, band_row: int, hdr_row: int, col: int) -> str:
    for r in range(band_row + 1, max(hdr_row, band_row + 1)):
        vals = _row_values(ws, r)
        if col < len(vals) and vals[col]:
            return vals[col]
    return ""


def _column_index(captions: list[str], base: int, *wanted: str) -> int | None:
    norm = [_norm(c) for c in captions]
    for w in wanted:
        key = _norm(w)
        for i, c in enumerate(norm):
            if c == key:
                return base + i
    return None


def _pick_sheet(wb: openpyxl.Workbook) -> tuple[str, list[str]]:
    """Pick the best spec sheet (Generic or API mapping) from the workbook."""
    named_generic = [s for s in wb.sheetnames if s.strip().lower().endswith("generic")]
    candidates: list[str] = []
    self_titled: list[str] = []

    for name in wb.sheetnames:
        ws = wb[name]
        info = _scan_bands(ws)
        if info is None:
            continue
        candidates.append(name)
        col = info["generic_col"] if info["generic_col"] is not None else info["gateway_col"]
        hdr_row = _locate_header_row(ws, info["row"], col or 0)
        if hdr_row is not None and col is not None:
            if _norm(_sheet_title(ws, info["row"], hdr_row, col)) == _norm(name):
                self_titled.append(name)

    if len(named_generic) == 1 and named_generic[0] in candidates:
        return named_generic[0], candidates
    if len(self_titled) == 1:
        return self_titled[0], candidates
    if candidates:
        return candidates[0], candidates
    if named_generic:
        return named_generic[0], named_generic
    return (wb.sheetnames[0] if wb.sheetnames else ""), wb.sheetnames


def parse_length_spec(length_raw: str) -> tuple[int | None, int | None]:
    """Parse length strings like '12', '5..12', '5-12', '12,2' -> (min_len, max_len)."""
    s = (length_raw or "").strip()
    if not s:
        return None, None
    m_range = re.match(r"^(\d+)\s*(?:\.\.|-|to)\s*(\d+)$", s, re.I)
    if m_range:
        return int(m_range.group(1)), int(m_range.group(2))
    m_dec = re.match(r"^(\d+)\s*,\s*(\d+)$", s)
    if m_dec:
        return None, int(m_dec.group(1))
    m_int = re.match(r"^(\d+)$", s)
    if m_int:
        return None, int(m_int.group(1))
    nums = re.findall(r"\d+", s)
    if nums:
        return None, int(nums[0])
    return None, None


def parse_definition_yaml(defn: str) -> dict[str, Any]:
    """Lightweight parser for OpenAPI YAML snippets in the Definitions column."""
    out: dict[str, Any] = {}
    if not defn:
        return out
    for raw_line in str(defn).splitlines():
        line = raw_line.strip()
        if not line or ":" not in line:
            continue
        key, _, val = line.partition(":")
        k = key.strip().lower()
        v = val.strip().strip("'\"")
        if k == "minlength" and v.isdigit():
            out["min_length"] = int(v)
        elif k == "maxlength" and v.isdigit():
            out["max_length"] = int(v)
        elif k == "pattern" and v:
            out["pattern"] = v
        elif k == "nullable":
            out["nullable"] = v.lower() == "true"
        elif k == "type" and v:
            out["type"] = v
    return out


def _infer_location(loc_cell: str, path: str, field_name: str) -> str:
    """Classify true HTTP Headers vs Body fields.

    In some CIMB workbooks (e.g. AccountSummaryCASA1.0), fields like $.system.bankId
    are marked Location='Header' in the sheet even though they live in the JSON body.
    """
    p = (path or "").strip()
    if p.startswith("$.") or p.startswith("/") or p.startswith("$["):
        return "Body"
    loc = (loc_cell or "").strip().lower()
    fn = (field_name or "").strip().lower()
    if loc == "header" or fn in ("request-id", "cimb-apikey", "cimb-timestamp", "content-type"):
        return "Header"
    if fn.startswith("cimb_") or fn.startswith("cimb-"):
        return "Header"
    return "Body"


def _read_lov_catalog(wb: openpyxl.Workbook) -> dict[str, list[str]]:
    sheet = next((s for s in wb.sheetnames if "lov" in s.lower()), None)
    if not sheet:
        return {}
    ws = wb[sheet]
    rows = [[_txt(c) for c in row] for row in ws.iter_rows(values_only=True)]
    if not rows:
        return {}
    caps = rows[0]
    i_id = _column_index(caps, 0, "EAI Lookup Id", "LOV ID", "Lookup Id")
    i_src = _column_index(caps, 0, "Source Look Up Code", "Source Lookup Code", "Code")
    if i_id is None or i_src is None:
        return {}
    catalog: dict[str, list[str]] = {}
    for row in rows[1:]:
        lid = row[i_id] if i_id < len(row) else ""
        code = row[i_src] if i_src < len(row) else ""
        if lid and code and code not in catalog.setdefault(lid, []):
            catalog[lid].append(code)
    return catalog


def _read_business_service(wb: openpyxl.Workbook, bundle: SpecBundle) -> None:
    name = next((s for s in wb.sheetnames if "business service" in s.lower()), None)
    if not name:
        return
    ws = wb[name]
    rows = [[_txt(c) for c in row] for row in ws.iter_rows(values_only=True)]
    if not rows:
        return
    hdr = next(
        (i for i, row in enumerate(rows) if any(_norm(c).startswith("interfaceid") for c in row)),
        0,
    )
    caps = rows[hdr]
    i_id = _column_index(caps, 0, "Interface Id", "Interface Id /API", "Interface Id / API") or 0
    i_svc = _column_index(caps, 0, "Service Name", "Business Service") or 1
    for row in rows[hdr + 1 :]:
        if i_id < len(row) and i_svc < len(row) and row[i_id] and row[i_svc]:
            bundle.interface_id = row[i_id]
            bundle.service_name = row[i_svc]
            break


def _read_sample_payloads(wb: openpyxl.Workbook, bundle: SpecBundle, prefer_gateway: bool) -> None:
    if "Sample Req Res Payload" in wb.sheetnames:
        ws = wb["Sample Req Res Payload"]
        headers = [_txt(ws.cell(1, c).value) for c in range(1, ws.max_column + 1)]
        row2 = [ws.cell(2, c).value for c in range(1, ws.max_column + 1)]
        col_map: dict[str, Any] = {}
        extra_service_name = ""
        for idx, h in enumerate(headers):
            if not h or idx >= len(row2):
                continue
            key = _norm(h)
            val = row2[idx]
            if key in col_map:
                # Some workbooks accidentally duplicate 'To Be Endpoints' header for the Service Name column
                if key in ("tobeendpoints", "tobeenpoints") and not extra_service_name:
                    v_txt = _txt(val)
                    if v_txt and not v_txt.startswith("/") and not v_txt.startswith("http"):
                        extra_service_name = v_txt
                continue
            col_map[key] = val

        to_be_ep = _txt(col_map.get("tobeendpoints") or col_map.get("tobeenpoints") or "")
        existing_ep = _txt(col_map.get("existingendpoints") or "")
        bundle.existing_endpoint = existing_ep
        if prefer_gateway:
            bundle.endpoint = existing_ep or to_be_ep
        else:
            bundle.endpoint = to_be_ep or existing_ep

        if not bundle.service_name:
            bundle.service_name = _txt(col_map.get("servicename") or "") or extra_service_name
        bundle.proc_code = _txt(col_map.get("procode") or col_map.get("proccode") or "")

        req_gen = _clean_payload_str(col_map.get("requestgenericspecpayload", ""))
        res_gen = _clean_payload_str(col_map.get("responsegenericspecpayload", ""))
        req_ext = _clean_payload_str(
            col_map.get("requestexistingpayload", "") or col_map.get("existingrequestpayload", "")
        )
        res_ext = _clean_payload_str(
            col_map.get("responseexistingpayload", "") or col_map.get("existingresponsepayload", "")
        )

        if prefer_gateway and req_ext:
            bundle.sample_request = req_ext
            bundle.sample_response = res_ext or res_gen
        else:
            bundle.sample_request = req_gen or req_ext
            bundle.sample_response = res_gen or res_ext

    elif "Sample Request Response" in wb.sheetnames:
        ws = wb["Sample Request Response"]
        req_lines: list[str] = []
        res_lines: list[str] = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if len(row) > 0 and row[0] is not None:
                req_lines.append(str(row[0]).replace("\xa0", " "))
            if len(row) > 2 and row[2] is not None:
                res_lines.append(str(row[2]).replace("\xa0", " "))
        if req_lines and not bundle.sample_request:
            bundle.sample_request = "\n".join(req_lines).strip()
        if res_lines and not bundle.sample_response:
            bundle.sample_response = "\n".join(res_lines).strip()

    if bundle.sample_request.lstrip().startswith("<"):
        bundle.format_mode = "XML"
        bundle.sample_headers = {"Content-Type": "application/xml"}
    else:
        bundle.format_mode = "JSON"
        bundle.sample_headers = dict(STANDARD_HEADERS_JSON)


def _sample_value_for_rule(rule: FieldRule, lov_catalog: dict[str, list[str]]) -> Any:
    if rule.example:
        ex = rule.example.strip()
        dt = rule.data_type.lower()
        if "int" in dt or "long" in dt:
            try:
                return int(ex)
            except ValueError:
                pass
        if "bool" in dt:
            return ex.lower() == "true"
        return ex

    if rule.lov_id and rule.lov_id in lov_catalog and lov_catalog[rule.lov_id]:
        return lov_catalog[rule.lov_id][0]

    dt = rule.data_type.lower()
    if "bool" in dt:
        return True
    if "integer" in dt or dt == "int":
        return 1
    if "number" in dt or "decimal" in dt or "float" in dt:
        return 100.0
    if "numeric" in dt:
        length = min(rule.max_length or 6, 12)
        return "1" * max(length, 1)
    if "date" in dt:
        return "2026-01-01"
    length = min(rule.max_length or 8, 12)
    return ("TEST_" + rule.field_name)[: max(length, 1)]


def synthesize_json_from_rules(
    rules: list[FieldRule],
    lov_catalog: dict[str, list[str]] | None = None,
    only_mandatory: bool = False,
) -> str:
    """Build a valid JSON payload from $.a.b[].c paths and Example/LOV metadata."""
    root: dict[str, Any] = {}
    catalog = lov_catalog or {}

    for rule in rules:
        if rule.side != REQUEST or rule.is_header:
            continue
        if only_mandatory and not rule.is_mandatory:
            continue
        p = (rule.path or "").strip()
        if not p.startswith("$"):
            continue
        raw_path = p[2:] if p.startswith("$.") else p[1:]
        segments = [seg.strip() for seg in raw_path.split(".") if seg.strip()]
        if not segments:
            continue

        cur: Any = root
        for i, seg in enumerate(segments):
            is_arr = seg.endswith("[]") or seg.endswith("[*]")
            key = seg[:-2] if seg.endswith("[]") else (seg[:-3] if seg.endswith("[*]") else seg)
            is_last = i == len(segments) - 1

            if is_last:
                val = _sample_value_for_rule(rule, catalog)
                if is_arr:
                    cur[key] = [val]
                else:
                    cur[key] = val
            else:
                if is_arr:
                    if key not in cur or not isinstance(cur[key], list) or not cur[key]:
                        cur[key] = [{}]
                    cur = cur[key][0]
                else:
                    if key not in cur or not isinstance(cur[key], dict):
                        cur[key] = {}
                    cur = cur[key]

    return json.dumps(root, indent=2)


def load_idm_workbook(
    file_source: str | Path | BinaryIO,
    sheet_name: str | None = None,
    band_choice: str = "AUTO",  # "AUTO" | "GENERIC" | "GATEWAY"
    source_name: str = "",
) -> SpecBundle:
    """Parse an IDM Excel workbook into a SpecBundle."""
    if isinstance(file_source, (str, Path)):
        p = Path(file_source)
        source_name = source_name or p.name
        wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
    else:
        if hasattr(file_source, "seek"):
            file_source.seek(0)
        raw_bytes = file_source.read()
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True, read_only=True)

    try:
        chosen_sheet, candidate_sheets = _pick_sheet(wb)
        target_sheet = sheet_name if (sheet_name and sheet_name in wb.sheetnames) else chosen_sheet

        bundle = SpecBundle(
            source_name=source_name,
            sheet_name=target_sheet,
            available_sheets=list(wb.sheetnames),
        )
        if not target_sheet:
            bundle.warnings.append("No worksheet found in workbook.")
            return bundle

        ws = wb[target_sheet]
        band_info = _scan_bands(ws)
        if band_info is None:
            bundle.warnings.append(
                f"Sheet {target_sheet!r} has no GENERIC/GATEWAY band headers in rows 1-10."
            )
            return bundle

        avail_bands: list[str] = []
        if band_info["gateway_col"] is not None:
            avail_bands.append("GATEWAY")
        if band_info["generic_col"] is not None:
            avail_bands.append("GENERIC")
        bundle.available_bands = avail_bands

        use_gateway = (
            band_choice == "GATEWAY" and band_info["gateway_col"] is not None
        ) or (
            band_choice == "AUTO" and band_info["gateway_col"] is not None
        )

        if use_gateway:
            band_col = band_info["gateway_col"]
            band_end = (
                band_info["generic_col"]
                if band_info["generic_col"] is not None
                else band_info["provider_col"]
            )
            bundle.band_used = band_info["gateway_label"] or "GATEWAY"
        else:
            band_col = band_info["generic_col"]
            band_end = band_info["provider_col"]
            bundle.band_used = band_info["generic_label"] or "GENERIC"

        hdr_row = _locate_header_row(ws, band_info["row"], band_col)
        if hdr_row is None:
            bundle.warnings.append(f"Could not find 'Field Name' header row in {target_sheet!r}.")
            return bundle

        captions = _row_values(ws, hdr_row)[band_col:band_end]
        cols = {
            "direction": _column_index(captions, band_col, "Direction", "Input / Output", "Input/Output"),
            "location": _column_index(captions, band_col, "Located", "Location"),
            "name": _column_index(captions, band_col, "Field Name"),
            "path": _column_index(captions, band_col, "Path", "JSON Path", "XML Path"),
            "data_type": _column_index(captions, band_col, "Data Type"),
            "length": _column_index(captions, band_col, "Length"),
            "required": _column_index(captions, band_col, "M/O", "M/N/O"),
            "lov_id": _column_index(captions, band_col, "LOV ID"),
            "description": _column_index(captions, band_col, "Description", "Remarks", "Remaks"),
            "example": _column_index(captions, band_col, "Example"),
            "definition": _column_index(captions, band_col, "Definition", "Definitions", "Defenition", "Defenitions"),
        }

        bundle.lov_catalog = _read_lov_catalog(wb)
        _read_business_service(wb, bundle)
        _read_sample_payloads(wb, bundle, prefer_gateway=use_gateway)

        def cell(vals: list[str], key: str) -> str:
            idx = cols.get(key)
            return vals[idx] if idx is not None and idx < len(vals) else ""

        side = REQUEST
        seen_keys: set[tuple[str, str, str]] = set()

        for row_vals_raw in ws.iter_rows(min_row=hdr_row + 1, values_only=True):
            vals = [_txt(c) for c in row_vals_raw]
            if not any(vals):
                continue

            dir_cell = cell(vals, "direction").lower()
            prefix_joined = " ".join(vals[: band_col + 1]).strip().lower()
            path_val = cell(vals, "path")
            name_val = cell(vals, "name")

            if not path_val and not name_val:
                if re.match(r"^response\b", dir_cell or prefix_joined):
                    side = RESPONSE
                elif re.match(r"^request\b", dir_cell or prefix_joined):
                    side = REQUEST
                continue

            if dir_cell in ROW_SIDE:
                side = ROW_SIDE[dir_cell]

            if not name_val:
                continue

            loc_val = _infer_location(cell(vals, "location"), path_val, name_val)
            dedup_key = (side, loc_val, path_val or name_val)
            if dedup_key in seen_keys:
                continue
            seen_keys.add(dedup_key)

            len_raw = cell(vals, "length")
            min_len, max_len = parse_length_spec(len_raw)
            defn_meta = parse_definition_yaml(cell(vals, "definition"))
            if "min_length" in defn_meta and min_len is None:
                min_len = defn_meta["min_length"]
            if "max_length" in defn_meta and max_len is None:
                max_len = defn_meta["max_length"]

            lid = cell(vals, "lov_id")
            rule = FieldRule(
                order=len(bundle.input_rules) + len(bundle.output_rules),
                side=side,
                location=loc_val,
                field_name=name_val,
                path=path_val or name_val,
                data_type=cell(vals, "data_type") or defn_meta.get("type", "String"),
                length=len_raw,
                min_length=min_len,
                max_length=max_len,
                mandatory=cell(vals, "required") or "O",
                lov_id=lid,
                lov_values=bundle.lov_catalog.get(lid, []),
                pattern=defn_meta.get("pattern", ""),
                nullable=defn_meta.get("nullable", False),
                example=cell(vals, "example"),
                description=cell(vals, "description"),
            )
            if side == REQUEST:
                bundle.input_rules.append(rule)
            else:
                bundle.output_rules.append(rule)

        # Auto-synthesize JSON if sample request is missing or invalid in JSON mode
        if bundle.format_mode == "JSON":
            valid_json = False
            if bundle.sample_request:
                try:
                    json.loads(bundle.sample_request)
                    valid_json = True
                except Exception:
                    valid_json = False
            if not valid_json and bundle.input_rules:
                bundle.sample_request = synthesize_json_from_rules(
                    bundle.input_rules, bundle.lov_catalog
                )
                bundle.warnings.append(
                    "Sample request JSON was missing/invalid in workbook; auto-synthesized from IDM Input paths."
                )

        return bundle
    finally:
        wb.close()
