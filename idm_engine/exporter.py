"""Styled multi-sheet Excel report builder using openpyxl."""

from __future__ import annotations

import io
import json

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from .models import ExecutionResult


def build_excel_report(results: list[ExecutionResult]) -> bytes:
    """Build a styled .xlsx report with Summary, Test_Execution_Result, and Response_Schema_Audit."""
    wb = openpyxl.Workbook()

    hdr_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    hdr_font = Font(color="FFFFFF", bold=True)
    pass_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    pass_font = Font(color="276749", bold=True)
    fail_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    fail_font = Font(color="9B2C2C", bold=True)
    wrap_top = Alignment(vertical="top", wrap_text=True)

    # 1. Summary Sheet
    ws_sum = wb.active
    ws_sum.title = "Summary"
    total = len(results)
    passed = sum(1 for r in results if r.result == "SUCCESS")
    failed = total - passed
    avg_ms = round(sum(r.latency_ms for r in results) / total, 1) if total else 0.0
    pass_rate = f"{(passed / total * 100):.1f}%" if total else "0.0%"

    sum_headers = ["Total TestCase", "Success", "Fail", "Pass Rate", "Avg Latency (ms)"]
    ws_sum.append(sum_headers)
    ws_sum.append([total, passed, failed, pass_rate, avg_ms])
    for col_idx in range(1, len(sum_headers) + 1):
        c = ws_sum.cell(1, col_idx)
        c.fill = hdr_fill
        c.font = hdr_font
        ws_sum.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = 20

    # 2. Test_Execution_Result Sheet
    ws_det = wb.create_sheet("Test_Execution_Result")
    det_headers = [
        "No",
        "Location",
        "Field Name",
        "Target Path",
        "Scenario Type",
        "Test Case",
        "Mutation Diff",
        "Expected HTTP",
        "Expected Code",
        "Expected Desc",
        "Actual HTTP",
        "Actual Code",
        "Latency (ms)",
        "Result",
        "Notes",
        "Actual Request",
        "Actual Response",
    ]
    ws_det.append(det_headers)
    for col_idx in range(1, len(det_headers) + 1):
        c = ws_det.cell(1, col_idx)
        c.fill = hdr_fill
        c.font = hdr_font

    for idx, r in enumerate(results, start=1):
        req_dump = json.dumps(
            {
                "url": r.request_url,
                "method": r.request_method,
                "headers": r.request_headers,
                "body": r.request_body,
            },
            indent=2,
        )
        row_vals = [
            idx,
            r.location,
            r.field_name,
            r.target_path,
            r.scenario_type,
            r.test_case,
            r.mutation_diff,
            r.expected_http_status,
            r.expected_status_code,
            r.expected_status_desc,
            r.actual_http_status,
            r.actual_status_code,
            r.latency_ms,
            r.result,
            r.notes,
            req_dump[:32000],
            r.response_body[:32000],
        ]
        ws_det.append(row_vals)
        row_num = idx + 1
        res_cell = ws_det.cell(row_num, 14)
        if r.result == "SUCCESS":
            res_cell.fill = pass_fill
            res_cell.font = pass_font
        else:
            res_cell.fill = fail_fill
            res_cell.font = fail_font
        for col_idx in (15, 16, 17):
            ws_det.cell(row_num, col_idx).alignment = wrap_top

    widths = [6, 10, 22, 32, 12, 34, 34, 18, 14, 30, 12, 14, 13, 12, 34, 48, 48]
    for col_idx, w in enumerate(widths, start=1):
        ws_det.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = w
    ws_det.freeze_panes = "A2"

    # 3. Response_Schema_Audit Sheet
    schema_rows = []
    for r in results:
        for chk in r.schema_checks:
            schema_rows.append((r.case_id, r.test_case, chk))
    if schema_rows:
        ws_sch = wb.create_sheet("Response_Schema_Audit")
        sch_headers = ["Case ID", "Test Case", "Output Path", "Field Name", "M/O", "Status", "Actual Value", "Note"]
        ws_sch.append(sch_headers)
        for col_idx in range(1, len(sch_headers) + 1):
            c = ws_sch.cell(1, col_idx)
            c.fill = hdr_fill
            c.font = hdr_font
        for cid, tname, chk in schema_rows:
            ws_sch.append([cid, tname, chk.path, chk.field_name, chk.mandatory, chk.status, chk.actual_value, chk.note])
        for col_idx, w in enumerate([10, 34, 34, 22, 8, 20, 28, 36], start=1):
            ws_sch.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = w

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
