"""Styled multi-sheet Excel report builder with grouped Expected/Actual headers."""

from __future__ import annotations

from datetime import datetime, timedelta, timezone
import io
import json
import re

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .models import ExecutionResult

WIB_TZ = timezone(timedelta(hours=7))


def build_report_filename(
    service_name: str = "IDMService",
    format_mode: str = "JSON",
    now: datetime | None = None,
) -> str:
    """Return <ServiceName>_<YYYYMMDD>_<HHMMSS>_<FORMAT>.xlsx."""
    dt = now or datetime.now(WIB_TZ)
    safe_svc = re.sub(r"[^A-Za-z0-9._-]+", "_", (service_name or "IDMService").strip()).strip("_") or "IDMService"
    fmt = (format_mode or "JSON").strip().upper()
    return f"{safe_svc}_{dt.strftime('%Y%m%d')}_{dt.strftime('%H%M%S')}_{fmt}.xlsx"


def build_excel_report(
    results: list[ExecutionResult],
    service_name: str = "IDMService",
    format_mode: str = "JSON",
    target_url: str = "",
    now: datetime | None = None,
) -> bytes:
    """Build a styled .xlsx report with Summary, Test_Execution_Result (grouped headers), and Response_Schema_Audit."""
    dt = now or datetime.now(WIB_TZ)
    date_str = dt.strftime("%Y%m%d")
    time_str = dt.strftime("%H:%M:%S")
    fmt = (format_mode or "JSON").strip().upper()
    svc = (service_name or "IDMService").strip()
    url_display = target_url or (results[0].request_url if results else "-")

    wb = openpyxl.Workbook()

    title_font = Font(size=13, bold=True, color="1F4E78")
    subtitle_font = Font(size=10, italic=True, color="4A5568")
    hdr_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    exp_fill = PatternFill(start_color="2B6CB0", end_color="2B6CB0", fill_type="solid")
    act_fill = PatternFill(start_color="2C7A7B", end_color="2C7A7B", fill_type="solid")
    hdr_font = Font(color="FFFFFF", bold=True)
    pass_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    pass_font = Font(color="276749", bold=True)
    fail_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    fail_font = Font(color="9B2C2C", bold=True)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    wrap_top = Alignment(vertical="top", wrap_text=True)
    thin = Side(style="thin", color="CBD5E0")
    hdr_border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # ----------------------------------------------------------------------- #
    # 1. Summary Sheet
    # ----------------------------------------------------------------------- #
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum.merge_cells("A1:E1")
    ws_sum["A1"] = f"IDM Verification Report — {svc} ({fmt})"
    ws_sum["A1"].font = title_font
    ws_sum.merge_cells("A2:E2")
    ws_sum["A2"] = f"Date: {date_str} | Time: {time_str} WIB | Format: {fmt} | Target: {url_display}"
    ws_sum["A2"].font = subtitle_font

    total = len(results)
    passed = sum(1 for r in results if r.result == "SUCCESS")
    failed = total - passed
    avg_ms = round(sum(r.latency_ms for r in results) / total, 1) if total else 0.0
    pass_rate = f"{(passed / total * 100):.1f}%" if total else "0.0%"

    sum_headers = ["Total TestCase", "Success", "Fail", "Pass Rate", "Avg Latency (ms)"]
    for col_idx, text in enumerate(sum_headers, start=1):
        c = ws_sum.cell(4, col_idx, text)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = center
        c.border = hdr_border
        ws_sum.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = 20
    for col_idx, val in enumerate([total, passed, failed, pass_rate, avg_ms], start=1):
        c = ws_sum.cell(5, col_idx, val)
        c.alignment = center

    # ----------------------------------------------------------------------- #
    # 2. Test_Execution_Result Sheet (2-row grouped headers)
    # ----------------------------------------------------------------------- #
    ws_det = wb.create_sheet("Test_Execution_Result")
    ws_det.merge_cells("A1:R1")
    ws_det["A1"] = f"IDM Verification Execution Result — {svc} ({fmt})"
    ws_det["A1"].font = title_font
    ws_det.merge_cells("A2:R2")
    ws_det["A2"] = f"Date: {date_str} | Time: {time_str} WIB | Format: {fmt} | Target: {url_display}"
    ws_det["A2"].font = subtitle_font

    # Row 4: Group headers & vertically merged single columns
    left_cols = ["No", "Location", "Field Name", "Target Path", "Scenario Type", "Test Case", "Changes"]
    for col_idx, label in enumerate(left_cols, start=1):
        ws_det.merge_cells(start_row=4, start_column=col_idx, end_row=5, end_column=col_idx)
        c = ws_det.cell(4, col_idx, label)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = center
        c.border = hdr_border
        ws_det.cell(5, col_idx).border = hdr_border

    # Expected group: cols 8..10 (H..J)
    ws_det.merge_cells(start_row=4, start_column=8, end_row=4, end_column=10)
    c_exp = ws_det.cell(4, 8, "Expected")
    c_exp.fill = exp_fill
    c_exp.font = hdr_font
    c_exp.alignment = center
    for ci in range(8, 11):
        ws_det.cell(4, ci).fill = exp_fill
        ws_det.cell(4, ci).border = hdr_border
    for offset, sub in enumerate(["HTTP", "Code", "Desc"]):
        c = ws_det.cell(5, 8 + offset, sub)
        c.fill = exp_fill
        c.font = hdr_font
        c.alignment = center
        c.border = hdr_border

    # Actual group: cols 11..16 (K..P)
    ws_det.merge_cells(start_row=4, start_column=11, end_row=4, end_column=16)
    c_act = ws_det.cell(4, 11, "Actual")
    c_act.fill = act_fill
    c_act.font = hdr_font
    c_act.alignment = center
    for ci in range(11, 17):
        ws_det.cell(4, ci).fill = act_fill
        ws_det.cell(4, ci).border = hdr_border
    for offset, sub in enumerate(["HTTP", "Code", "Desc", "Latency (ms)", "Request", "Response"]):
        c = ws_det.cell(5, 11 + offset, sub)
        c.fill = act_fill
        c.font = hdr_font
        c.alignment = center
        c.border = hdr_border

    # Rightmost columns: Result (17 / Q) & Notes (18 / R)
    for offset, label in enumerate(["Result", "Notes"]):
        col_idx = 17 + offset
        ws_det.merge_cells(start_row=4, start_column=col_idx, end_row=5, end_column=col_idx)
        c = ws_det.cell(4, col_idx, label)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = center
        c.border = hdr_border
        ws_det.cell(5, col_idx).border = hdr_border

    ws_det.row_dimensions[4].height = 22
    ws_det.row_dimensions[5].height = 20

    # Data rows starting at row 6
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
            r.actual_status_desc,
            r.latency_ms,
            req_dump[:32000],
            r.response_body[:32000],
            r.result,
            r.notes,
        ]
        row_num = 5 + idx
        for col_idx, val in enumerate(row_vals, start=1):
            ws_det.cell(row_num, col_idx, val)

        res_cell = ws_det.cell(row_num, 17)
        res_cell.alignment = center
        if r.result == "SUCCESS":
            res_cell.fill = pass_fill
            res_cell.font = pass_font
        else:
            res_cell.fill = fail_fill
            res_cell.font = fail_font

        for col_idx in (7, 10, 13, 15, 16, 18):
            ws_det.cell(row_num, col_idx).alignment = wrap_top

    widths = [6, 10, 22, 32, 12, 34, 34, 18, 12, 28, 12, 12, 28, 13, 46, 46, 12, 34]
    for col_idx, w in enumerate(widths, start=1):
        ws_det.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = w
    ws_det.freeze_panes = "A6"

    # ----------------------------------------------------------------------- #
    # 3. Response_Schema_Audit Sheet
    # ----------------------------------------------------------------------- #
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
            c.alignment = center
        for cid, tname, chk in schema_rows:
            ws_sch.append([cid, tname, chk.path, chk.field_name, chk.mandatory, chk.status, chk.actual_value, chk.note])
        for col_idx, w in enumerate([10, 34, 34, 22, 8, 20, 28, 36], start=1):
            ws_sch.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = w

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
