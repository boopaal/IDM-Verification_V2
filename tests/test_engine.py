"""Automated tests for IDM Verification V2 engine."""

from __future__ import annotations

from datetime import datetime, timedelta, timezone
import io
import json
import re
import sys
import threading
import unittest
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from idm_engine.exporter import build_excel_report, build_report_filename
from idm_engine.generator import build_mutated_request, expand_test_cases, generate_request_id
from idm_engine.json_analyzer import analyze_raw_json
from idm_engine.models import FieldRule, REGEX_PRESETS, RequestIdConfig
from idm_engine.runner import execute_batch, validate_output_schema
from idm_engine.spec_reader import load_idm_workbook, synthesize_json_from_rules
from idm_engine.xml_analyzer import analyze_raw_xml

ACC_INQ_XLSX = Path(
    r"C:\Users\YM\MII\CIMB\repositories\IDM_MVP2\Generic Spec\To Be\Account Inquiry v2.0.6 - Generic Spec.xlsx"
)
CASA_XLSX = Path(
    r"C:\Users\YM\MII\CIMB\repositories\rnd\mvp-2\Service Interface Data Mapping_Account Summary CASA v 1.0.1.xlsx"
)


LOAN_TRANCHE_XLSX = ROOT / "Service Interface Data Mapping_Account Summary Loan Tranche Account V 1.0.1.xlsx"


class TestIDMEngine(unittest.TestCase):
    def test_spec_reader_loan_tranche_gateway_vs_generic(self) -> None:
        if not LOAN_TRANCHE_XLSX.exists():
            self.skipTest(f"Sample workbook not found: {LOAN_TRANCHE_XLSX}")

        gw = load_idm_workbook(LOAN_TRANCHE_XLSX, band_choice="AUTO")
        self.assertEqual(gw.band_used, "GATEWAY TRANSLATOR LAYER")
        self.assertEqual(gw.endpoint, "/V6.0/AccountSummary/LoanTrancheAcct")
        self.assertEqual(gw.service_name, "AccountSummary LoanTrancheAc")
        gw_keys = set(json.loads(gw.sample_request).keys())
        self.assertIn("mainAcctNo", gw_keys)
        self.assertIn("nonFinSvcHeaderInfo", gw_keys)
        self.assertTrue(any(r.path == "$.nonFinSvcHeaderInfo.bankId" for r in gw.input_rules))

        gen = load_idm_workbook(LOAN_TRANCHE_XLSX, band_choice="GENERIC")
        self.assertEqual(gen.band_used, "ESB GENERIC PARAMETER")
        self.assertEqual(gen.endpoint, "/AccountSummaryLoanTrancheAccount/V1.0/")
        gen_keys = set(json.loads(gen.sample_request).keys())
        self.assertIn("mainAccountNumber", gen_keys)
        self.assertIn("system", gen_keys)
    def test_spec_reader_account_inquiry_generic_and_gateway(self) -> None:
        if not ACC_INQ_XLSX.exists():
            self.skipTest(f"Sample workbook not found: {ACC_INQ_XLSX}")

        gen = load_idm_workbook(ACC_INQ_XLSX, band_choice="GENERIC")
        self.assertEqual(gen.sheet_name, "AccountInq2.0 Generic")
        self.assertEqual(gen.format_mode, "JSON")
        self.assertTrue(len(gen.input_rules) > 5)
        self.assertTrue(len(gen.output_rules) > 3)
        self.assertTrue(gen.endpoint)
        parsed = json.loads(gen.sample_request)
        self.assertIsInstance(parsed, dict)

        gw = load_idm_workbook(ACC_INQ_XLSX, band_choice="GATEWAY")
        self.assertIn("GATEWAY", gw.band_used.upper())
        self.assertTrue(len(gw.input_rules) > 3)

    def test_spec_reader_casa_header_vs_body_classification(self) -> None:
        if not CASA_XLSX.exists():
            self.skipTest(f"Sample workbook not found: {CASA_XLSX}")

        bundle = load_idm_workbook(CASA_XLSX, band_choice="GENERIC")
        self.assertEqual(bundle.format_mode, "JSON")
        bank_id = next((r for r in bundle.input_rules if r.field_name == "bankId"), None)
        self.assertIsNotNone(bank_id)
        self.assertEqual(bank_id.location, "Body")
        req_id = next((r for r in bundle.input_rules if r.field_name == "Request-ID"), None)
        self.assertIsNotNone(req_id)
        self.assertEqual(req_id.location, "Header")

    def test_synthesize_json_from_rules(self) -> None:
        rules = [
            FieldRule(0, "input", "Body", "terminalId", "$.system.terminalId", "String", "8", None, 8, "M", example="00009441"),
            FieldRule(1, "input", "Body", "pan", "$.cards[].pan", "String (Numeric Only)", "16", None, 16, "M", example="4568781099002868"),
        ]
        synth = json.loads(synthesize_json_from_rules(rules))
        self.assertEqual(synth["system"]["terminalId"], "00009441")
        self.assertEqual(synth["cards"][0]["pan"], "4568781099002868")

    def test_raw_json_analyzer_and_exact_path_mutation(self) -> None:
        raw = json.dumps(
            {
                "system": {"id": "SYS01", "terminalId": "00009441"},
                "customer": {"id": "CUST99"},
                "items": [{"code": "A1"}],
            }
        )
        bundle = analyze_raw_json(raw)
        paths = {r.path for r in bundle.input_rules}
        self.assertIn("$.system.id", paths)
        self.assertIn("$.customer.id", paths)
        self.assertIn("$.items[].code", paths)

        cases = expand_test_cases(bundle.input_rules, format_mode="JSON")
        self.assertTrue(any(c.mutation_type == "positive" for c in cases))
        max_sys_id = next(
            c for c in cases if c.target_path == "$.system.id" and c.mutation_type == "max_len"
        )
        rules_map = {r.path: r for r in bundle.input_rules}
        rid_cfg = RequestIdConfig(mode="prefix_random", prefix="QA-LOG-", random_digits=3)
        hdrs, body_str, _, _ = build_mutated_request(
            max_sys_id,
            bundle.sample_headers,
            bundle.sample_request,
            rules_by_path=rules_map,
            all_rules=bundle.input_rules,
            format_mode="JSON",
            request_id_cfg=rid_cfg,
        )
        self.assertRegex(hdrs["Request-ID"], r"^QA-LOG-\d{3}$")
        # Request body must be single-line (no newlines)
        self.assertNotIn("\n", body_str)
        mutated = json.loads(body_str)
        self.assertEqual(len(mutated["system"]["id"]), 6)
        self.assertEqual(mutated["customer"]["id"], "CUST99")

    def test_raw_xml_analyzer_xpath_mutation_and_rquid(self) -> None:
        xml_sample = (
            "<Root>"
            "<CIMB_SignonRq><CIMB_ConsumerId>OCTO</CIMB_ConsumerId></CIMB_SignonRq>"
            "<CIMB_AcctSummRq>"
            "<CIMB_RqUID>OLD-ID</CIMB_RqUID>"
            "<BlockA><Code>111</Code></BlockA>"
            "<BlockB><Code>222</Code></BlockB>"
            "</CIMB_AcctSummRq>"
            "</Root>"
        )
        bundle = analyze_raw_xml(xml_sample)
        self.assertEqual(bundle.format_mode, "XML")
        paths = {r.path for r in bundle.input_rules}
        self.assertIn("/Root/CIMB_AcctSummRq/BlockA/Code", paths)
        self.assertIn("/Root/CIMB_AcctSummRq/BlockB/Code", paths)
        rquid_rule = next(r for r in bundle.input_rules if r.field_name == "CIMB_RqUID")
        self.assertEqual(rquid_rule.location, "Header")

        cases = expand_test_cases(bundle.input_rules, format_mode="XML")
        max_a = next(
            c for c in cases if c.target_path == "/Root/CIMB_AcctSummRq/BlockA/Code" and c.mutation_type == "max_len"
        )
        rid_cfg = RequestIdConfig(mode="prefix_random", prefix="XML-QA-", random_digits=3)
        _, mut_xml, _, _ = build_mutated_request(
            max_a,
            bundle.sample_headers,
            bundle.sample_request,
            rules_by_path={r.path: r for r in bundle.input_rules},
            all_rules=bundle.input_rules,
            format_mode="XML",
            request_id_cfg=rid_cfg,
        )
        # Only BlockA/Code mutated; BlockB/Code stays 222; CIMB_RqUID gets prefix+3 digits
        self.assertIn("<BlockA><Code>9999</Code></BlockA>", mut_xml)
        self.assertIn("<BlockB><Code>222</Code></BlockB>", mut_xml)
        self.assertRegex(mut_xml, r"<CIMB_RqUID>XML-QA-\d{3}</CIMB_RqUID>")

    def test_regex_preset_mutation_fails_pattern(self) -> None:
        raw = json.dumps({"flag": "Y"})
        bundle = analyze_raw_json(raw)
        bundle.input_rules[0].pattern = REGEX_PRESETS["Y/N Flag"]
        cases = expand_test_cases(bundle.input_rules, format_mode="JSON")
        rx_case = next(c for c in cases if c.mutation_type == "regex")
        _, body_str, _, _ = build_mutated_request(
            rx_case,
            bundle.sample_headers,
            bundle.sample_request,
            rules_by_path={r.path: r for r in bundle.input_rules},
            format_mode="JSON",
        )
        val = json.loads(body_str)["flag"]
        self.assertIsNone(re.fullmatch(REGEX_PRESETS["Y/N Flag"], str(val)))

    def test_runner_cancellation_and_excel_grouped_headers(self) -> None:
        raw = json.dumps({"system": {"terminalId": "00009441"}, "optField": "abc"})
        bundle = analyze_raw_json(raw)
        for r in bundle.input_rules:
            if r.field_name == "optField":
                r.mandatory = "O"
        output_rules = [
            FieldRule(0, "output", "Body", "statusCode", "$.statusCode", "String", "8", None, 8, "M"),
            FieldRule(1, "output", "Body", "accountName", "$.data.accountName", "String", "40", None, 40, "M"),
        ]
        cases = expand_test_cases(bundle.input_rules, format_mode="JSON")

        # Test pre-cancelled event stops immediately with 0 results
        cancel_ev = threading.Event()
        cancel_ev.set()
        cancelled_res = execute_batch(
            cases,
            target_url="http://localhost:8080/test",
            http_method="POST",
            base_headers=bundle.sample_headers,
            base_body=bundle.sample_request,
            input_rules=bundle.input_rules,
            output_rules=output_rules,
            format_mode="JSON",
            dry_run=True,
            concurrency=2,
            cancel_event=cancel_ev,
        )
        self.assertEqual(len(cancelled_res), 0)

        # Full dry run
        results = execute_batch(
            cases,
            target_url="http://localhost:8080/test",
            http_method="POST",
            base_headers=bundle.sample_headers,
            base_body=bundle.sample_request,
            input_rules=bundle.input_rules,
            output_rules=output_rules,
            format_mode="JSON",
            dry_run=True,
            concurrency=4,
        )
        self.assertEqual(len(results), len(cases))

        checks_ok = validate_output_schema(
            {"statusCode": "0", "data": {"accountName": "JOHN DOE"}}, output_rules
        )
        self.assertTrue(all(c.status == "PRESENT" for c in checks_ok))

        # Test filename and grouped Excel headers
        fixed_now = datetime(2026, 12, 15, 11, 55, 30, tzinfo=timezone(timedelta(hours=7)))
        fname = build_report_filename("AccountInq 2.0", "JSON", now=fixed_now)
        self.assertEqual(fname, "AccountInq_2.0_20261215_115530_JSON.xlsx")

        xlsx_bytes = build_excel_report(
            results,
            service_name="AccountInq 2.0",
            format_mode="JSON",
            target_url="http://localhost:8080/test",
            now=fixed_now,
        )
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
        self.assertEqual(wb.sheetnames, ["Summary", "Test_Execution_Result", "Response_Schema_Audit"])
        ws = wb["Test_Execution_Result"]
        self.assertIn("AccountInq 2.0", ws["A1"].value)
        self.assertIn("20261215", ws["A2"].value)
        self.assertEqual(ws["G4"].value, "Changes")
        self.assertEqual(ws["H4"].value, "Expected")
        self.assertEqual(ws["K4"].value, "Actual")
        # Actual sub-headers: HTTP, Code, Desc, Request, Response (no Latency)
        self.assertEqual([ws.cell(5, c).value for c in range(11, 16)], ["HTTP", "Code", "Desc", "Request", "Response"])
        # Rightmost: Result, RequestId, Notes
        self.assertEqual(ws["P4"].value, "Result")
        self.assertEqual(ws["Q4"].value, "RequestId")
        self.assertEqual(ws["R4"].value, "Notes")
        # Check Actual HTTP has phrase, body has no escaped \" and Scenario Type has fill color
        self.assertIn(" ", str(ws["K6"].value))
        self.assertNotIn('\\"', str(ws["N6"].value))
        self.assertIn(ws["E6"].fill.start_color.rgb, ("00E2EFDA", "00FCE4D6", "FFE2EFDA", "FFFCE4D6"))
        wb.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)
