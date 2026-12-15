"""Automated tests for IDM Verification V2 engine."""

from __future__ import annotations

import io
import json
import sys
import unittest
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from idm_engine.exporter import build_excel_report
from idm_engine.generator import build_mutated_request, expand_test_cases
from idm_engine.json_analyzer import analyze_raw_json
from idm_engine.models import FieldRule
from idm_engine.runner import evaluate_response, execute_batch, validate_output_schema
from idm_engine.spec_reader import load_idm_workbook, synthesize_json_from_rules

ACC_INQ_XLSX = Path(
    r"C:\Users\YM\MII\CIMB\repositories\IDM_MVP2\Generic Spec\To Be\Account Inquiry v2.0.6 - Generic Spec.xlsx"
)
CASA_XLSX = Path(
    r"C:\Users\YM\MII\CIMB\repositories\rnd\mvp-2\Service Interface Data Mapping_Account Summary CASA v 1.0.1.xlsx"
)


class TestIDMEngine(unittest.TestCase):
    def test_spec_reader_account_inquiry_generic_and_gateway(self) -> None:
        if not ACC_INQ_XLSX.exists():
            self.skipTest(f"Sample workbook not found: {ACC_INQ_XLSX}")

        gen = load_idm_workbook(ACC_INQ_XLSX, band_choice="GENERIC")
        self.assertEqual(gen.sheet_name, "AccountInq2.0 Generic")
        self.assertEqual(gen.format_mode, "JSON")
        self.assertTrue(len(gen.input_rules) > 5)
        self.assertTrue(len(gen.output_rules) > 3)
        self.assertTrue(gen.endpoint)
        # Ensure sample request is valid JSON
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
        # $.system.bankId has Location='Header' in sheet, but path starts with $. -> must be Body
        bank_id = next((r for r in bundle.input_rules if r.field_name == "bankId"), None)
        self.assertIsNotNone(bank_id)
        self.assertEqual(bank_id.location, "Body")
        # Request-ID has no $. path -> must be Header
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
        # Positive + Header + Field cases
        self.assertTrue(any(c.mutation_type == "positive" for c in cases))
        max_sys_id = next(
            c for c in cases if c.target_path == "$.system.id" and c.mutation_type == "max_len"
        )
        rules_map = {r.path: r for r in bundle.input_rules}
        _, body_str, _, _ = build_mutated_request(
            max_sys_id,
            bundle.sample_headers,
            bundle.sample_request,
            rules_by_path=rules_map,
            all_rules=bundle.input_rules,
            format_mode="JSON",
        )
        mutated = json.loads(body_str)
        # Only $.system.id is mutated (len 5 -> 6); $.customer.id remains untouched!
        self.assertEqual(len(mutated["system"]["id"]), 6)
        self.assertEqual(mutated["customer"]["id"], "CUST99")

    def test_runner_dry_run_schema_and_excel_export(self) -> None:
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
        # Positive case in dry-run lacks $.data.accountName so schema audit flags MISSING_MANDATORY
        pos = next(r for r in results if r.mutation_type == "positive")
        self.assertEqual(pos.result, "FAIL")
        self.assertTrue(any(s.status == "MISSING_MANDATORY" for s in pos.schema_checks))

        # Verify schema passes when accountName is present
        checks_ok = validate_output_schema(
            {"statusCode": "0", "data": {"accountName": "JOHN DOE"}}, output_rules
        )
        self.assertTrue(all(c.status == "PRESENT" for c in checks_ok))

        # Verify Excel export
        xlsx_bytes = build_excel_report(results)
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
        self.assertEqual(wb.sheetnames, ["Summary", "Test_Execution_Result", "Response_Schema_Audit"])
        wb.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)
