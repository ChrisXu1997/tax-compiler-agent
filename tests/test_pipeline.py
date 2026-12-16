from dataclasses import replace
from decimal import Decimal
from io import BytesIO
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import httpx
from openai import OpenAI
from openpyxl import load_workbook

from cli import read_ledger, read_return
from core.data_io import parse_ledger
from core.formula import Formula
from core.rule_compiler import compile_rules, load_rules, parse_rules, save_rules
from core.schema import VAT
from core.tax_executor import execute, render_workpaper
from mock_data_generator import (
    HOLDOUT_PERIOD, RIGHTS_CODE, SALES_CODE, TRAINING_PERIODS,
    generate_mock_data, ledger_path, return_path,
)


class PipelineTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        temporary = TemporaryDirectory()
        cls.addClassCleanup(temporary.cleanup)
        cls.directory = Path(temporary.name)
        generate_mock_data(cls.directory)
        cls.ledgers = [read_ledger(ledger_path(cls.directory, period)) for period in TRAINING_PERIODS]
        cls.returns = [read_return(return_path(cls.directory, period)) for period in TRAINING_PERIODS]
        cls.holdout = read_ledger(ledger_path(cls.directory, HOLDOUT_PERIOD))
        cls.rules = compile_rules(cls.ledgers, cls.returns, offline=True)

    def test_excel_and_json_match_and_balance(self):
        self.assertEqual(self.holdout, read_ledger(ledger_path(self.directory, HOLDOUT_PERIOD, ".json")))
        self.assertEqual(
            read_return(return_path(self.directory, HOLDOUT_PERIOD)),
            read_return(return_path(self.directory, HOLDOUT_PERIOD, ".json")),
        )
        for ledger in [*self.ledgers, self.holdout]:
            self.assertEqual(sum(account.debit for account in ledger.accounts.values()),
                             sum(account.credit for account in ledger.accounts.values()))

    def test_rules_round_trip_and_blind_review(self):
        path = self.directory / "rules.json"
        save_rules(path, self.rules)
        reloaded = load_rules(path)
        by_field = {rule.field: rule for rule in reloaded.rules}
        self.assertNotIn(RIGHTS_CODE, reloaded.account_catalog)
        self.assertEqual(by_field["stamp_goods_base"].formula, "a_6001_01_credit * 0.8")
        self.assertEqual(by_field["vat_service_sales"].formula, "a_6001_01_credit * 0.2")
        self.assertEqual(by_field["stamp_goods_due"].tax_rate, Decimal("0.0003"))
        self.assertEqual(by_field["stamp_booked"].formula, "a_6602_09_debit - a_6602_09_credit")
        draft = execute(self.holdout, reloaded)
        amounts = {line.field: line.amount for line in draft.lines}
        actual = read_return(return_path(self.directory, HOLDOUT_PERIOD)).amounts
        self.assertEqual(amounts["stamp_goods_due"], actual["stamp_goods_due"])
        self.assertEqual(amounts["vat_due"] + actual["vat_rights_output"], actual["vat_due"])
        self.assertEqual(amounts["stamp_booked"], amounts["stamp_goods_due"] + actual["stamp_rights_due"])
        self.assertEqual({alert.code for alert in draft.alerts},
                         {"NEW_ACCOUNT", "STAMP_LEDGER_DIFF", "VAT_OUTPUT_LEDGER_DIFF", "BURDEN_DRIFT"})
        markdown = render_workpaper(draft, reloaded)
        self.assertIn(RIGHTS_CODE, markdown)
        self.assertIn("历史回测", markdown)
        self.assertIn(draft.rule_digest, markdown)

    def test_missing_source_propagates_without_zero_filling(self):
        ledger = replace(self.holdout, accounts={
            code: value for code, value in self.holdout.accounts.items() if code != SALES_CODE
        })
        lines = {line.field: line for line in execute(ledger, self.rules).lines}
        self.assertIsNone(lines["stamp_goods_due"].amount)
        self.assertIsNone(lines["vat_due"].amount)
        self.assertEqual(lines["vat_input_tax"].amount, Decimal("51480.00"))

    def test_exact_burden_threshold_and_zero_baseline(self):
        result = execute(self.holdout, self.rules)
        ratio = result.tax_burden[VAT]
        self.assertIsNotNone(ratio)
        # Exercise the exact Decimal boundary with a positive revenue and a fixed due amount.
        accounts = dict(self.holdout.accounts)
        accounts.pop(RIGHTS_CODE)
        accounts[SALES_CODE] = replace(accounts[SALES_CODE], credit=Decimal(1000000))
        accounts["2221.01.02"] = replace(accounts["2221.01.02"], debit=Decimal(56000))
        ledger = replace(self.holdout, accounts=accounts)
        rules = self.rules.model_copy(deep=True)
        rules.historical_tax_burden[VAT] = Decimal("0.05")
        draft = execute(ledger, rules)
        self.assertEqual(draft.tax_burden[VAT], Decimal("0.06"))
        self.assertFalse(any(item.code == "BURDEN_DRIFT" and VAT in item.message for item in draft.alerts))
        rules.historical_tax_burden[VAT] = Decimal(0)
        self.assertTrue(any(item.code == "BURDEN_DRIFT" and VAT in item.message
                            for item in execute(ledger, rules).alerts))

    def test_duplicate_and_unpaired_history_rejected(self):
        with self.assertRaisesRegex(ValueError, "只能有一份"):
            compile_rules([*self.ledgers, self.ledgers[0]], self.returns, offline=True)
        with self.assertRaisesRegex(ValueError, "历史期间不匹配"):
            compile_rules(self.ledgers, self.returns[:-1], offline=True)

    def test_invalid_rules_and_arithmetic_rejected(self):
        document = self.rules.model_dump(mode="json")
        document["rules"][0]["formula"] = "abs(a_6001_01_credit)"
        with self.assertRaisesRegex(ValueError, "规则无效"):
            parse_rules(json.dumps(document).encode())
        document = self.rules.model_dump(mode="json")
        document["rules"][1]["tax_rate"] = "0.0005"
        with self.assertRaisesRegex(ValueError, "税率与公式不一致"):
            parse_rules(json.dumps(document).encode())
        formula = Formula.parse("a / (a - a)", {"a"})
        with self.assertRaisesRegex(ValueError, "公式运算失败"):
            formula.calculate({"a": Decimal(1)})

    def test_invalid_input_amount_and_excel_formula_rejected(self):
        path = ledger_path(self.directory, HOLDOUT_PERIOD, ".json")
        rows = json.loads(path.read_text(encoding="utf-8"))
        rows[0]["本期借方发生额"] = "NaN"
        with self.assertRaisesRegex(ValueError, "金额超出允许范围"):
            parse_ledger(path.name, json.dumps(rows).encode())
        path = path.with_suffix(".xlsx")
        workbook = load_workbook(path)
        workbook.active["D2"] = "=1+1"
        buffer = BytesIO()
        workbook.save(buffer)
        workbook.close()
        with self.assertRaisesRegex(ValueError, "含公式"):
            parse_ledger(path.name, buffer.getvalue())

    def _simulated_sdk(self, *, candidate_id="c1", status=200):
        def handle(request):
            if status != 200:
                return httpx.Response(status, json={"error": {"message": "simulated service error"}})
            self.assertEqual(request.url.path, "/v1/chat/completions")
            payload = json.loads(request.content)
            self.assertEqual(payload["temperature"], 0.0)
            self.assertTrue(payload["response_format"]["json_schema"]["strict"])
            entries = json.loads(payload["messages"][1]["content"])
            self.assertNotIn("2026Q1", request.content.decode())
            self.assertNotIn(RIGHTS_CODE, request.content.decode())
            decisions = {
                "decisions": [
                    {"field": entry["field"], "candidate_id": candidate_id, "confidence": 0.9,
                     "explanation": "模拟语义选择，需核对历史业务凭证。"}
                    for entry in entries
                ],
            }
            return httpx.Response(200, json={
                "id": "mock", "object": "chat.completion", "created": 0, "model": "mock-model",
                "choices": [{"index": 0, "finish_reason": "stop",
                             "message": {"role": "assistant", "content": json.dumps(decisions)}}],
            })

        transport = httpx.MockTransport(handle)
        return OpenAI(api_key="test-only", base_url="https://mock.invalid/v1",
                      max_retries=0, http_client=httpx.Client(transport=transport))

    def test_sdk_structured_output_compiles_and_executes(self):
        with self._simulated_sdk() as client:
            compiled = compile_rules(self.ledgers, self.returns, client=client, model="mock-model")
        self.assertEqual(compiled.compiler, "llm:mock-model")
        self.assertEqual(len(compiled.rules), 10)
        draft = execute(self.holdout, compiled)
        self.assertTrue(any(item.code == "NEW_ACCOUNT" and RIGHTS_CODE in item.message for item in draft.alerts))

    def test_sdk_invalid_choice_and_http_error_fail_explicitly(self):
        with self._simulated_sdk(candidate_id="unknown") as client:
            with self.assertRaisesRegex(ValueError, "未知候选"):
                compile_rules(self.ledgers, self.returns, client=client, model="mock-model")
        with self._simulated_sdk(status=401) as client:
            with self.assertRaisesRegex(ValueError, "HTTP 401"):
                compile_rules(self.ledgers, self.returns, client=client, model="mock-model")
