"""In-memory history only, with no saved company files."""
from dataclasses import replace
from decimal import Decimal
from io import BytesIO
import unittest

from openpyxl import load_workbook

from core.draft_export import draft_xlsx
from core.rule_compiler import compile_rules
from core.schema import Account, Ledger, Return, VAT, VAT_GENERAL_LEGACY
from core.tax_executor import execute, render_workpaper
from mock_data_generator import TRAINING_PERIODS, _quarter


class RiskReviewTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        ledgers, declarations = [], []
        for i, period in enumerate(TRAINING_PERIODS):
            rows, sheets = _quarter(i, period, {})
            accounts = {r['科目编码']: Account(r['科目编码'], r['科目名称'], r['本期借方发生额'], r['本期贷方发生额'])
                        for r in rows}
            ledgers.append(Ledger(period, accounts))
            declarations.append(Return(period, {r['栏位编码']: r['申报金额'] for rows in sheets.values() for r in rows}))
        cls.rules = compile_rules(ledgers, declarations, offline=True, taxes=frozenset({VAT}))
        cls.ledger = replace(ledgers[-1], period='2026Q1')

    def run_input(self, amount):
        key = '2221.01.02'
        accounts = self.ledger.accounts.copy()
        if amount is None:
            del accounts[key]
        else:
            accounts[key] = replace(accounts[key], debit=Decimal(amount))
        return execute(replace(self.ledger, accounts=accounts), self.rules)

    def test_period_checks_and_missing_value(self):
        for value, code in [(0, 'FIELD_ZERO'), (-300, 'FIELD_REVERSAL'), (230000, 'FIELD_SWING'), (None, None)]:
            with self.subTest(value=value):
                draft = self.run_input(value)
                line = next(line for line in draft.lines if line.field == 'vat_input_tax')
                self.assertEqual(line.amount, value)
                findings = [f for f in draft.review_findings if f.field == line.field]
                self.assertEqual([f.code for f in findings], [code] if code else [])
                self.assertTrue(line.review_reasons)
                if code:
                    self.assertEqual(line.review_status, '需确认变动')
                    self.assertIn('2025Q4', findings[0].message)
                    self.assertIn('中位数', findings[0].message)
                else:
                    self.assertEqual(line.review_status, '异常/待补全')
                    self.assertEqual(draft.review_status, '异常/待补全')

    def test_weak_semantic_evidence_requires_review(self):
        stable = execute(self.ledger, self.rules)
        weak = replace(stable.lines[0], confidence=0.1)
        draft = replace(stable, lines=[weak, *stable.lines[1:]])
        self.assertEqual(weak.review_status, '需确认变动')
        self.assertIn('置信度', ' '.join(draft.review_reasons))

    def test_sparse_history_and_json_review(self):
        import json
        from pathlib import Path
        from tempfile import TemporaryDirectory
        from core.risk_review import compare_field
        from cli import write_draft
        rule = self.rules.rules[0]
        sparse = [item.model_copy(update={'expected': Decimal(0)}) for item in rule.backtest]
        sparse[0] = rule.backtest[0]
        finding = compare_field(rule.model_copy(update={'backtest': sparse}), '历史偶发', Decimal(0))
        self.assertIsNotNone(finding)
        self.assertIn(sparse[0].period, finding.message)
        draft = self.run_input(0)
        with TemporaryDirectory() as folder:
            write_draft(Path(folder), draft, self.rules)
            result = json.loads((Path(folder) / '2026Q1_draft.json').read_text(encoding='utf8'))
            self.assertEqual(result['review_status'], draft.review_status)
            self.assertTrue(all(line['review_reasons'] for line in result['lines']))

    def test_known_uncovered_and_zero_accounts(self):
        accounts = self.ledger.accounts.copy()
        for key, amount in [('6051.88', 35), ('6051.89', 0)]:
            accounts[key] = Account(key, '其他业务收入|测试', Decimal(amount), Decimal(amount))
        catalog = {a.code: a.name for a in accounts.values()}
        rules = self.rules.model_copy(update={'account_catalog': catalog})
        draft = execute(replace(self.ledger, accounts=accounts), rules)
        self.assertFalse(any(a.code == 'NEW_ACCOUNT' for a in draft.alerts))
        texts = {f.account: f.message for f in draft.review_findings if f.code == 'UNCOVERED_ACCOUNT'}
        self.assertIn('35.00', texts['6051.88'])
        self.assertNotIn('6051.89', texts)
        self.assertNotIn('6001.01', texts)
        self.assertEqual(draft.review_status, '需确认变动')
        self.assertTrue(draft.review_reasons)
        md = render_workpaper(draft, rules)
        book = load_workbook(BytesIO(draft_xlsx(draft, [VAT_GENERAL_LEGACY])), data_only=True)
        try:
            summary = '\n'.join(str(c.value) for row in book['复核状态'] for c in row)
            for text in (md, summary):
                for token in ('底稿分级', '分级原因', '需确认变动', '6051.88', '不等于未申报'):
                    self.assertIn(token, text)
            self.assertIn('底稿分级', [c.value for c in book['增值税草稿'][1]])
            self.assertIsNotNone(book['增值税主表填报对照']['D2'].value)
        finally:
            book.close()

    def test_ledger_conflict_keeps_existing_official_block(self):
        key = '2221.01.01'
        original = self.ledger.accounts[key]
        accounts = self.ledger.accounts | {key: replace(original, credit=original.credit + 100)}
        draft = execute(replace(self.ledger, accounts=accounts), self.rules)
        self.assertIn('VAT_OUTPUT_LEDGER_DIFF', {alert.code for alert in draft.alerts})
        self.assertTrue(all(line.amount is not None for line in draft.lines))
        self.assertEqual(draft.review_status, '异常/待补全')
        self.assertTrue(any('差额' in reason for reason in draft.review_reasons))

    def test_stable_and_missing_inputs_preserve_original_pre_fill(self):
        stable = execute(self.ledger, self.rules)
        self.assertEqual(stable.review_status, '高置信度')
        self.assertTrue(stable.review_reasons)
        self.assertFalse(stable.has_risks)
        book = load_workbook(BytesIO(draft_xlsx(self.run_input(None), [VAT_GENERAL_LEGACY])), data_only=True)
        try:
            self.assertIsNone(book['增值税主表填报对照']['D2'].value)
        finally:
            book.close()
