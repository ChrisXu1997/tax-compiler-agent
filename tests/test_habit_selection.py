"""Local notes may disambiguate, never create, verified formulas."""
from decimal import Decimal
import unittest
from unittest.mock import patch

from core.review_notes import ReviewNotes
from core.rule_compiler import compile_rules, _offline_decisions
from core.schema import Account, Ledger, Return, VAT, account_ref
from core.tax_executor import calculate_lines, validate_formulas
from core.taxpayer import taxpayer_fingerprint


FIELD = 'vat_service_sales'
LABEL = '服务等销售额'
FIRST = account_ref('6001.01', 'credit')
SECOND = account_ref('6001.02', 'credit')


class HabitSelectionTests(unittest.TestCase):
    def setUp(self):
        self.ledgers, self.returns = [], []
        company = taxpayer_fingerprint('91310000000000001A')
        for i, value in enumerate((40000, 63000, 55000, 92000), 1):
            period = f'2025Q{i}'
            amount = Decimal(value)
            accounts = {code: Account(code, '主营业务收入', Decimal(0), amount)
                        for code in ('6001.01', '6001.02')}
            self.ledgers.append(Ledger(period, accounts, taxpayer=company))
            self.returns.append(Return(period, {FIELD: amount, 'vat_due': Decimal(0)}, taxpayer=company))

    def compile(self, text, **kwargs):
        notes = ReviewNotes.parse([('private.md', text.encode())])
        return compile_rules(self.ledgers, self.returns, taxes=frozenset({VAT}), notes=notes,
                             offline=kwargs.pop('offline', True), **kwargs)

    def selected(self, text, **kwargs):
        return next(r for r in self.compile(text, **kwargs).rules if r.field == FIELD)

    def test_label_key_and_exported_long_term_correction(self):
        correction = ReviewNotes.correction('2025Q4', FIELD, Decimal(1), '2', '取科目 6001.02', '长期建议')
        for text in (f'备注\n{LABEL} 取科目 6001.02', f'备注\n{FIELD}：取科目6001.02。', correction):
            with self.subTest(text=text):
                rule = self.selected(text)
                self.assertEqual(rule.formula, SECOND)
                self.assertIn('D1-L2', rule.explanation)
                self.assertIn('习惯', rule.explanation)
                self.assertIn('复核', rule.explanation)
                self.assertNotIn('排序第一项', rule.explanation)
                self.assertGreater(rule.candidate_count, 1)
                self.assertIn(FIRST, rule.alternatives)
                self.assertLessEqual(rule.confidence, 0.65)

    def test_vague_negated_conflicting_and_unverified_habits_are_ignored(self):
        valid = f'{LABEL} 取科目 6001.02'
        for text in ('销售额 取科目 6001.02', 'vat_service_output 取科目 6001.02',
                     f'不要{valid}', f'[仅当期] {valid}', f'{LABEL} 不取科目 6001.02',
                     valid + ' 或 6001.01', valid + ' + 1', valid + ' * 0.5', valid + '0',
                     valid + '\n' + FIELD + ' 不取科目 6001.02',
                     valid + '\n' + LABEL + ' 不再沿用原处理方式',
                     valid + '\n' + FIELD + ' 取科目 6001.02\n' + LABEL + ' 取科目 6001.01'):
            with self.subTest(text=text):
                rule = self.selected(text)
                self.assertEqual(rule.formula, FIRST)
                self.assertIn('排序第一项', rule.explanation)

    def test_both_sides_or_only_a_scaled_match(self):
        for factor in (1, 2):
            for ledger in self.ledgers:
                amount = ledger.accounts['6001.01'].credit * factor
                ledger.accounts['6001.02'] = Account('6001.02', '主营业务收入', amount, amount)
            rule = self.selected(f'{LABEL} 取科目 6001.02')
            self.assertEqual(rule.formula, FIRST)
            self.assertIn('排序第一项', rule.explanation)

    def test_previous_verified_choice_takes_priority(self):
        prior = self.compile(f'{LABEL} 取科目 6001.02')
        rule = self.selected(f'{FIELD} 取科目 6001.01', previous=(prior,))
        self.assertEqual(rule.formula, SECOND)
        self.assertIn('沿用', rule.explanation)

    def test_divergent_alternatives_still_block_calculation(self):
        rules = self.compile(f'{LABEL} 取科目 6001.02')
        ledger = self.ledgers[-1]
        ledger.accounts['6001.02'] = Account('6001.02', '主营业务收入', Decimal(0), Decimal(10))
        line = next(item for item in calculate_lines(ledger, rules, validate_formulas(rules)) if item.field == FIELD)
        self.assertIsNone(line.amount)

    def test_online_payload_unchanged_without_opt_in(self):
        def reply(payload, client, model):
            return _offline_decisions(payload), 'llm:mock'
        with patch('core.rule_compiler._llm_decisions', side_effect=reply) as model:
            actual = self.selected(f'{LABEL} 取科目 6001.02', offline=False)
            with_notes = model.call_args.args[0]
            self.selected('普通备注', offline=False)
            self.assertEqual(with_notes, model.call_args.args[0])
            self.assertEqual(actual.formula, FIRST)

    def test_all_matches_examined_even_beyond_model_display_limit(self):
        for ledger in self.ledgers:
            for i in range(3, 16):
                code = f'6001.{i:02}'
                ledger.accounts[code] = Account(code, '主营业务收入', Decimal(0), ledger.accounts['6001.01'].credit)
        rule = self.selected(f'{FIELD} 取科目 6001.15')
        self.assertEqual(rule.formula, account_ref('6001.15', 'credit'))
        self.assertIn(FIRST, rule.alternatives)
        self.assertNotIn(rule.formula, rule.alternatives)
        old = self.compile(f'{FIELD} 取科目 6001.15')
        def review(payload):
            target = next(x for x in payload if x['field'] == FIELD)
            self.assertIsNotNone(target['previous']['candidate_id'])
            self.assertNotIn('notes', target)
            return _offline_decisions(payload)
        chosen = self.selected(f'{FIELD} 取科目 6001.10', offline=False, previous=(old,),
                               reviewer=review, model='account-review')
        self.assertEqual(chosen.formula, rule.formula)
