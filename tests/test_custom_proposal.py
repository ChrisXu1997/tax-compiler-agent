"""Synthetic discovery and review of business-specific custom form rules."""
from dataclasses import replace
from decimal import Decimal
from io import BytesIO
import unittest
from unittest.mock import Mock

from openpyxl import load_workbook

from core.custom_report import build_custom_reports
from core.review_notes import ReviewNotes
from core.rule_compiler import Decision
from core.schema import Account, FieldSpec, Ledger, money
from core.taxpayer import TaxpayerIdentity


IDENTITY = TaxpayerIdentity('91310000ABCDEF1234', '仿真企业')
PERIODS = ['2025Q1', '2025Q2', '2025Q3', '2025Q4']
KEY = 'private_field'
CREDIT = '98765432101'
TARGETS = (1101, 1952, 1653, 3404)


class FakeLearned:
    formula = f'a_9107_02_debit * 0.1 + a_{CREDIT}_credit * 0.5'
    labels = {'a_9107_02_debit': '9107.02 材料成本 · 借方发生额',
              f'a_{CREDIT}_credit': f'{CREDIT} 仿真企业 专用收入 98765.87 · 贷方发生额'}
    explanation = '按材料与专用收入加权取数'

    def apply(self, book):
        account = book.accounts.get(CREDIT)
        if not account or account.name != '仿真企业 专用收入 98765.87':
            raise ValueError('专用收入科目缺失或改名')
        return money(book.accounts['9107.02'].debit * Decimal('0.1') + account.credit * Decimal('0.5'))


class FakeDiscovery:
    def __init__(self):
        self.discover = Mock(return_value={KEY: FakeLearned()})
        self.blocked = set()
        self.confirm = Mock()


def read(data):
    workbook = load_workbook(BytesIO(data))

    def rows(sheet):
        header, *values = sheet.values
        return [dict(zip(header, row)) for row in values]

    try:
        return rows(workbook.active), rows(workbook['历史回测'])
    finally:
        workbook.close()


class CustomProposalTests(unittest.TestCase):
    def setUp(self):
        self.books = [Ledger(period, {
            '9107.02': Account('9107.02', '材料成本', Decimal(i * 1010), Decimal(0)),
            CREDIT: Account(CREDIT, '仿真企业 专用收入 98765.87', Decimal(0), Decimal(credit)),
        }, taxpayer=IDENTITY.fingerprint, taxpayer_identity=IDENTITY)
            for i, (period, credit) in enumerate(zip([*PERIODS, '2026Q1'], (2000, 3500, 2700, 6000, 4000)), 1)]
        self.rows = ['期间,税种,栏位编码,栏位名称,申报金额']
        self.add(KEY, '综合计费', TARGETS)
        self.discovery = FakeDiscovery()
        self.notes = ReviewNotes.parse([('笔记.md', f'综合计费 核对发票 仿真企业 1101 {IDENTITY.number}'.encode())])

    def add(self, key, label, values, tax='甲税'):
        self.rows.extend(f'{p},{tax},{key},{label},{v}' for p, v in zip(PERIODS, values))

    def build(self, **options):
        files = [('表.tax.csv', '\n'.join(self.rows).encode())]
        return build_custom_reports(files, self.books, IDENTITY.fingerprint, self.notes,
                                    discovery=self.discovery, **options)[0]

    def test_one_batch_per_tax_with_only_eligible_fields_and_no_future_data(self):
        self.add('local', '材料', (101, 202, 303, 404))
        self.add('blank', '空值', (1, '', 3, 4))
        self.add('missing', '缺行', (1, 2, 3))
        self.add('few', '过多零', (1, 0, 3, 0))
        self.add('flat', '变化少', (1, 2, 1, 2))
        self.add('rename', '原名称', TARGETS)
        self.rows[-1] = self.rows[-1].replace('原名称', '新名称')
        self.add(KEY, '综合计费', TARGETS, tax='乙税')
        self.discovery.blocked.add(('乙税', KEY))
        draft, _ = read(self.build()['custom_2026Q1.xlsx'])
        self.assertEqual(self.discovery.discover.call_count, 2)
        for call in self.discovery.discover.call_args_list:
            specs, books, targets = call.args
            tax = specs[0].tax
            self.assertEqual(books, self.books[:4])
            expected = [FieldSpec(KEY, '综合计费', tax)]
            if tax == '甲税':
                expected.append(FieldSpec('local', '材料', tax))
            self.assertEqual(specs, expected)
            self.assertEqual(set(targets), {s.key for s in specs})
            self.assertEqual(targets[KEY], TARGETS)
            self.assertTrue(all(isinstance(t, Decimal) for t in targets[KEY]))
        amounts = {(row['税种'], row['栏位编码']): row['草稿金额'] for row in draft}
        self.assertEqual(amounts['甲税', KEY], 2505)
        self.assertEqual(amounts['甲税', 'local'], 505)
        self.assertIsNone(amounts['乙税', KEY])

    def test_formula_backtest_and_redacted_final_review(self):
        def accept(payload):
            entry, = payload
            candidate, = entry['candidates']
            self.assertEqual(candidate['errors_cents'], [0] * 4)
            self.assertIn('0.5', candidate['formula'])
            self.assertEqual(len(candidate['sources']), 2)
            for ref in candidate['sources']:
                self.assertIn(ref, candidate['formula'])
            self.assertIn('专用收入', str(candidate['sources']))
            self.assertIn('发票', str(entry['notes']))
            for private in (KEY, CREDIT, IDENTITY.number, IDENTITY.name, '1101', '98765', '2026Q1'):
                self.assertNotIn(private, str(entry))
            field = entry['field']
            return {field: Decision(field=field, candidate_id='c1', confidence=0.8, explanation='人工再核对')}
        draft, history = read(self.build(reviewer=accept, share_notes=True)['custom_2026Q1.xlsx'])
        row, = draft
        self.assertEqual(row['草稿金额'], 2505)
        self.assertIn(FakeLearned.explanation, row['人工复核原因'])
        self.assertEqual(row['模型解释'], '人工再核对')
        for term in ('材料成本', '专用收入', '0.1', '0.5'):
            self.assertIn(term, row['公式'])
        self.assertEqual([r['回测金额'] for r in history], list(TARGETS))
        self.assertEqual([r['差额'] for r in history], [0] * 4)
        for term in ('材料成本', '1010.00', '专用收入', '2000.00'):
            self.assertIn(term, history[0]['来源发生额'])

    def test_confirm_only_reviewed_learned_once_even_with_no_or_many_future_periods(self):
        self.add('local', '材料', (101, 202, 303, 404))
        self.books.append(replace(self.books[-1], period='2026Q2'))
        learned = self.discovery.discover.return_value[KEY]

        def accept(payload):
            self.assertEqual(len(payload), 2)
            return {e['field']: Decision(field=e['field'], candidate_id='c1', confidence=0.9,
                                         explanation='通过') for e in payload}

        self.assertEqual(len(self.build(reviewer=accept)), 2)
        self.discovery.confirm.assert_called_once_with(learned)
        self.discovery.confirm.reset_mock()
        self.books = [replace(book, period=f'2025M0{i}') for i, book in enumerate(self.books[:4], 1)]
        self.rows = [row.replace('2025Q', '2025M0') for row in self.rows]
        self.assertFalse(self.build(reviewer=accept))
        self.discovery.confirm.assert_called_once_with(learned)

    def test_same_formula_prefers_learned_and_no_reviewer_does_not_confirm(self):
        for book, value in zip(self.books, (*TARGETS, 2505)):
            book.accounts['8042'] = Account('8042', '其他收入', Decimal(0), Decimal(value))
        learned = self.discovery.discover.return_value[KEY]
        learned.formula = 'a_8042_credit'
        learned.labels = {'a_8042_credit': '8042 其他收入 · 贷方'}
        learned.explanation = '与单科目候选一致'
        learned.apply = lambda book: book.accounts['8042'].credit
        draft, history = read(self.build()['custom_2026Q1.xlsx'])
        self.assertIn(learned.explanation, draft[0]['人工复核原因'])
        self.assertEqual(draft[0]['草稿金额'], 2505)
        self.assertEqual(history[0]['来源发生额'], TARGETS[0])
        self.discovery.confirm.assert_not_called()

    def test_rejected_and_invalid_current_sources_stay_blank(self):
        def reject(payload):
            entry, = payload
            self.assertNotIn('notes', entry)
            field = entry['field']
            return {field: Decision(field=field, candidate_id=None, confidence=0.2, explanation='不采用')}
        draft, _ = read(self.build(reviewer=reject)['custom_2026Q1.xlsx'])
        self.assertIsNone(draft[0]['草稿金额'])
        self.assertIsNone(draft[0]['公式'])
        self.discovery.confirm.assert_not_called()
        self.books[-1].accounts.pop(CREDIT)
        draft, _ = read(self.build()['custom_2026Q1.xlsx'])
        self.assertIsNone(draft[0]['草稿金额'])
        self.assertIn('缺失或改名', draft[0]['人工复核原因'])

    def test_multiple_exact_rules_and_blocked_local_fallback_stay_blank(self):
        for book, value in zip(self.books, (*TARGETS, 2505)):
            book.accounts['8042'] = Account('8042', '其他收入', Decimal(0), Decimal(value))
        draft, _ = read(self.build()['custom_2026Q1.xlsx'])
        self.assertIsNone(draft[0]['草稿金额'])
        self.assertIn('歧义', draft[0]['人工复核原因'])
        self.discovery.discover.return_value = {}
        self.discovery.blocked.add(('甲税', KEY))
        draft, _ = read(self.build()['custom_2026Q1.xlsx'])
        self.assertIsNone(draft[0]['草稿金额'])
        self.assertIsNone(draft[0]['公式'])
        self.discovery.blocked.clear()
        for book in self.books:
            book.accounts['8043'] = replace(book.accounts['8042'], code='8043')
        self.discovery.discover.return_value = {KEY: FakeLearned()}
        draft, _ = read(self.build()['custom_2026Q1.xlsx'])
        self.assertIsNone(draft[0]['草稿金额'])
        self.assertIn('歧义', draft[0]['人工复核原因'])
