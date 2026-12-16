"""Offline doubles for optional model review of custom form candidates."""
from dataclasses import replace
from decimal import Decimal
from io import BytesIO
import json
import unittest
from unittest.mock import Mock

from openpyxl import load_workbook

from core.custom_report import build_custom_reports
from core.review_notes import ReviewNotes
from core.rule_compiler import Decision
from core.schema import Account, Ledger
from core.taxpayer import TaxpayerIdentity


IDENTITY = TaxpayerIdentity('91310000ABCDEF1234', '示例私有企业')
PERIODS = ['2025Q1', '2025Q2', '2025Q3', '2025Q4']


def filed(*taxes):
    rows = ['期间,税种,栏位编码,栏位名称,申报金额,纳税人识别号']
    for tax in taxes:
        for i, period in enumerate(PERIODS, 1):
            rows.append(f'{period},{tax},private_key,许可费用,{i * 13457}.00,{IDENTITY.number}')
    return [('私密文件.tax.csv', '\n'.join(rows).encode())]


def decision(field, candidate='c1', explanation='核对许可合同'):
    return Decision(field=field, candidate_id=candidate, confidence=0.83, explanation=explanation)


def accept(payload):
    return {entry['field']: decision(entry['field']) for entry in payload}


def draft(data):
    book = load_workbook(BytesIO(data), data_only=False)
    rows = iter(book.active.values)
    headings = next(rows)
    result = [dict(zip(headings, row)) for row in rows]
    book.close()
    return result


class CustomAITests(unittest.TestCase):
    def setUp(self):
        self.books = [Ledger(period, {'6601': Account('6601', '许可收入', Decimal(0), Decimal(i * 134570))},
                             taxpayer=IDENTITY.fingerprint, taxpayer_identity=IDENTITY)
                      for i, period in enumerate([*PERIODS, '2026Q1', '2026Q2'], 1)]
        self.notes = ReviewNotes.parse([('私密笔记.md', (
            f'不相关的私密正文\n许可费用 核对收据 {IDENTITY.number} {IDENTITY.name} 13457.00 元').encode())])
        self.files = filed('甲税')

    def build(self, reviewer, **options):
        return build_custom_reports(self.files, self.books, IDENTITY.fingerprint, self.notes,
                                    reviewer=reviewer, **options)[0]

    def test_one_call_across_taxes_and_future_periods_with_local_calculation(self):
        self.files = filed('甲税', '乙税')
        reviewer = Mock(side_effect=accept)
        output = self.build(reviewer)
        reviewer.assert_called_once()
        payload, = reviewer.call_args.args
        self.assertEqual(len(payload), 2)
        self.assertEqual(len({e['field'] for e in payload}), 2)
        self.assertEqual({e['tax'] for e in payload}, {'甲税', '乙税'})
        for entry in payload:
            self.assertRegex(entry['field'], r'^[a-z_]*\d+$')
            self.assertEqual(entry['label'], '许可费用')
            self.assertNotIn('notes', entry)
            self.assertFalse(entry['is_ledger_cross_check'])
            self.assertIn('tax_rate_field', entry)
            self.assertEqual(entry['history'], dict(periods=PERIODS, source='ledger', distinct_values=4, zero_periods=0))
            self.assertEqual(entry['candidate_count'], 1)
            candidate, = entry['candidates']
            self.assertEqual(candidate['id'], 'c1')
            self.assertEqual(candidate['errors_cents'], [0] * 4)
            self.assertEqual(Decimal(candidate['max_loo_error']), 0)
            self.assertIn('0.1', candidate['formula'])
            self.assertIn('贷方', str(candidate['sources']))
        text = json.dumps(payload, ensure_ascii=False)
        for secret in ('13457', '672850', '2026Q1', 'private_key', '私密文件', '收据', IDENTITY.name,
                       IDENTITY.fingerprint, IDENTITY.number):
            self.assertNotIn(secret, text)
        self.assertEqual(len(output), 2)
        for name, expected in [('custom_2026Q1.xlsx', 67285), ('custom_2026Q2.xlsx', 80742)]:
            rows = draft(output[name])
            self.assertEqual(len(rows), 2)
            for row in rows:
                self.assertEqual(row['草稿金额'], expected)
                self.assertEqual(row['模型解释'], '核对许可合同')
                self.assertEqual(row['模型置信度'], 0.83)
                self.assertIn('收据', row['复核笔记'])

    def test_history_without_current_still_reviewed_and_opt_in_is_limited(self):
        self.books = self.books[:4]
        reviewer = Mock(side_effect=accept)
        self.assertFalse(self.build(reviewer, share_notes=True))
        reviewer.assert_called_once()
        entry, = reviewer.call_args.args[0]
        hit, = entry['notes']
        self.assertEqual(hit['ref'], 'D1-L2')
        self.assertIn('核对收据', hit['text'])
        for secret in ('13457', '私密正文', '私密笔记', IDENTITY.name, IDENTITY.number):
            self.assertNotIn(secret, str(entry))

    def test_abstention_leaves_blank_and_explains_without_evaluating_text(self):
        def abstain(payload):
            field = payload[0]['field']
            return {field: decision(field, None, '=1+1')}
        for data in self.build(abstain).values():
            row, = draft(data)
            self.assertIsNone(row['草稿金额'])
            self.assertIsNone(row['公式'])
            self.assertIn('模型', row['人工复核原因'])
            self.assertEqual(row['模型解释'], '=1+1')
            self.assertEqual(row['模型置信度'], 0.83)

    def test_review_cannot_override_local_ambiguity_or_missing_source(self):
        self.books[-1] = replace(self.books[-1], accounts={})
        data = self.build(accept)['custom_2026Q2.xlsx']
        self.assertIsNone(draft(data)[0]['草稿金额'])
        for book in self.books[:4]:
            book.accounts['6602'] = replace(book.accounts['6601'], code='6602')
        reviewer = Mock(side_effect=AssertionError('No review on ambiguous candidates'))
        output, notices = build_custom_reports(self.files, self.books, IDENTITY.fingerprint, self.notes,
                                                reviewer=reviewer)
        self.assertEqual(list(output), [])
        self.assertTrue(any('甲税' in n and '季' in n and '候选' in n and '未生成' in n for n in notices))
        reviewer.assert_not_called()
        self.assertIsNone(draft(self.build(None)['custom_2026Q1.xlsx'])[0]['草稿金额'])

    def test_skip_only_unreviewable_tax_and_frequency_groups(self):
        rows = ['期间,税种,栏位编码,栏位名称,申报金额']
        for i, period in enumerate(PERIODS, 1):
            rows.extend([f'{period},甲税,002,无变化,5', f'{period},乙税,001,无变化,5',
                         f'2025M0{i},丙税,001,无变化,5'])
        self.files.append(('more.tax.csv', '\n'.join(rows).encode()))
        self.books.extend(replace(self.books[i - 1], period=f'2025M0{i}') for i in range(1, 6))
        reviewer = Mock(side_effect=accept)
        output, notices = build_custom_reports(self.files, self.books, IDENTITY.fingerprint, self.notes,
                                                reviewer=reviewer)
        reviewer.assert_called_once()
        self.assertEqual(len(reviewer.call_args.args[0]), 1)
        self.assertEqual(set(output), {'custom_2026Q1.xlsx', 'custom_2026Q2.xlsx'})
        rows = draft(output['custom_2026Q1.xlsx'])
        self.assertEqual([row['税种'] for row in rows], ['甲税', '甲税'])
        self.assertEqual([row['草稿金额'] for row in rows], [67285, None])
        for tax, cadence in [('丙税', '月'), ('乙税', '季')]:
            self.assertTrue(any(tax in n and cadence in n and '候选' in n and '未生成' in n for n in notices))

    def test_same_tax_mixed_months_and_quarters_rejected_before_review_or_save(self):
        from core.custom_report import merge_custom_history
        monthly = [('month.tax.csv', '期间,税种,栏位编码,栏位名称,申报金额\n2025M01,甲税,001,金额,100'.encode())]
        reviewer = Mock(side_effect=accept)
        for first, second in ((monthly, self.files), (self.files, monthly)):
            with self.assertRaisesRegex(ValueError, '同一税种.*月报.*季报'):
                merge_custom_history(first, second)
            for mode in (None, reviewer):
                with self.assertRaisesRegex(ValueError, '同一税种.*月报.*季报'):
                    build_custom_reports(first + second, self.books, None, self.notes, reviewer=mode)
        reviewer.assert_not_called()

    def test_invalid_decisions_and_request_failures_propagate(self):
        invalid = [lambda f: None, lambda f: {}, lambda f: {f: None}, lambda f: {f: decision(f).model_dump()},
                   lambda f: {f: decision(f), 'alien': decision('alien')}, lambda f: {f: decision('other')},
                   lambda f: {f: decision(f, 'c2')}, lambda f: {f: decision(f, None, '  ')},
                   lambda f: {f: decision(f).model_copy(update={'confidence': 1.5})}]
        for index, reply in enumerate(invalid):
            with self.subTest(index=index), self.assertRaises(ValueError):
                self.build(lambda payload: reply(payload[0]['field']))
        with self.assertRaisesRegex(ValueError, '请求失败'):
            self.build(Mock(side_effect=ValueError('请求失败')))
