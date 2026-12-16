import unittest
from copy import deepcopy


COMPANY = '星辰模拟商店'
PRIVATE = '620000000000001'
OTHER = '620000000000002'


class ReviewRedactionTests(unittest.TestCase):
    def test_aliases_preserve_formula_sources_and_diagnostic_metadata(self):
        from core.review_redaction import sanitize_review
        left, right = f'a_{PRIVATE}_debit', f'a_{OTHER}_debit'
        payload = [{'field': 'stamp_goods_base', 'label': f'{COMPANY} 买卖合同 123,456.78',
                    'tax': '印花税', 'history': {'periods': ['2025Q1']},
                    'previous': {'candidate_id': 'c1', 'through': '2025Q1'},
                    'candidates': [
                        {'id': 'c1', 'formula': f'({left} - {right}) * 0.025 + a_1001_02_credit',
                         'sources': {left: f'{PRIVATE} {COMPANY} 收入 47,108.66 · 借方',
                                     right: f'{OTHER} 扣除项 · 借方',
                                     'a_1001_02_credit': '1001.02 银行 7123 · 贷方'},
                         'errors_cents': [-1, 0, 2], 'max_loo_error': '0.02'},
                        {'id': 'c2', 'formula': right, 'sources': {right: '退款'}}]}]
        original = deepcopy(payload)
        result = sanitize_review(payload, {'', COMPANY})
        self.assertEqual(original, payload)
        for secret in (PRIVATE, OTHER, COMPANY, '123', '456', '47,108', '7123'):
            self.assertNotIn(secret, str(result))
        for key in ('field', 'tax', 'history', 'previous'):
            self.assertEqual(payload[0][key], result[0][key])
        first, second = result[0]['candidates']
        for key in ('id', 'errors_cents', 'max_loo_error'):
            self.assertEqual(payload[0]['candidates'][0][key], first[key])
        a, b, c = first['sources']
        self.assertEqual('a_1001_02_credit', c)
        self.assertIn('1001.02 银行', first['sources'][c])
        self.assertEqual(f'({a} - {b}) * 0.025 + {c}', first['formula'])
        self.assertEqual(b, second['formula'])
        self.assertEqual([b], list(second['sources']))

    def test_notes_separate_known_account_hints_from_money(self):
        from core.review_redaction import sanitize_review
        note = (f'{COMPANY} 1001 × 10% + 6001 × 50% 取科目 1122.03，'
                f'余额1001元，6001.23元，未知科目7456，{PRIVATE}，81,245.33元，费用7.5％，'
                '单列科目6001元，金额1001 × 10%')
        payload = [{'field': 'stamp_goods_base', 'label': '买卖合同', 'tax': '印花税',
                    'notes': [{'ref': 'D1-L5', 'text': note}],
                    'candidates': [{'id': 'c1', 'formula': 'a_1001_debit + a_6001_credit + a_1122_03_debit',
                                    'sources': {'a_1001_debit': '采购', 'a_6001_credit': '收入',
                                                'a_1122_03_debit': '应收'}}]}]
        safe, = sanitize_review(payload, {COMPANY})[0]['notes']
        self.assertEqual('D1-L5', safe['ref'])
        for clue in ('1001 × 10% + 6001 × 50%', '取科目 1122.03', '7.5％'):
            self.assertIn(clue, safe['text'])
        for secret in ('1001元', '6001.23', '7456', PRIVATE, COMPANY, '245', '81', '6001元', '金额1001'):
            self.assertNotIn(secret, safe['text'])

    def test_note_redactor_handles_chinese_allocation_instructions(self):
        from core.review_redaction import redact_note
        known = {'1001', '6001', '1122.03'}
        for clue in ('1001科目的10% + 6001科目的50%', '1001借方的10% + 6001贷方的50%',
                     '1001 × 10% + 6001 × 50%', '取科目 1122.03', '1122.03 借方的 0.5％'):
            with self.subTest(clue=clue):
                self.assertEqual(clue, redact_note(clue, known))
        text = '*** 金额1001元，1001借方的999元，6001科目的3500元，7777贷方的50%，8888科目的10%'
        self.assertEqual('*** 金额***元，***借方的***元，***科目的***元，***贷方的50%，***科目的10%',
                         redact_note(text, known))

    def test_custom_redaction_is_stable(self):
        from core.review_redaction import sanitize_review
        payload = [{'field': 'custom_1', 'label': '***分摊 50%', 'tax': '***税',
                    'candidates': [{'id': 'c1', 'formula': 'a_masked1_credit * 0.5',
                                    'sources': {'a_masked1_credit': '*** 应收 · 贷方发生额'}}],
                    'notes': [{'ref': 'D1-L1', 'text': '*** 采购分摊 50%'}]}]
        self.assertEqual(payload, sanitize_review(deepcopy(payload), {COMPANY}))
