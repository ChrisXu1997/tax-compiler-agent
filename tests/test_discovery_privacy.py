"""Exercise the real discovery boundary with in-memory ledgers and a local proposer."""
from decimal import Decimal
from io import BytesIO
import unittest
from unittest.mock import Mock

from openpyxl import load_workbook

from core.custom_report import build_custom_reports
from core.discovery import Discovery
from core.proposal_types import Proposal, Term
from core.review_notes import ReviewNotes
from core.rule_compiler import Decision
from core.schema import Account, FORM_BY_KEY, FieldSpec, Ledger
from core.taxpayer import TaxpayerIdentity


IDENTITY = TaxpayerIdentity('91310000ABCDEF1234', '仿真企业')
LONG = '98765432101'
OTHER = '98765432102'
KEY = 'private_field'
LABEL = '综合计费 仿真企业 76543.21'
TAX = '仿真企业 附加费'
TARGETS = (1101, 1952, 1653, 3404)


class DiscoveryPrivacyTests(unittest.TestCase):
    def setUp(self):
        self.books = [Ledger(period, {
            '9107.02': Account('9107.02', '材料成本', Decimal(i * 1010), Decimal(0)),
            LONG: Account(LONG, '仿真企业 专用收入 76543.21', Decimal(0), Decimal(value)),
            OTHER: Account(OTHER, '不相关业务', Decimal(0), Decimal(i * 100)),
        }, taxpayer=IDENTITY.fingerprint, taxpayer_identity=IDENTITY)
            for i, (period, value) in enumerate(zip(('2025Q1', '2025Q2', '2025Q3', '2025Q4', '2026Q1'),
                                                    (2000, 3500, 2700, 6000, 4000)), 1)]
        self.notes = ReviewNotes.parse([('私密笔记.md', (
            f'{LABEL} 按 10% 与 50.25％ 分摊，金额 1,234.56 元 {IDENTITY.number} {KEY}').encode())])

    def test_custom_aliases_restore_local_rule_and_reuse_without_resending(self):
        def propose(batch):
            entry, = batch
            self.assertNotIn('notes', entry)
            for secret in (IDENTITY.name, LONG, OTHER, KEY, '76543', '1101', '2026Q1', '私密笔记'):
                self.assertNotIn(secret, str(batch))
            accounts = entry['accounts']
            self.assertEqual(len({r['code'] for r in accounts}), 3)
            self.assertIn('9107.02', {r['code'] for r in accounts})
            alias, = [r['code'] for r in accounts if '专用收入' in r['name']]
            terms = [Term(code='9107.02', side='debit', weight='0.1'), Term(code=alias, side='credit', weight='0.5')]
            return {entry['field']: Proposal(field=entry['field'], terms=terms, explanation='按材料和专用收入分摊')}

        def approve(batch):
            entry, = batch
            self.assertNotIn('notes', entry)
            field = entry['field']
            return {field: Decision(field=field, candidate_id='c1', confidence=0.8, explanation='审核通过')}

        rows = ['期间,税种,栏位编码,栏位名称,申报金额']
        rows.extend(f'{book.period},{TAX},{KEY},{LABEL},{amount}' for book, amount in zip(self.books, TARGETS))
        files = [('历史.tax.csv', '\n'.join(rows).encode())]
        previous = []
        for suggest in (Mock(side_effect=propose), Mock(side_effect=AssertionError('不可再次发送'))):
            discovery = Discovery(suggest, ReviewNotes(), previous, [])
            output, _ = build_custom_reports(files, self.books, IDENTITY.fingerprint, self.notes,
                                             discovery=discovery, reviewer=approve)
            self.assertEqual(suggest.call_count, 0 if previous else 1)
            record, = previous = discovery.confirmed
            self.assertEqual((record.field, record.tax, record.label), (KEY, TAX, LABEL))
            self.assertIn(f'a_{LONG}_credit', record.sources)
            workbook = load_workbook(BytesIO(output['custom_2026Q1.xlsx']))
            try:
                self.assertEqual(workbook.active['E2'].value, 2505)
                self.assertEqual([row[-1] for row in list(workbook['历史回测'].values)[1:]], [0] * 4)
            finally:
                workbook.close()

    def test_shared_notes_also_protect_field_codes_during_final_review(self):
        def suggest(payload):
            entry, = payload
            field = entry['field']
            term = Term(code='9107.02', side='debit', weight='0.1')
            return {field: Proposal(field=field, terms=[term], explanation='材料分摊')}

        def review(payload):
            entry, = payload
            note, = entry['notes']
            self.assertNotIn(KEY, str(payload))
            self.assertIn('10%', note['text'])
            self.assertNotIn('1,234', note['text'])
            field = entry['field']
            return {field: Decision(field=field, candidate_id='c1', confidence=0.8, explanation='确认')}

        rows = ['期间,税种,栏位编码,栏位名称,申报金额']
        rows.extend(f'{book.period},{TAX},{KEY},{LABEL},{i * 101}' for i, book in enumerate(self.books[:4], 1))
        discovery = Discovery(suggest, self.notes, [], [])
        build_custom_reports([('历史.tax.csv', '\n'.join(rows).encode())], self.books, IDENTITY.fingerprint,
                             self.notes, discovery=discovery, reviewer=review, share_notes=True)
        self.assertEqual(len(discovery.confirmed), 1)

    def test_authorized_note_preserves_shares_and_hides_private_text(self):
        def propose(batch):
            self.assertEqual(len(batch), 2)
            fields = {entry['field'] for entry in batch}
            self.assertEqual(len(fields), 2)
            self.assertIn('vat_goods_sales', fields)
            self.assertNotIn(KEY, fields)
            entry, = [row for row in batch if row['field'] != 'vat_goods_sales']
            note, = entry['notes']
            for value in ('10%', '50.25%', '分摊'):
                self.assertIn(value, note['text'])
            for secret in (KEY, IDENTITY.name, IDENTITY.number, LONG, OTHER, '76543', '1,234', '私密笔记'):
                self.assertNotIn(secret, str(batch))
            return {field: Proposal(field=field, terms=[], explanation='不确定') for field in fields}

        discovery = Discovery(propose, self.notes, [], [])
        specs = [FieldSpec(KEY, LABEL, TAX), FORM_BY_KEY['vat_goods_sales']]
        targets = {spec.key: tuple(map(Decimal, TARGETS)) for spec in specs}
        self.assertEqual(discovery.discover(specs, self.books[:-1], targets), {})
