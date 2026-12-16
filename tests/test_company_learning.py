"""Company implementation tests. No real tax data or model endpoint."""
from decimal import Decimal
from io import BytesIO
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from core.autopilot import generate, generate_reviewed, inventory
from core.data_io import LEDGER_COLUMNS, RETURN_COLUMNS
from core.rule_compiler import Decision
from core.schema import FORM_BY_KEY, STAMP, money
from core.workspace import dump_rulebook, parse_rulebook

BASE = 'stamp_goods_base'
DUE = 'stamp_goods_due'
COMPANY = '91310000000000001A'
PERIODS = ('2025Q1', '2025Q2', '2025Q3', '2025Q4', '2026Q1', '2026Q2')
X = (17000, 32000, 85000, 21000, 30000, 12000)
Y = (80000, 64000, 29000, 47000, 120000, 60000)


def upload(i, *, book=True, form=True, delta=0, renamed=False, third=False, codes=('1001', '6001')):
    files = []
    p = PERIODS[i]
    if book:
        values = [(codes[0], '变更科目' if renamed else '协议采购分摊', X[i], 0),
                  (codes[1], '经销合同收入', 0, Y[i]), ('9901', '合同退款', 100 * (i+1), 0)]
        entries = [dict(zip(LEDGER_COLUMNS, (p, *row)), 纳税人识别号=COMPANY) for row in values]
        files.append((f'{p}_账表.json', json.dumps(entries).encode()))
    if form:
        base = X[i] // 10 + Y[i] // 2 - (100 * (i+1) if third else 0)
        values = ((BASE, Decimal(base) + Decimal(delta)), (DUE, money(base * Decimal('0.0003'))))
        entries = [dict(zip(RETURN_COLUMNS, (p, STAMP, key, FORM_BY_KEY[key].label, str(value))),
                        纳税人识别号=COMPANY) for key, value in values]
        files.append((f'{p}_申报.json', json.dumps(entries).encode()))
    return files


def package(**kwargs):
    return [entry for i in range(5) for entry in upload(i, form=i < 4, **kwargs)]


class Consultant:
    model, api_key = 'advisor', 'fake-service-key'

    def __init__(self, weights=(None, None), codes=('1001', '6001')):
        self.weights, self.codes = weights, codes
        self.extractions, self.reviews = [], []
        self.reject = False

    def propose(self, payload):
        from core.proposal_types import Proposal, Term
        self.extractions.extend(payload)
        def suggest(key):
            items = zip((*self.codes, '9901'), ('debit', 'credit', 'debit'), self.weights)
            return Proposal(field=key, terms=[Term(code=c, side=s, weight=w) for c, s, w in items]
                            if key == BASE else [], explanation='按购销合同的分摊口径核实。')
        return {row['field']: suggest(row['field']) for row in payload}

    def review(self, payload):
        self.reviews.extend(payload)
        return {r['field']: Decision(field=r['field'], candidate_id=None if self.reject else 'c1',
                                     confidence=.9, explanation='已核对账务方向，需核实合同。') for r in payload}


def amounts(result):
    return {line.field: line.amount for line in result.run.drafts[-1].draft.lines}


class CompanyLearningTests(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.home = Path(folder.name)
        self.service = Consultant()

    def learn(self, files, **kwargs):
        return generate_reviewed(self.home, files, self.service, **kwargs)

    def test_unknown_coefficients_company_formula_holdout_and_reuse(self):
        result = self.learn(package())
        self.assertTrue(self.service.extractions)
        entry = next(row for row in self.service.extractions if row['field'] == BASE)
        self.assertEqual({'1001', '6001', '9901'}, {x['code'] for x in entry['accounts']})
        body = json.dumps(self.service.extractions, ensure_ascii=False)
        for private in (COMPANY, '17000', '120000', '2026Q1', 'fake-service-key'):
            self.assertNotIn(private, body)
        self.assertEqual(amounts(result)[BASE], Decimal('63000.00'))
        self.assertEqual(amounts(result)[DUE], Decimal('18.90'))
        rule = next(r for r in result.rules[0].rules if r.field == BASE)
        self.assertEqual(rule.formula, 'a_1001_debit * 0.1 + a_6001_credit * 0.5')
        self.assertEqual(len(rule.backtest), 4)
        self.assertTrue(all(c.calculated == c.expected for c in rule.backtest))
        self.assertEqual(parse_rulebook(dump_rulebook(result.rules).encode()), result.rules)
        self.assertEqual(amounts(generate(self.home))[BASE], Decimal('63000.00'))
        self.service.extractions.clear()
        next_run = self.learn(upload(4, book=False) + upload(5, form=False))
        self.assertFalse(self.service.extractions, '已核验的配置应先重放，不必重新提取')
        self.assertEqual(amounts(next_run)[BASE], Decimal('31200.00'))
        self.assertEqual(len(next_run.rules[0].periods), 5)
        self.assertTrue(any('复用' in rec.status for rec in next_run.receipt.mappings))
        from app import _all_reports
        with ZipFile(BytesIO(_all_reports(next_run))) as archive:
            self.assertIn('企业取数配置.json', archive.namelist())
            evidence = archive.read('企业取数配置.json').decode()
            self.assertIn('a_1001_debit', evidence)
            self.assertNotIn(COMPANY, evidence)

    def test_explicit_weights_allow_nonstandard_codes_three_sources_and_notes(self):
        codes = ('1837.91', '7119.03')
        self.service = Consultant(('0.1', '0.5', '-1'), codes)
        note = ('实施.md', '买卖合同计税依据按协议采购和经销收入分摊，并扣除合同退款。'.encode())
        result = self.learn([*package(codes=codes, third=True), note], share_notes=True)
        self.assertEqual(amounts(result)[BASE], Decimal('62500.00'))
        self.assertIn('扣除合同退款', str(self.service.extractions))
        self.assertNotIn('扣除合同退款', result.receipt.model_dump_json())

    def test_both_model_stages_keep_authorized_account_clues_but_hide_money_and_identity(self):
        name = '晨光合成商贸公司'
        files = []
        for filename, data in package():
            if '账表' in filename:
                rows = json.loads(data)
                for row in rows:
                    row['纳税人名称'] = name
                rows[0][LEDGER_COLUMNS[2]] = name + ' 协议采购 76543.21'
                data = json.dumps(rows).encode()
            files.append((filename, data))
        hint = f'买卖合同计税依据按1001科目的10% + 6001科目的50%，{name} 余额76213.02元。'
        result = self.learn(files + [('说明.md', hint.encode())], share_notes=True)
        self.assertEqual(amounts(result)[BASE], Decimal('63000.00'))
        self.learn([], share_notes=True)
        for batch in (self.service.extractions, self.service.reviews):
            for row in (item for item in batch if item['field'] == BASE):
                self.assertIn('1001科目的10% + 6001科目的50%', str(row['notes']))
                for value in (name, '76213', '76543', COMPANY):
                    self.assertNotIn(value, str(row))
        self.assertNotIn(COMPANY, (self.home / 'memory.json').read_text('utf8'))

    def test_alternative_unknown_weight_pair_blocks_a_coincidental_mapping(self):
        files = []
        for name, data in package():
            if '账表' in name:
                rows = json.loads(data)
                twin = rows[0].copy()
                twin[LEDGER_COLUMNS[1]] = '8771'
                twin[LEDGER_COLUMNS[2]] = '另一来源'
                rows.append(twin)
                data = json.dumps(rows).encode()
            files.append((name, data))
        result = self.learn(files)
        self.assertFalse(result.mappings)
        self.assertIn('歧义', str(result.run.notices))
        self.assertTrue(not result.run.drafts or amounts(result)[BASE] is None)

    def test_explicit_weight_duplicate_sources_also_block_even_if_future_balances_diverge(self):
        self.service = Consultant(('0.1', '0.5'))
        files = []
        for name, data in package():
            if '账表' in name:
                rows = json.loads(data)
                twin = rows[0].copy()
                twin[LEDGER_COLUMNS[1]] = '8771'
                twin[LEDGER_COLUMNS[2]] = '另一来源'
                if '2026Q1' in name:
                    twin[LEDGER_COLUMNS[3]] = 12000
                data = json.dumps([*rows, twin]).encode()
            files.append((name, data))
        result = self.learn(files)
        self.assertFalse(result.mappings)
        self.assertIn('歧义', str(result.run.notices))
        self.assertTrue(not result.run.drafts or amounts(result)[BASE] is None)

    def test_conflicting_actual_invalidates_all_outstanding_trials(self):
        self.service = Consultant(('0.1', '0.5'))
        self.learn(upload(0, form=False))
        both = self.learn(upload(1, form=False))
        self.assertEqual(len(both.trials), 2)
        result = self.learn(upload(0, book=False, delta='0.01'))
        self.assertIn('实报不符', str(result.run.notices))
        self.assertFalse(result.trials)
        self.assertFalse(generate(self.home).trials)

    def test_retry_only_revises_failed_rule_once_without_disclosing_values(self):
        self.service = Consultant(('1',))
        first_pass = self.service.propose
        def revise(rows):
            if self.service.extractions:
                self.assertEqual([r['field'] for r in rows], [BASE])
                self.assertIn('未通过', rows[0]['history']['feedback'])
                self.assertEqual(rows[0]['history']['previous_terms'][0]['code'], '1001')
                for private in ('41700', '17000', '24700', '2026Q1', COMPANY):
                    self.assertNotIn(private, str(rows))
                self.service.weights = (None, None)
            return first_pass(rows)
        self.service.propose = revise
        result = self.learn(package())
        self.assertEqual(len(self.service.extractions), 2)
        self.assertEqual(amounts(result)[BASE], Decimal('63000.00'))
        self.assertIn('修正', result.mappings[0].status)
        self.assertIn('修正', str(result.run.notices))

    def test_model_may_not_keep_guessing_after_a_failed_revision(self):
        self.service = Consultant(('1',))
        result = self.learn(package())
        self.assertEqual(len(self.service.extractions), 2)
        self.assertFalse(result.mappings)
        self.assertTrue(not result.run.drafts or amounts(result)[BASE] is None)

    def test_large_chart_is_screened_in_bounded_pages_and_reunited_before_fitting(self):
        files = []
        for filename, data in package():
            if '账表' in filename:
                rows = json.loads(data)
                for i in range(380):
                    extra = rows[0].copy()
                    extra[LEDGER_COLUMNS[1]] = str(2000 + i)
                    extra[LEDGER_COLUMNS[2]] = '合成无关科目'
                    extra[LEDGER_COLUMNS[3]] = 100 + i
                    rows.append(extra)
                data = json.dumps(rows).encode()
            files.append((filename, data))
        from core.proposal_types import Proposal, Term
        batches = []
        def choose(rows):
            self.assertLessEqual(len(rows), 8)
            self.assertLessEqual(len(json.dumps(rows, ensure_ascii=False, separators=(',', ':')).encode()), 24000)
            entry, = rows
            codes = {a['code'] for a in entry['accounts']}
            batches.append(codes)
            terms = [Term(code=code, side=side, weight=None) for code, side in
                     [('1001', 'debit'), ('6001', 'credit')] if code in codes]
            return {BASE: Proposal(field=BASE, terms=terms, explanation='建议核实合同来源。')}
        self.service.propose = choose
        result = self.learn(files)
        self.assertGreater(len(batches), 2)
        self.assertEqual(batches[-1], {'1001', '6001'})
        self.assertEqual(amounts(result)[BASE], Decimal('63000.00'))

    def test_sdk_receives_source_choices_without_balances(self):
        from test_model_service import endpoint
        with endpoint() as (service, requests):
            result = generate_reviewed(self.home, package(), service)
        self.assertEqual(amounts(result)[BASE], Decimal('63000.00'))
        self.assertEqual(amounts(result)[DUE], Decimal('18.90'))
        contents = [request['messages'][-1]['content'] for _, _, request in requests]
        for private in (COMPANY, '17000', '120000', '2026Q1'):
            self.assertNotIn(private, str(contents))
        self.assertIn('company_proposal', str(contents))

    def test_wrong_cent_and_review_refusal_do_not_set_a_tax_base(self):
        self.service = Consultant(('0.1', '0.5'))
        files = [entry for i in range(5) for entry in upload(i, form=i < 4, delta='0.01' if i == 1 else 0)]
        first = self.learn(files)
        self.assertTrue(self.service.extractions)
        self.assertTrue(not first.run.drafts or amounts(first)[BASE] is None)
        self.assertIn('2025Q2', str(first.run.notices))
        self.home = self.home / 'refused'
        self.service.reject = True
        result = self.learn(package())
        self.assertTrue(not result.run.drafts or amounts(result)[BASE] is None)
        self.assertFalse(any(r.field == BASE for rules in result.rules for r in rules.rules))

    def test_drift_or_modified_formula_blocks_automatic_use(self):
        result = self.learn(package())
        self.assertTrue(result.run.drafts)
        rule = next(r for r in result.rules[0].rules if r.field == BASE)
        rule.formula += ' + 1'
        with self.assertRaises(ValueError):
            dump_rulebook(result.rules)
        next_run = self.learn(upload(5, form=False, renamed=True))
        self.assertIsNone(amounts(next_run)[BASE])
        self.assertIsNone(amounts(next_run)[DUE])

    def test_ledger_only_trial_verified_against_actuals_and_promoted_after_four(self):
        self.service = Consultant(('0.1', '0.5'))
        first = self.learn(upload(0, form=False))
        self.assertFalse(first.rules or first.run.drafts)
        trial, = first.trials
        self.assertEqual(trial.amount, Decimal('41700.00'))
        self.assertIn('未经历史验证', trial.status)
        self.assertEqual(inventory(self.home).counts[1], 0)
        second = self.learn(upload(0, book=False) + upload(1, form=False))
        self.assertIn('实报吻合', str(second.run.notices))
        self.assertEqual([t.period for t in second.trials], ['2025Q2'])
        self.assertFalse(second.rules)
        confirmed = self.learn(upload(1, book=False) + upload(2) + upload(3) + upload(4, form=False))
        self.assertEqual(amounts(confirmed)[BASE], Decimal(63000))
        self.assertFalse(confirmed.trials)

    def test_trial_disagreement_and_extraction_failure(self):
        self.service = Consultant(('0.1', '0.5'))
        self.learn(upload(0, form=False))
        result = self.learn(upload(0, book=False, delta='0.01') + upload(1, form=False))
        self.assertFalse(result.trials or result.run.drafts)
        self.assertIn('实报不符', str(result.run.notices))
        self.assertIn('0.01', str(result.run.notices))
        old = inventory(self.home)
        def unavailable(_):
            raise ValueError('模型提取失败')
        self.service.propose = unavailable
        with self.assertRaisesRegex(ValueError, '模型提取失败'):
            self.learn(upload(2) + upload(3) + upload(1, book=False))
        self.assertEqual(old, inventory(self.home))
