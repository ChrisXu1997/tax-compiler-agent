import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from core.autopilot import generate, generate_reviewed, inventory, record_feedback
from core.rule_compiler import Decision
from mock_data_generator import automatic_example


class Reviewer:
    model = 'review-v1'
    api_key = 'not-a-real-key'

    def __init__(self):
        self.calls = []

    def propose(self, payload):
        from test_model_service import example_proposals
        return example_proposals(payload)

    def review(self, payload):
        self.calls.extend(payload)
        return {row['field']: Decision(field=row['field'], candidate_id=row['candidates'][0]['id'],
                                       confidence=0.9, explanation='本期复核方向一致') for row in payload}


class ProductionTests(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.home = Path(folder.name)
        self.files = [('history.zip', automatic_example())]
        self.model = Reviewer()

    def run_ai(self, files=None, **kwargs):
        return generate_reviewed(self.home, files or [], self.model, **kwargs)

    def test_requires_model_and_never_falls_back(self):
        with self.assertRaisesRegex(ValueError, 'API'):
            generate_reviewed(self.home, self.files, None)
        with patch.object(self.model, 'review', side_effect=ValueError('模型异常')):
            with self.assertRaisesRegex(ValueError, '模型异常'):
                self.run_ai(self.files)
        self.assertFalse((self.home / 'memory.json').exists())

    def test_both_paths_are_reviewed_and_no_secrets_saved(self):
        with patch('core.rule_compiler._offline_decisions', side_effect=AssertionError):
            result = self.run_ai(self.files)
        self.assertEqual(result.rules[0].compiler, 'llm:review-v1')
        self.assertEqual(result.run.drafts[0].draft.period, '2026Q1')
        self.assertTrue(result.custom)
        fields = {x['field'] for x in self.model.calls}
        self.assertIn('vat_service_sales', fields)
        self.assertTrue(any(x.startswith('custom_') for x in fields))
        self.assertFalse(any('notes' in x for x in self.model.calls))
        self.assertNotIn(self.model.api_key, (self.home / 'memory.json').read_text('utf8'))
        self.assertEqual(inventory(self.home).revision, result.revision)
        self.model.calls.clear()
        self.run_ai(share_notes=True)
        self.assertTrue(any('notes' in x for x in self.model.calls))

    def test_offline_history_cannot_skip_model_after_reopening(self):
        old = generate(self.home, self.files)
        new = self.run_ai()
        self.assertTrue(self.model.calls)
        self.assertNotEqual(new.rules[0].compiler, old.rules[0].compiler)
        self.assertEqual(new.counts, old.counts)

    def test_stale_request_and_late_error_roll_back_whole_import(self):
        original = self.run_ai(self.files)
        with self.assertRaisesRegex(ValueError, '已经更新'):
            self.run_ai(expected='stale')
        original_review = self.model.review
        def failed(payload):
            if payload[0]['field'].startswith('custom_'):
                raise ValueError('附表审阅失败')
            return original_review(payload)
        self.model.review = failed
        with self.assertRaisesRegex(ValueError, '附表审阅失败'):
            self.run_ai([('change.txt', '新补充材料'.encode())])
        self.assertEqual(original.revision, inventory(self.home).revision)

    def test_feedback_retained_without_automatic_network_or_recalculation(self):
        result = self.run_ai(self.files)
        item = result.run.drafts[0].draft
        line = next(x for x in item.lines if not x.audit and x.amount is not None)
        self.model.calls.clear()
        with patch('core.autopilot._learn', side_effect=AssertionError):
            record_feedback(self.home, result.revision, item.period, line, '12', '需核实合同', '仅当期')
        self.assertEqual(inventory(self.home).feedback_count, 1)
        self.assertFalse(self.model.calls)
        with self.assertRaisesRegex(ValueError, '已经更新'):
            record_feedback(self.home, result.revision, item.period, line, '12', '核实', '长期建议')

    def test_incomplete_history_saved_without_call_or_reports(self):
        result = self.run_ai([('notes.txt', '服务等销售额应核实'.encode())])
        self.assertFalse(result.run.drafts or result.custom or self.model.calls)
        self.assertEqual(inventory(self.home).counts, (0, 0, 1))

    def test_large_feedback_archive_and_recency(self):
        from core.autopilot import Memory
        from core.schema import FORM_BY_KEY
        entries = [f'[仅当期] 金额 {i}\n[长期建议] vat_service_sales {i} ' + '核实' * 53 + '\n'
                   for i in range(500)]
        notes = Memory(feedback=entries).notes()
        self.assertEqual(len(notes.lines), 500)
        self.assertIn('499', notes.search(FORM_BY_KEY['vat_service_sales'], [])[0]['text'])

    def test_model_abstention_cannot_be_replaced_by_matching_ledger_prefixes(self):
        from core.proposal_types import Proposal
        self.model.propose = lambda rows: {row['field']: Proposal(field=row['field'], terms=[],
                                         explanation='无法确认口径') for row in rows}
        result = self.run_ai(self.files)
        self.assertFalse(result.mappings or result.custom)
        excluded = {'stamp_goods_base', 'vat_service_sales', 'vat_goods_sales'}
        self.assertFalse(excluded & {rule.field for group in result.rules for rule in group.rules})
        self.assertIn('无法确认口径', str(result.run.notices))

    def test_missing_standard_evidence_is_not_covered_by_custom_review(self):
        from core.proposal_types import Proposal
        propose = self.model.propose
        def custom_only(rows):
            return {k: (v if k.startswith('custom_') else Proposal(field=k, terms=[], explanation='依据不足'))
                    for k, v in propose(rows).items()}
        with patch('core.rule_compiler.find_candidates', return_value=([], {})), \
                patch.object(self.model, 'propose', side_effect=custom_only):
            result = self.run_ai(self.files)
        self.assertFalse(result.run.drafts)
        self.assertTrue(result.custom)
        self.assertIn('没有可审阅', str(result.run.notices))

    def test_sdk_round_trip_and_both_report_types(self):
        from test_model_service import endpoint
        with endpoint() as (service, requests):
            result = generate_reviewed(self.home, self.files, service, share_notes=True)
        rows = [row for _, _, request in requests for row in json.loads(request['messages'][-1]['content'])]
        sent = [row for row in rows if 'candidates' in row]
        self.assertEqual({r['field'] for r in rows if 'accounts' in r},
                         {'stamp_goods_base', 'vat_goods_sales', 'vat_service_sales', 'custom_1'})
        self.assertEqual(len(result.mappings), 4)
        self.assertEqual(result.reviewed, len(sent))
        self.assertTrue(all(len(json.loads(r['messages'][-1]['content'])) <= 8 for _, _, r in requests))
        self.assertTrue(any('notes' in row for row in sent))
        self.assertTrue(result.run.drafts and result.custom)

    def test_review_receipt_survives_reopen_and_excludes_notes_and_key(self):
        from app import _all_reports
        from io import BytesIO
        from zipfile import ZipFile
        private = '核对特有合同内容'
        result = self.run_ai([*self.files, ('history.txt', f'vat_service_sales {private}'.encode())], share_notes=True)
        with ZipFile(BytesIO(_all_reports(result))) as archive:
            receipt = archive.read('模型审阅记录.json').decode()
        self.assertNotIn(private, receipt)
        self.assertNotIn(self.model.api_key, receipt)
        audit = json.loads(receipt)
        self.assertEqual(audit['model'], self.model.model)
        self.assertEqual(len(audit['decisions']), result.reviewed)
        self.assertEqual(inventory(self.home).last_model, self.model.model)
        self.assertTrue(audit['share_notes'])
        self.assertEqual(len(audit['prompt_sha256']), 64)

    def test_bad_candidate_cannot_enter_memory(self):
        review = self.model.review
        def unknown(payload):
            decisions = review(payload)
            key = next(iter(decisions))
            decisions[key] = decisions[key].model_copy(update={'candidate_id': 'missing'})
            return decisions
        self.model.review = unknown
        with self.assertRaisesRegex(ValueError, '候选'):
            self.run_ai(self.files)
        self.assertEqual(inventory(self.home).revision, '')
