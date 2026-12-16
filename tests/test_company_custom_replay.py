"""Read-only replay of accepted custom mappings in a synthetic workspace."""
from io import BytesIO
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import load_workbook

from core.autopilot import Memory, generate, generate_reviewed
from core.custom_report import build_custom_reports
from core.data_io import LEDGER_COLUMNS
from core.proposal_types import Proposal, Term
from core.rule_compiler import Decision


def files():
    rows = ['期间,税种,栏位编码,栏位名称,申报金额']
    books = []
    for i, credit in enumerate((2000, 3500, 2700, 6000, 4000), 1):
        period = f'2025Q{i}' if i <= 4 else '2026Q1'
        for entry in [('9107.02', '材料成本', i * 1010, 0), ('7303', '专用收入', 0, credit)]:
            books.append(dict(zip(LEDGER_COLUMNS, [period, *entry])))
        if i <= 4:
            rows.append(f'{period},甲税,mix,综合计费,{i * 101 + credit // 2}')
            rows.append(f'{period},甲税,single,单项材料,{i * 1010}')
    return [('表.tax.csv', '\n'.join(rows).encode()), ('账.json', json.dumps(books).encode())]


class Reviewer:
    model, api_key = 'simulated', 'local-only'

    def propose(self, payload):
        items = [Term(code='9107.02', side='debit', weight='0.1'), Term(code='7303', side='credit', weight='0.5')]
        direct = [Term(code='9107.02', side='debit', weight='1')]
        return {r['field']: Proposal(field=r['field'], terms=items if r['label'] == '综合计费' else direct,
                                     explanation='按材料与收入核实') for r in payload}

    def review(self, payload):
        return {r['field']: Decision(field=r['field'], candidate_id='c1' if r['label'] == '综合计费' else None,
                                     confidence=.9, explanation='核对合同') for r in payload}


def read(output):
    book = load_workbook(BytesIO(output['custom_2026Q1.xlsx']))
    try:
        rows = {row[2]: row for row in list(book.active.values)[1:]}
        return rows, [row[-1] for row in list(book['历史回测'].values)[1:] if row[1] == 'mix']
    finally:
        book.close()


class CustomReplayTests(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.home = Path(folder.name)
        self.initial = generate_reviewed(self.home, files(), Reviewer())
        self.memory = Memory.model_validate_json((self.home / 'memory.json').read_bytes())
        self.assertEqual(['mix'], [r.field for r in self.memory.mappings])

    def build(self, mappings, **kwargs):
        memory = self.memory
        output, _ = build_custom_reports(memory.custom_files(), memory.ledgers, None, memory.notes(),
                                          replay_mappings=mappings, **kwargs)
        return read(output)

    def test_open_saved_workspace_replays_exact_mapping_without_reselecting_rejected_field(self):
        with patch('core.discovery._suggest', side_effect=AssertionError('读档不应发起模型请求')):
            replay = generate(self.home)
        rows, differences = read(replay.custom)
        self.assertEqual(rows['mix'][4], 2505)
        self.assertEqual(rows['mix'][6], read(self.initial.custom)[0]['mix'][6])
        self.assertEqual(differences, [0, 0, 0, 0])
        self.assertIsNone(rows['single'][4])
        self.assertIsNone(rows['single'][6])
        self.assertEqual(self.initial.revision, replay.revision)

    def test_rejected_workspace_never_selects_local_or_older_rules_on_reopen(self):
        class RejectAll(Reviewer):
            def review(self, payload):
                return {r['field']: Decision(field=r['field'], candidate_id=None,
                                             confidence=.9, explanation='全部留空') for r in payload}

        for prior in (False, True):
            with self.subTest(previously_accepted=prior):
                home = self.home if prior else self.home / 'first-rejection'
                rejected = generate_reviewed(home, [] if prior else files(), RejectAll())
                self.assertEqual(rejected.reviewed, 2)
                with patch('core.discovery._suggest', side_effect=AssertionError('只读重放不得重新提取')):
                    replay = generate(home)
                self.assertEqual(rejected.revision, replay.revision)
                for output in (rejected.custom, replay.custom):
                    rows, _ = read(output)
                    for key in ('single', 'mix'):
                        self.assertIsNone(rows[key][4], key)
                        self.assertIsNone(rows[key][6], key)

    def test_explicit_strict_replay_distinguishes_empty_review_from_old_workspace(self):
        rows, _ = self.build((), strict_replay=True)
        self.assertIsNone(rows['single'][4])
        self.assertIsNone(rows['mix'][4])

    def test_revalidate_every_period_and_never_substitute_a_local_match(self):
        self.memory.custom = [text.replace('1952.00', '1952.01') for text in self.memory.custom]
        with self.assertRaisesRegex(ValueError, '2025Q2.*0.01'):
            self.build(self.memory.mappings)

    def test_match_tax_field_and_frequency_before_offline_replay(self):
        record, = self.memory.mappings
        for change in ({'tax': '乙税'}, {'periods': ['2025M01']}, {'field': 'other'}):
            with self.subTest(change=change):
                rows, _ = self.build([record.model_copy(update=change)])
                self.assertIsNone(rows['mix'][4])
                self.assertIsNone(rows['single'][4])

    def test_old_workspace_and_explicit_reviewer_keep_local_candidates(self):
        rows, _ = self.build(())
        self.assertEqual(rows['single'][4], 5050)
        rows, _ = self.build(self.memory.mappings, reviewer=Reviewer().review)
        self.assertIsNone(rows['mix'][4])
        self.assertEqual(rows['single'][-2], '核对合同')
