"""企业取数配置与未验证试算的工作台契约。

用 core 的真实类型（Generation / Receipt / MappingRecord / Trial / FilingRun / Draft）
直接驱动 app.py，约束三件事：
1. 企业取数配置.json 只含映射记录，不含税号、原始金额与笔记原文；
2. 未验证试算仅在页面展示，与正式草稿分节，且绝不进入下载包；
3. 隐私文案声明金额默认不发送、笔记须单独勾选。
"""
import json
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from contextlib import ExitStack
from unittest.mock import patch
from zipfile import ZipFile

from streamlit.testing.v1 import AppTest

from core.autopilot import Generation, Inventory, Receipt, ReviewItem
from core.discovery import MappingRecord, Trial
from core.filing_workflow import FilingDraft, FilingRun
from core.review_notes import ReviewNotes
from core.schema import SCHEMA_VERSION, RuleSet
from core.tax_executor import Draft, Line, SourceValue

PROJECT_DIR = Path(__file__).resolve().parents[1]
TAX_ID = '91310000100000000X'
NOTE_TEXT = '本行笔记原文包含私密薪酬结构'
TRIAL_AMOUNT = Decimal('83650.42')
REVISION = 'rev-1'


def mapping_sample() -> MappingRecord:
    return MappingRecord(tax='增值税', field='vat_service_sales', label='应税服务收入',
                         formula='(D1)*0.10+(D2)*0.50', status='已验证',
                         periods=['2025Q1', '2025Q2', '2025Q3', '2025Q4'],
                         sources={'D1': '1001 应收账款 · 借方', 'D2': '6001 主营业务收入 · 贷方'},
                         weights={'D1': Decimal('0.10'), 'D2': Decimal('0.50')},
                         explanation='服务收入按应收借方与主营贷方加权取数。')


def trial_sample() -> Trial:
    return Trial(tax='印花税', field='stamp_duty_base', label='应税凭证金额（试算）',
                 formula='(D1)*0.10', amount=TRIAL_AMOUNT, period='2026Q1',
                 status='未经历史回测验证',
                 sources={'D1': '6001 主营业务收入 · 贷方'}, weights={'D1': Decimal('1')})


def rules_sample() -> RuleSet:
    return RuleSet(schema_version=SCHEMA_VERSION, compiler='工作台契约测试',
                   periods=['2025Q1', '2025Q2', '2025Q3', '2025Q4'],
                   account_catalog={'6001': '主营业务收入'}, burden_threshold=Decimal('0.1'),
                   historical_tax_burden={'增值税': Decimal('0.0300')},
                   rules=[], unresolved_fields=[], source_layouts=[])


def draft_sample() -> Draft:
    line = Line(field='vat_service_sales', label='应税服务收入', tax='增值税', audit=False,
                amount=Decimal('1000.00'), formula='(D1)*0.10', tax_rate=None, confidence=0.9,
                explanation='沿用历史验证公式。',
                sources=(SourceValue(ref='D1', label='6001 主营业务收入 · 贷方',
                                     amount=Decimal('10000.00')),), status='已计算')
    return Draft(period='2026Q1', rule_digest='ab' * 32, lines=[line], revenue=Decimal('1000.00'),
                 tax_burden={'增值税': Decimal('0.0300')}, alerts=[],
                 ledger_periods=('2025Q1', '2025Q4'))


def receipt_sample(mappings=()) -> Receipt:
    return Receipt(reviewed_at='2026-12-16 12:00', model='fin-review', prompt_sha256='ab' * 32,
                   share_notes=False,
                   decisions=[ReviewItem(tax='增值税', field='vat_service_sales', label='应税服务收入',
                                         candidate_id=None, confidence=0.92,
                                         explanation='候选公式经历史回测一致。')],
                   mappings=list(mappings))


def generation_sample(*, drafts=(), custom=None, mappings=(), trials=()) -> Generation:
    run = FilingRun(drafts=tuple(
        FilingDraft(draft=draft, rules=rules_sample()) if isinstance(draft, Draft) else draft
        for draft in drafts), notices=())
    return Generation(run=run, rules=(rules_sample(),), custom=custom or {}, counts=(4, 4, 1),
                      revision=REVISION, feedback=(), notes=ReviewNotes(),
                      receipt=receipt_sample(mappings), mappings=tuple(mappings), trials=tuple(trials))


def legacy_generation(result: Generation) -> Generation:
    """历史会话里反序列化出的旧 Generation：缺少 mappings / trials 属性。"""
    legacy = object.__new__(Generation)
    legacy.__dict__.update(result.__dict__)
    legacy.__dict__.pop('mappings', None)
    legacy.__dict__.pop('trials', None)
    return legacy


class CompanyUiTests(unittest.TestCase):
    def bootstrap(self):
        stack = ExitStack()
        self.addCleanup(stack.close)
        root = Path(stack.enter_context(TemporaryDirectory()))
        stack.enter_context(patch('core.workspace.WORKSPACE_ROOT', root))
        from core.model_service import ModelService
        stack.enter_context(patch.object(ModelService, 'from_env',
                                         return_value=ModelService('dummy-server-key', 'fin-review')))
        summary = Inventory(revision=REVISION, counts=(4, 4, 1), feedback_count=0, custom_count=0,
                            pending=(), last_model=None, reviewed_at=None)
        stack.enter_context(patch('core.autopilot.inventory', return_value=summary))
        app = AppTest.from_file(str(PROJECT_DIR / 'app.py'), default_timeout=15).run()
        self.assertFalse(app.exception)
        return app

    def render(self, result):
        app = self.bootstrap()
        app.session_state['result'] = result
        app.session_state['stamp'] = ('2026-12-16 12:00', 'fin-review', False)
        app.run()
        self.assertFalse(app.exception)
        return app

    def test_config_export_contains_mappings_but_no_private_data(self):
        from app import _all_reports
        result = generation_sample(mappings=(mapping_sample(),), trials=(trial_sample(),))
        with ZipFile(BytesIO(_all_reports(result))) as archive:
            names = archive.namelist()
            self.assertIn('企业取数配置.json', names)
            entries = {name: archive.read(name).decode('utf8') for name in names}
        config = json.loads(entries['企业取数配置.json'])
        self.assertEqual(len(config['mappings']), 1)
        entry = config['mappings'][0]
        self.assertEqual(entry['field'], 'vat_service_sales')
        self.assertEqual(entry['formula'], '(D1)*0.10+(D2)*0.50')
        self.assertEqual(entry['periods'], ['2025Q1', '2025Q2', '2025Q3', '2025Q4'])
        self.assertIn('1001 应收账款 · 借方', entry['sources']['D1'])
        for name, text in entries.items():
            self.assertNotIn(TAX_ID, text, name)
            self.assertNotIn(NOTE_TEXT, text, name)
            self.assertNotIn('83650', text, name)

    def test_legacy_generation_keeps_archive_shape(self):
        from app import _all_reports
        legacy = legacy_generation(generation_sample())
        self.assertNotIn('mappings', legacy.__dict__)
        with ZipFile(BytesIO(_all_reports(legacy))) as archive:
            names = archive.namelist()
            self.assertNotIn('企业取数配置.json', names)
            self.assertIn('模型审阅记录.json', names)

    def test_trials_visible_without_drafts_and_never_downloadable(self):
        app = self.render(generation_sample(trials=(trial_sample(),)))
        self.assertIn('未验证试算', str(app))
        self.assertIn('83,650.42', str(app))
        self.assertIn('不可下载', str(app))
        self.assertEqual(len(app.download_button), 0)

    def test_mapping_only_is_viewable_and_exportable(self):
        app = self.render(generation_sample(mappings=(mapping_sample(),)))
        self.assertIn('企业取数配置', str(app))
        self.assertIn('1001 应收账款 · 借方', str(app))
        self.assertIn('2025Q1', str(app))
        self.assertEqual(len(app.download_button), 1)

    def test_drafts_and_trials_are_separate_sections(self):
        app = self.render(generation_sample(drafts=(draft_sample(),), mappings=(mapping_sample(),),
                                            trials=(trial_sample(),)))
        text = str(app)
        self.assertIn('2026Q1', text)
        self.assertIn('未验证试算', text)
        self.assertGreater(text.index('未验证试算'), text.index('应税服务收入'))
        self.assertEqual(len(app.download_button), 1)

    def test_privacy_caption_states_amounts_and_notes_controls(self):
        app = self.bootstrap()
        self.assertIn('原始文件和账表明细金额留在本机', str(app))
        self.assertIn('回测摘要', str(app))
        self.assertIn('单独试算，结果未经实报验证', str(app))
        self.assertIn('单独勾选', str(app))
        self.assertIsNotNone(app.checkbox(key='share_0'))


if __name__ == '__main__':
    unittest.main()
