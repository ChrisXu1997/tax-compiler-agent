import csv
from io import StringIO
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from streamlit.testing.v1 import AppTest

from core.data_io import LEDGER_COLUMNS
from core.workspace import workspace_key
from mock_data_generator import HOLDOUT_PERIOD, TRAINING_PERIODS, generate_mock_data, ledger_path, return_path

PROJECT_DIR = Path(__file__).resolve().parents[1]


def _upload(path):
    return path.name, path.read_bytes(), "application/octet-stream"


class StreamlitTests(unittest.TestCase):
    @unittest.skipUnless(hasattr(AppTest, 'file_uploader'), '需要支持文件上传的 Streamlit AppTest')
    def test_notes_are_local_and_workspace_scoped(self):
        with TemporaryDirectory() as temporary, patch('core.workspace.WORKSPACE_ROOT', Path(temporary) / 'workspaces'), patch(
            'core.rule_compiler.model_configured', return_value=False
        ):
            key = workspace_key('默认企业')
            app = AppTest.from_file(str(PROJECT_DIR / 'dev_console.py')).run()
            self.assertIn(f'notes_{key}', [upload.key for upload in app.file_uploader])
            app.file_uploader(key=f'notes_{key}').set_value([('test.txt', '买卖合同计税依据'.encode(), 'text/plain')])
            app.radio(key=f'mode_{key}').set_value('模型语义编译').run()
            consent = next(box for box in app.checkbox if box.label == '允许模型读取本次命中的笔记片段')
            self.assertFalse(consent.value)
            consent.check().run()
            app.file_uploader(key=f'notes_{key}').set_value([('new.txt', '服务等销售额'.encode(), 'text/plain')]).run()
            self.assertFalse(next(box.value for box in app.checkbox if box.label == consent.label))
            app.text_input[0].set_value('另一家企业').run()
            self.assertFalse(app.file_uploader(key=f'notes_{workspace_key("另一家企业")}').value)
            self.assertFalse(app.exception)

    def test_mock_buttons_show_draft_trace_and_alert(self):
        with TemporaryDirectory() as temporary, patch("core.workspace.WORKSPACE_ROOT", Path(temporary) / "workspaces"):
            app = AppTest.from_file(str(PROJECT_DIR / "dev_console.py")).run()
            app.button[0].click().run()
            self.assertTrue(app.checkbox[0].value)
            app.button[1].click().run()
            self.assertTrue(app.json)
            app.button[3].click().run()
            self.assertFalse(app.exception)
            self.assertEqual(len(app.dataframe), 2)
            self.assertTrue(any("6001.05" in item.value for item in app.error))

    @unittest.skipUnless(hasattr(AppTest, "file_uploader"), "需要支持文件上传的 Streamlit AppTest")
    def test_manual_json_and_excel_history_then_current_utf16_tsv(self):
        with TemporaryDirectory() as temporary:
            directory = Path(temporary)
            generate_mock_data(directory)
            key = workspace_key("默认企业")
            with patch("core.workspace.WORKSPACE_ROOT", directory / "workspaces"), patch(
                "core.rule_compiler.model_configured", return_value=False
            ):
                app = AppTest.from_file(str(PROJECT_DIR / "dev_console.py")).run()
                app.file_uploader(key=f"history_ledgers_{key}").set_value([
                    _upload(ledger_path(directory, period, ".json")) for period in TRAINING_PERIODS
                ])
                app.file_uploader(key=f"history_returns_{key}").set_value([
                    _upload(return_path(directory, period)) for period in TRAINING_PERIODS
                ])
                app.button[1].click().run()
                self.assertFalse(app.exception)
                self.assertTrue(app.json)

                new_session = AppTest.from_file(str(PROJECT_DIR / "dev_console.py")).run()
                self.assertTrue(new_session.success)
                self.assertTrue(any(item.value == "编译来源 · deterministic-offline" for item in new_session.text))
                self.assertFalse(new_session.file_uploader(key=f"history_ledgers_{key}").value)
                records = json.loads(ledger_path(directory, HOLDOUT_PERIOD, ".json").read_bytes())
                output = StringIO(newline="")
                writer = csv.DictWriter(output, LEDGER_COLUMNS, extrasaction="ignore", delimiter="\t")
                writer.writeheader()
                writer.writerows(records)
                new_session.file_uploader(key=f"current_ledger_{key}").set_value([
                    ("本期余额.tsv", output.getvalue().encode("utf-16"), "text/tab-separated-values"),
                ]).run()
                self.assertFalse(new_session.exception)
                self.assertTrue(any("6001.05" in item.value for item in new_session.error))
                self.assertTrue(any(item.label == "下载 Excel 申报草稿" for item in new_session.get("download_button")))

                new_session.text_input[0].set_value("另一家企业").run()
                self.assertFalse(new_session.success)
                self.assertFalse(new_session.dataframe)
                self.assertFalse(any("6001.05" in item.value for item in new_session.error))
