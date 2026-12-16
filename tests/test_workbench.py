from contextlib import ExitStack
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from streamlit.testing.v1 import AppTest

from core.model_service import ModelService


class WorkbenchTests(unittest.TestCase):
    def start(self, configured=False):
        stack = ExitStack()
        self.addCleanup(stack.close)
        root = Path(stack.enter_context(TemporaryDirectory()))
        stack.enter_context(patch('core.workspace.WORKSPACE_ROOT', root))
        env = stack.enter_context(patch.object(ModelService, 'from_env'))
        if configured:
            env.return_value = ModelService('dummy-server-key', 'fin-review')
        else:
            env.side_effect = ValueError('未配置')
        self.review = stack.enter_context(patch.object(ModelService, 'review'))
        return AppTest.from_file(str(Path(__file__).resolve().parents[1] / 'app.py'), default_timeout=15).run()

    def test_no_dev_entry_and_missing_service_blocks_generation(self):
        app = self.start()
        self.assertFalse(app.exception)
        self.assertIn('申报工作台', [x.value for x in app.title])
        self.assertTrue(app.button(key='generate').disabled)
        for word in ['仿真', '盲测', '离线', '开发模式', 'demo']:
            self.assertNotIn(word, str(app))
        self.assertFalse(self.review.called)

    def test_server_key_is_never_a_widget_value(self):
        app = self.start(True)
        self.assertFalse(app.exception)
        self.assertNotIn('dummy-server-key', str(app))
        self.assertTrue(app.button(key='generate').disabled)
        self.assertFalse(self.review.called)

    def test_session_key_is_verified_then_can_be_forgotten(self):
        app = self.start()
        app.text_input(key='user_model').set_value('finance')
        app.text_input(key='user_key').set_value('dummy-user-key')
        with patch.object(ModelService, 'verify') as probe:
            app.button(key='activate').click().run()
            probe.assert_called_once()
        self.assertFalse(app.exception)
        self.assertFalse(any(x.value == 'dummy-user-key' for x in app.text_input))
        app.button(key='forget').click().run()
        self.assertFalse(app.exception)
        self.assertTrue(app.button(key='generate').disabled)
        self.assertNotIn('active_service', app.session_state)

    def test_auth_failure_keeps_service_disabled(self):
        app = self.start()
        app.text_input(key='user_model').set_value('finance')
        app.text_input(key='user_key').set_value('dummy-user-key')
        with patch.object(ModelService, 'verify', side_effect=ValueError('接口返回 HTTP 401')):
            app.button(key='activate').click().run()
        self.assertFalse(app.exception)
        self.assertIn('401', app.error[0].value)
        self.assertNotIn('active_service', app.session_state)
