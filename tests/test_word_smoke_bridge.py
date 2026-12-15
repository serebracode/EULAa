"""Tests for the Word smoke test's self-check response handling, without Word."""
import importlib.util
import unittest
from pathlib import Path
from unittest.mock import patch

spec = importlib.util.spec_from_file_location('word_smoke', Path(__file__).with_name('word_smoke.py'))
smoke = importlib.util.module_from_spec(spec)
spec.loader.exec_module(smoke)


class PaneResponseTests(unittest.TestCase):
    def test_reads_nested_result_and_ignores_another_id(self):
        replies = [(200, {'id': 'wanted'}),
                   (200, {'ok': True, 'result': None}),
                   (200, {'ok': True, 'result': {'id': 'other', 'ok': True, 'value': 'wrong'}}),
                   (200, {'ok': True, 'result': {'id': 'wanted', 'ok': True, 'value': {'ready': True}}})]
        with patch.object(smoke, 'api', side_effect=replies), patch.object(smoke.time, 'sleep'):
            self.assertEqual(smoke.pane({'do': 'state'}), {'ready': True})

    def test_reports_nested_error(self):
        replies = [(200, {'id': 'wanted'}),
                   (200, {'ok': True, 'result': {'id': 'wanted', 'ok': False, 'error': 'not ready'}})]
        with patch.object(smoke, 'api', side_effect=replies):
            with self.assertRaisesRegex(smoke.Smoke, 'not ready'):
                smoke.pane({'do': 'state'})


if __name__ == '__main__':
    unittest.main()
