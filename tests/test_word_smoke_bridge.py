"""Tests for the Word smoke test's self-check response handling, without Word."""
import importlib.util
import unittest
from pathlib import Path
from unittest.mock import patch

spec = importlib.util.spec_from_file_location('word_smoke', Path(__file__).with_name('word_smoke.py'))
smoke = importlib.util.module_from_spec(spec)
spec.loader.exec_module(smoke)


class PaneResponseTests(unittest.TestCase):
    def test_auto_open_needs_one_new_document_at_the_exact_path(self):
        built = {label: Path('/private/tmp/run') / label for label in ('Договор.docx',)}
        with patch.object(smoke, 'documents', return_value=list(built)) as docs, \
                patch.object(smoke, 'osa', side_effect=lambda _, label: str(built[label])) as query:
            self.assertTrue(smoke.opened_outputs(built, ['other.docx']))
            self.assertFalse(smoke.opened_outputs(built, ['Договор.docx']))
            docs.return_value = []
            self.assertFalse(smoke.opened_outputs(built, []))
            docs.return_value = list(built)
            query.side_effect = lambda _, label: '/private/tmp/other/' + label
            self.assertFalse(smoke.opened_outputs(built, []))

    def test_app_mode_starts_only_its_own_process(self):
        import tempfile
        with tempfile.TemporaryDirectory() as root, patch.object(smoke, 'WORK', Path(root)), \
                patch.object(smoke, 'PROCESSES', []), patch.object(smoke.subprocess, 'Popen') as launch, \
                patch.object(smoke.subprocess, 'run') as command, patch.object(smoke, 'api', return_value=(200, {'library': root})):
            launch.return_value.poll.return_value = None
            smoke.start_helper(Path(root), False)
            self.assertEqual(launch.call_args.args[0], [str(smoke.HELPER), '--smoke-app', root])
            launch.return_value.poll.return_value = None
            smoke.stop_own_helper()
            launch.return_value.terminate.assert_called_once()
            command.assert_not_called()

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
