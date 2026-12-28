"""Loading status reflects processed files and the PDF rasterization phase."""
import inspect
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import Mock, patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app import Api, fitz


class LoadingStatusTest(unittest.TestCase):
    def setUp(self):
        self.api = Api()

    def tearDown(self):
        self.api.cleanup()

    def test_counts_include_duplicates_and_clear_current_when_finished(self):
        initial = self.api.get_status()
        self.api._begin_progress('import', ['done.xlsx', 'duplicate.xlsx', 'bad.xlsx'], '확인 중')
        self.api._row_progress(0, '완료')
        self.api._row_progress(1, '이미 추가됨')
        self.api._row_progress(2, '읽는 중')
        running = self.api.get_status()
        self.assertEqual((running['processed'], running['total']), (2, 3))
        self.assertEqual(running['current_file'], 'bad.xlsx')
        self.assertEqual(running['skipped'], 1)
        self.assertEqual(running['timeout_seconds'], self.api._excel_timeout)
        self.assertGreater(running['operation_id'], initial['operation_id'])
        self.api._row_progress(2, '실패', '읽지 못함')
        self.api._finish_progress('파일 읽기 완료')
        finished = self.api.get_status()
        self.assertEqual(finished['processed'], 3)
        self.assertEqual(finished['failed'], 1)
        self.assertEqual(finished['current_file'], '')
        self.api._begin_progress('import', [], '확인 중')
        self.assertGreater(self.api.get_status()['operation_id'], finished['operation_id'])

    def test_fresh_and_cached_previews_report_rasterization(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'sample.xlsx'
            source.write_bytes(b'fake source for isolated rendering test')
            self.api._files['sample'] = {'id': 'sample', 'name': source.name,
                'path': str(source), 'sheets': [{'name': 'One', 'visible': True}]}
            original_render = self.api.preview_page
            observed = []

            def export(path, action, names, destination):
                with fitz.open() as document:
                    document.new_page().insert_text((40, 40), 'render test')
                    document.save(destination)

            def render(token, page):
                observed.append(self.api.get_status())
                return original_render(token, page)

            with patch.object(self.api, '_excel', side_effect=export) as worker, \
                    patch.object(self.api, 'preview_page', side_effect=render):
                first = self.api.preview('sample', ['One'])
                second = self.api.preview('sample', ['One'])
            self.assertNotIn('error', first)
            self.assertNotIn('error', second)
            self.assertEqual(worker.call_count, 1)
            self.assertEqual(len(observed), 2)
            for state in observed:
                self.assertEqual(state['stage'], 'PDF 미리보기 이미지 만드는 중')
                self.assertEqual(state['current_file'], source.name)
                self.assertTrue(state['active'])
                self.assertEqual(state['processed'], 0)
            self.assertEqual(self.api.get_status()['processed'], 1)

    def test_api_still_exposes_only_methods(self):
        for name in dir(self.api):
            if not name.startswith('_'):
                self.assertTrue(inspect.ismethod(getattr(self.api, name)), name)

    def test_picker_resets_previous_rows_and_finishes_on_cancel(self):
        self.api._begin_progress('import', ['previous.xlsx'], '읽는 중')
        self.api._row_progress(0, '완료')
        self.api._finish_progress('파일 읽기 완료')
        previous = self.api.get_status()

        def cancel(*args, **kwargs):
            current = self.api.get_status()
            self.assertTrue(current['active'])
            self.assertEqual(current['rows'], [])
            self.assertEqual(current['total'], 0)
            self.assertEqual(current['current_file'], '')
            self.assertGreater(current['operation_id'], previous['operation_id'])
            self.assertIn('파일 선택창', current['stage'])
            return None

        self.api._window = Mock(create_file_dialog=Mock(side_effect=cancel))
        self.assertEqual(self.api.add_files(), [])
        final = self.api.get_status()
        self.assertFalse(final['active'])
        self.assertEqual(final['rows'], [])
        self.assertEqual(final['stage'], '파일 선택을 취소했습니다')

    def test_picker_failure_finishes_progress(self):
        self.api._window = Mock(create_file_dialog=Mock(side_effect=RuntimeError('dialog failure')))
        with self.assertRaisesRegex(RuntimeError, 'dialog failure'):
            self.api.add_files()
        final = self.api.get_status()
        self.assertFalse(final['active'])
        self.assertEqual(final['rows'], [])
        self.assertEqual(final['stage'], '파일 선택창을 열지 못했습니다')


if __name__ == '__main__':
    unittest.main()
