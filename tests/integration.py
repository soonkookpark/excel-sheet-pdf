"""Real Excel integration smoke test; creates only disposable fixtures."""
import hashlib
import os
import shutil
from pathlib import Path
import sys
import tempfile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app import Api
import fitz
import pythoncom
import win32com.client


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def run():
    with tempfile.TemporaryDirectory(prefix='sheet-pdf-test-') as directory:
        root = Path(directory)
        pythoncom.CoInitialize()
        excel = win32com.client.DispatchEx('Excel.Application')
        excel.Visible = False
        excel.DisplayAlerts = False
        try:
            for filename in ['첫번째.xlsx', '두번째.xlsx']:
                book = excel.Workbooks.Add()
                while book.Worksheets.Count < 3:
                    book.Worksheets.Add(After=book.Worksheets(book.Worksheets.Count))
                for i, marker in enumerate(['ALPHA_SELECTED', 'BETA_EXCLUDED', 'GAMMA_SELECTED'], 1):
                    sheet = book.Worksheets(i)
                    sheet.Name = ['요약', '제외', '상세'][i - 1]
                    sheet.Range('A1').Value = marker
                    sheet.Range('A1').Font.Size = 20
                    sheet.Columns('A').ColumnWidth = 40
                    sheet.PageSetup.PrintArea = '$A$1:$C$8'
                chart = book.Charts.Add(After=book.Sheets(book.Sheets.Count))
                chart.Name = '차트'
                chart.SetSourceData(book.Worksheets(1).Range('A1:A2'))
                chart.HasTitle = True
                chart.ChartTitle.Text = 'CHART_SELECTED'
                hidden = book.Worksheets.Add(After=book.Sheets(book.Sheets.Count))
                hidden.Name = '숨김'
                hidden.Visible = 0
                book.SaveAs(str(root / filename), FileFormat=51)
                book.Close(False)
        finally:
            excel.Quit()
            pythoncom.CoUninitialize()
        paths = [root / '첫번째.xlsx', root / '두번째.xlsx']
        if os.environ.get('SHEET_PDF_SAMPLE_DIR'):
            samples = Path(os.environ['SHEET_PDF_SAMPLE_DIR'])
            samples.mkdir(parents=True, exist_ok=True)
            for path in paths:
                shutil.copy2(path, samples / path.name)
        hashes = [digest(p) for p in paths]
        api = Api()
        try:
            records = api.load_paths(paths)
            assert len(records) == 2 and all('error' not in r for r in records), records
            assert api.load_paths(paths) == [], 'Duplicate files must be ignored'
            preview = api.preview(records[0]['id'], ['요약', '상세'])
            assert 'error' not in preview and preview['pages'] == 2, preview
            assert preview['page']['image'].startswith('data:image/png;base64,')
            assert 'image' in api.preview_page(preview['token'], 1)
            mixed = api.preview(records[0]['id'], ['요약', '차트'])
            assert 'error' not in mixed and mixed['pages'] == 2, mixed
            with fitz.open(api._previews[mixed['token']]) as doc:
                text = ''.join(page.get_text() for page in doc)
                assert 'CHART_SELECTED' in text and 'ALPHA_SELECTED' in text and 'GAMMA_SELECTED' not in text, text
            assert 'error' in api.preview(records[0]['id'], ['숨김'])
            out = root / 'output'
            out.mkdir()
            existing = out / '첫번째.pdf'
            existing.write_bytes(b'preserve-existing-output')
            result = api.export_batch([
                {'id': records[0]['id'], 'sheets': ['요약', '상세']},
                {'id': records[1]['id'], 'sheets': ['제외']},
                {'id': records[0]['id'], 'sheets': ['missing']},
            ], str(out))
            assert len(result['results']) == 3, result
            first, second, failed = result['results']
            assert first['name'] == '첫번째 (2).pdf' and 'error' not in second, result
            assert 'error' in failed
            assert existing.read_bytes() == b'preserve-existing-output'
            with fitz.open(first['path']) as doc:
                text = ''.join(page.get_text() for page in doc)
                assert len(doc) == 2 and 'ALPHA_SELECTED' in text and 'GAMMA_SELECTED' in text and 'BETA_EXCLUDED' not in text, text
            with fitz.open(second['path']) as doc:
                text = ''.join(page.get_text() for page in doc)
                assert len(doc) == 1 and 'BETA_EXCLUDED' in text and 'ALPHA_SELECTED' not in text, text
            assert [digest(p) for p in paths] == hashes, 'Original files changed'
            assert not list(out.glob('.sheet-pdf-*'))
            assert not (out / '첫번째 (3).pdf').exists(), 'Failed output reservation leaked'
            print('PASS: native Excel selected-sheet PDFs, preview rendering, batch isolation, duplicate input, output collisions, error continuation, source hashes, temporary cleanup')
        finally:
            api.cleanup()


if __name__ == '__main__':
    run()
