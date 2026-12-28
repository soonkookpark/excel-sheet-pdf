"""Measure native Excel preview reuse; timings are informational, calls are asserted."""
import hashlib
import json
from pathlib import Path
import sys
import tempfile
import time

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app import Api


def run():
    source = Path(__file__).parent / 'samples' / '첫번째.xlsx'
    before = hashlib.sha256(source.read_bytes()).hexdigest()
    api = Api()
    calls = []
    original_excel = api._excel

    def measured_excel(*args, **kwargs):
        calls.append(args[1])
        return original_excel(*args, **kwargs)

    api._excel = measured_excel
    try:
        item = api.load_paths([str(source)])[0]
        assert 'error' not in item, item
        timings = {}
        for label in ('first_preview', 'repeat_preview'):
            start = time.perf_counter()
            result = api.preview(item['id'], ['요약', '상세'])
            timings[label] = round(time.perf_counter() - start, 3)
            assert 'error' not in result and result['pages'] == 2, result
        with tempfile.TemporaryDirectory(prefix='sheetpdf-benchmark-') as output:
            start = time.perf_counter()
            exported = api.export_batch([{'id': item['id'], 'sheets': ['요약', '상세']}], output)
            timings['cached_export'] = round(time.perf_counter() - start, 3)
            assert 'error' not in exported and 'error' not in exported['results'][0], exported
        assert calls.count('export') == 1, calls
        assert hashlib.sha256(source.read_bytes()).hexdigest() == before
        print(json.dumps({'seconds': timings, 'excel_calls': calls}, ensure_ascii=False))
    finally:
        api.cleanup()


if __name__ == '__main__':
    run()
