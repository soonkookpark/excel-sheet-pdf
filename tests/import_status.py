import sys, time, tempfile
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import app

def stuck_worker(*args):
    time.sleep(20)

if __name__ == '__main__':
    api=app.Api()
    try:
        old=app.excel_worker
        app.excel_worker=stuck_worker
        api._excel_timeout=1
        start=time.monotonic()
        try:
            api._excel('unused.xlsx','inspect')
            raise AssertionError('timeout missing')
        except ValueError as e:
            assert '1초' in str(e),e
        assert time.monotonic()-start<6
        app.excel_worker=old
        api._excel_timeout=90
        results=api.load_paths(['missing.xlsx','bad.txt'])
        assert len(results)==2 and all('error' in r for r in results)
        progress=api.get_status()
        assert not progress['active']
        assert all(r['state']=='실패' and r['detail'] for r in progress['rows'])
        print('PASS: stuck Excel process deadline, cleanup, per-file errors, persistent progress')
    finally:
        api.cleanup()
