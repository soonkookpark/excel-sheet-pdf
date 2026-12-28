"""Regression: only methods exposed; packaged UI-to-Python roundtrip repeatedly."""
import inspect,json,subprocess,sys,tempfile,time
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from app import Api
if __name__=='__main__':
    api=Api()
    public=[name for name in dir(api) if not name.startswith('_')]
    assert all(inspect.ismethod(getattr(api,name)) for name in public),public
    api.cleanup()
    executable=Path(sys.argv[1]).resolve()
    with tempfile.TemporaryDirectory(prefix='sheetpdf-startup-') as tmp:
        for index in range(5):
            report=Path(tmp)/f'{index}.json'
            started=time.monotonic()
            process=subprocess.Popen([str(executable),'--startup-probe',str(report)])
            try:
                code=process.wait(timeout=35)
                assert code==0,code
                result=json.loads(report.read_text('utf-8'))
                assert 'bridge_response' in result and result['bridge_response']['active'] is False,result
                assert result.get('ui_ready') is True,result
                print(f'PASS launch {index+1}: JS/Python roundtrip and clean exit ({time.monotonic()-started:.1f}s)',flush=True)
            finally:
                if process.poll() is None:
                    process.terminate()
                    process.wait(timeout=5)
