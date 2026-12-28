"""Manual native-window check with a delayed first bridge response (no production hook)."""
import multiprocessing
from pathlib import Path
import sys
import threading
import time

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app import Api
import webview


class DelayedApi(Api):
    def __init__(self):
        super().__init__()
        self._first_status = True
        self._first_lock = threading.Lock()

    def get_status(self):
        with self._first_lock:
            first = self._first_status
            self._first_status = False
        if first:
            time.sleep(8)
        return super().get_status()


if __name__ == '__main__':
    multiprocessing.freeze_support()
    api = DelayedApi()
    root = Path(__file__).resolve().parents[1]
    window = webview.create_window('시트 PDF · 로딩 검증', str(root / 'ui' / 'index.html'),
        js_api=api, width=1000, height=700, min_size=(980, 650), background_color='#f4f6fa')
    api._window = window
    window.events.loaded += api._bind_drop
    try:
        webview.start(gui='edgechromium')
    finally:
        api.cleanup()
