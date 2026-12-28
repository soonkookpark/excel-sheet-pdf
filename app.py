"""Local-only Excel sheet PDF exporter for Windows."""
import base64
import os
from pathlib import Path
import sys
import tempfile
import threading
import uuid
import shutil
import json
import multiprocessing
import queue
import time
import logging
from logging.handlers import RotatingFileHandler
from collections import OrderedDict
from copy import deepcopy

import pymupdf as fitz
import pythoncom
import win32com.client
import webview
from webview.dom import DOMEventHandler


def excel_worker(path, action, names, destination, messages):
    """An isolated process bounds COM activation, opening, export and shutdown."""
    import win32process
    pythoncom.CoInitialize()
    excel = book = None
    try:
        messages.put(('stage', 'Excel 시작 중'))
        excel = win32com.client.DispatchEx('Excel.Application')
        messages.put(('pid', win32process.GetWindowThreadProcessId(excel.Hwnd)[1]))
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.AutomationSecurity = 3
        excel.AskToUpdateLinks = False
        messages.put(('stage', '파일 여는 중'))
        book = excel.Workbooks.Open(path, UpdateLinks=0, ReadOnly=True, Password='',
            WriteResPassword='', IgnoreReadOnlyRecommended=True, AddToMru=False, Notify=False)
        if action == 'inspect':
            value = [{'name': str(book.Sheets(i).Name), 'visible': book.Sheets(i).Visible == -1}
                     for i in range(1, book.Sheets.Count + 1)]
        else:
            messages.put(('stage', 'PDF 변환 중'))
            indexes = [i for i in range(1, book.Sheets.Count + 1) if book.Sheets(i).Name in names]
            if len(indexes) != len(names):
                raise ValueError('시트 구성이 변경되었습니다. 파일을 다시 추가해주세요.')
            for index, sheet_index in enumerate(indexes):
                sheet = book.Sheets(sheet_index)
                if sheet.Visible != -1:
                    raise ValueError('숨겨진 시트는 변환할 수 없습니다.')
                sheet.Select(Replace=index == 0)
            excel.ActiveSheet.ExportAsFixedFormat(Type=0, Filename=destination,
                Quality=0, IncludeDocProperties=True, IgnorePrintAreas=False, OpenAfterPublish=False)
            value = True
        messages.put(('stage', 'Excel 정리 중'))
        book.Close(SaveChanges=False)
        book = None
        excel.Quit()
        excel = None
        messages.put(('result', value))
    except Exception as exc:
        messages.put(('error', str(exc)))
    finally:
        try:
            if book is not None:
                book.Close(SaveChanges=False)
            if excel is not None:
                excel.Quit()
        finally:
            pythoncom.CoUninitialize()


class Api:
    def __init__(self):
        self._window = None
        self._files = {}
        self._previews = OrderedDict()
        self._preview_meta = {}
        self._preview_limit = 8
        self._preview_bytes_limit = 64 * 1024 * 1024
        self._lock = threading.RLock()
        self._temp = Path(tempfile.mkdtemp(prefix="sheet-pdf-"))
        self._log = logging.getLogger('sheet_pdf')
        if not self._log.handlers:
            log_dir = Path(os.environ.get('LOCALAPPDATA', tempfile.gettempdir())) / 'SheetPDF'
            log_dir.mkdir(parents=True, exist_ok=True)
            handler = RotatingFileHandler(log_dir / 'app.log', maxBytes=2 * 1024 * 1024,
                backupCount=3, encoding='utf-8')
            handler.setFormatter(logging.Formatter('%(asctime)s %(levelname)s %(message)s'))
            self._log.addHandler(handler)
            self._log.setLevel(logging.INFO)
        self._log.info('App API started')
        self._progress = {'operation': '', 'operation_id': 0, 'revision': 0, 'active': False, 'rows': [],
            'stage': '', 'started': 0, 'elapsed': 0}
        self._progress_lock = threading.Lock()
        self._excel_timeout = 90

    def get_status(self):
        with self._progress_lock:
            value = deepcopy(self._progress)
        if value['active']:
            value['elapsed'] = int(time.monotonic() - value['started'])
        value['completed'] = sum(row['state'] == '완료' for row in value['rows'])
        value['failed'] = sum(row['state'] == '실패' for row in value['rows'])
        value['skipped'] = sum(row['state'] == '이미 추가됨' for row in value['rows'])
        value['processed'] = value['completed'] + value['failed'] + value['skipped']
        value['total'] = len(value['rows'])
        value['current_file'] = next((row['name'] for row in value['rows']
            if value['active'] and row['state'] in ('읽는 중', '변환 중')), '')
        # This bounds Excel COM calls, not the whole batch or PDF rasterization.
        value['timeout_seconds'] = self._excel_timeout
        return value

    def _begin_progress(self, operation, names, stage):
        with self._progress_lock:
            self._progress = {'operation': operation, 'operation_id': self._progress['operation_id'] + 1,
                'revision': self._progress['revision'] + 1,
                'active': True, 'started': time.monotonic(), 'elapsed': 0, 'stage': stage,
                'rows': [{'name': name, 'state': '대기', 'detail': ''} for name in names]}

    def _row_progress(self, index, state, detail=''):
        with self._progress_lock:
            self._progress['rows'][index].update(state=state, detail=detail)
            self._progress['revision'] += 1

    def _finish_progress(self, stage):
        with self._progress_lock:
            self._progress.update(active=False, stage=stage,
                elapsed=int(time.monotonic() - self._progress['started']))
            self._progress['revision'] += 1

    def _stage(self, stage):
        self._log.info('Stage: %s', stage)
        with self._progress_lock:
            self._progress['stage'] = stage
            self._progress['revision'] += 1

    def _excel(self, path, action, names=None, destination=None):
        context = multiprocessing.get_context('spawn')
        messages = context.Queue()
        worker = context.Process(target=excel_worker,
            args=(str(path), action, names, str(destination) if destination else None, messages))
        owned_handle = None
        worker.start()
        deadline = time.monotonic() + self._excel_timeout
        result = None
        completed = False
        try:
            while time.monotonic() < deadline:
                try:
                    kind, value = messages.get(timeout=.2)
                except queue.Empty:
                    if not worker.is_alive():
                        raise ValueError('Excel 처리 프로세스가 종료되었습니다. 다시 시도해주세요.')
                    continue
                if kind == 'pid':
                    # Retain a handle to this DispatchEx instance, never a user Excel PID.
                    import win32api
                    owned_handle = win32api.OpenProcess(1, False, value)
                elif kind == 'stage':
                    self._stage(value)
                elif kind == 'error':
                    raise ValueError(value)
                elif kind == 'result':
                    result, completed = value, True
                    break
            if not completed:
                raise ValueError(f'Excel 응답 시간이 {self._excel_timeout}초를 초과했습니다. 파일을 읽지 못했으며 다음 파일로 넘어갑니다. Excel의 대화상자를 확인한 뒤 다시 추가해주세요.')
            return result
        finally:
            worker.join(timeout=1)
            if worker.is_alive():
                worker.terminate()
                worker.join(timeout=2)
            if owned_handle is not None:
                import win32api
                if not completed:
                    try:
                        win32api.TerminateProcess(owned_handle, 1)
                    except Exception:
                        pass
                win32api.CloseHandle(owned_handle)
            messages.close()

    def add_files(self):
        self._begin_progress('import', [], '파일 선택창에서 파일을 선택하세요')
        try:
            paths = self._window.create_file_dialog(webview.FileDialog.OPEN,
                allow_multiple=True, file_types=("Excel (*.xlsx;*.xlsm;*.xlsb;*.xls)",))
        except Exception:
            self._finish_progress('파일 선택창을 열지 못했습니다')
            self._log.exception('File chooser failed')
            raise
        self._log.info('Chooser returned %d files', len(paths or []))
        if not paths:
            self._finish_progress('파일 선택을 취소했습니다')
            return []
        return self.load_paths(paths)

    def _bind_drop(self):
        self._log.info('UI bridge ready; binding drop events')
        # The Python DOM event bridge supplies actual native paths on WebView2.
        self._window.dom.document.events.drop += DOMEventHandler(
            self._on_drop, prevent_default=True)
        self._log.info('UI startup complete')

    def _on_drop(self, event):
        dropped = event.get('dataTransfer', {}).get('files', [])
        paths = [item.get('pywebviewFullPath') for item in dropped]
        if not paths or not all(isinstance(path, str) and path for path in paths):
            self._window.run_js("message('파일 경로를 읽지 못했습니다. 여러 파일 추가 버튼을 이용해주세요.');")
            return
        self._window.run_js('addDroppedFiles(' + json.dumps(paths) + ');')

    def load_paths(self, paths):
        results = []
        with self._lock:
            self._begin_progress('import', [Path(p).name for p in paths], '파일 확인 중')
            known_paths = {self._path_key(item['path']) for item in self._files.values()}
            try:
                for index, raw in enumerate(paths):
                    self._row_progress(index, '읽는 중')
                    name = Path(raw).name
                    try:
                        path = Path(raw).resolve()
                        self._log.info('Reading file %s', path.name)
                        if self._path_key(path) in known_paths:
                            self._row_progress(index, '이미 추가됨')
                            continue
                        if path.suffix.lower() not in ('.xlsx', '.xlsm', '.xlsb', '.xls'):
                            raise ValueError('지원하지 않는 파일 형식입니다.')
                        if not path.is_file():
                            raise ValueError('파일이 없거나 접근할 수 없습니다.')
                        sheets = self._excel(path, 'inspect')
                        item = {'id': uuid.uuid4().hex, 'name': name, 'path': str(path), 'sheets': sheets}
                        self._files[item['id']] = item
                        known_paths.add(self._path_key(path))
                        results.append(item)
                        self._row_progress(index, '완료', f'{len(sheets)}개 시트 확인')
                    except Exception as exc:
                        self._log.exception('Import failed: %s', name)
                        results.append({'name': name, 'error': self._error(exc)})
                        self._row_progress(index, '실패', self._error(exc))
            finally:
                self._finish_progress('파일 읽기 완료')
        return results

    @staticmethod
    def _error(exc):
        if isinstance(exc, ValueError):
            return str(exc)
        return 'Excel에서 처리하지 못했습니다. 파일 암호, 손상 여부 또는 Excel 대화상자를 확인하세요. ' + str(exc)[:350]

    def remove_file(self, file_id):
        with self._lock:
            self._files.pop(file_id, None)
            for token, metadata in list(self._preview_meta.items()):
                if metadata['file_id'] == file_id:
                    self._discard_preview(token)
        return True

    def choose_folder(self):
        result = self._window.create_file_dialog(webview.FileDialog.FOLDER)
        return result[0] if result else None

    @staticmethod
    def _path_key(path):
        return os.path.normcase(str(Path(path).resolve()))

    def _source_signature(self, path):
        stat = Path(path).stat()
        return self._path_key(path), stat.st_mtime_ns, stat.st_size

    def _discard_preview(self, token):
        path = self._previews.pop(token, None)
        self._preview_meta.pop(token, None)
        if path is not None:
            path.unlink(missing_ok=True)

    def _prepare_export(self, file_id, names):
        item = self._files.get(file_id)
        if not item:
            raise ValueError('파일을 다시 추가해주세요.')
        valid = {s['name'] for s in item['sheets'] if s['visible']}
        if not names or len(names) != len(set(names)) or not set(names) <= valid:
            raise ValueError('표시된 시트를 한 개 이상 선택해주세요.')
        ordered = tuple(s['name'] for s in item['sheets'] if s['name'] in names)
        signature = self._source_signature(item['path'])
        # An edit invalidates every sheet combination for this source.
        for token, metadata in list(self._preview_meta.items()):
            old_signature = metadata['key'][:3]
            if old_signature[0] == signature[0] and old_signature != signature:
                self._discard_preview(token)
        return item, ordered, signature + (ordered,)

    def _cached_preview(self, key):
        for token, metadata in list(self._preview_meta.items()):
            if metadata['key'] != key or not metadata['reusable']:
                continue
            if not self._previews[token].is_file():
                self._discard_preview(token)
                continue
            self._previews.move_to_end(token)
            return token
        return None

    def _remember_preview(self, token, path, key, file_id, pages):
        size = path.stat().st_size
        # Keep a single large preview usable, but do not add it to reusable cache.
        # A subsequent successful preview removes that one-off document.
        for old_token, metadata in list(self._preview_meta.items()):
            if not metadata['reusable'] or size > self._preview_bytes_limit:
                self._discard_preview(old_token)
        self._previews[token] = path
        self._preview_meta[token] = {'key': key, 'file_id': file_id, 'size': size,
            'pages': pages, 'reusable': size <= self._preview_bytes_limit}
        while len(self._previews) > 1 and (
                len(self._previews) > self._preview_limit or
                sum(m['size'] for m in self._preview_meta.values()) > self._preview_bytes_limit):
            self._discard_preview(next(iter(self._previews)))

    def _generate_pdf(self, item, names, key, destination):
        self._excel(Path(item['path']), 'export', names, destination)
        if not destination.exists() or destination.stat().st_size == 0:
            raise ValueError('출력된 PDF가 없습니다. 시트의 인쇄 영역을 확인해주세요.')
        with fitz.open(destination) as document:
            pages = len(document)
        if not pages:
            raise ValueError('출력된 PDF에 페이지가 없습니다.')
        if self._source_signature(item['path']) != key[:3]:
            raise ValueError('변환 도중 원본 파일이 변경되었습니다. 다시 미리보기하거나 변환해주세요.')
        return pages

    def _export(self, file_id, names, destination):
        item, ordered, key = self._prepare_export(file_id, names)
        token = self._cached_preview(key)
        if token:
            self._stage('미리보기 PDF 저장 중')
            shutil.copyfile(self._previews[token], destination)
            if self._source_signature(item['path']) != key[:3]:
                self._discard_preview(token)
                raise ValueError('저장 도중 원본 파일이 변경되었습니다. 다시 변환해주세요.')
        else:
            self._generate_pdf(item, ordered, key, destination)

    def preview(self, file_id, names):
        with self._lock:
            item = self._files.get(file_id)
            self._begin_progress('preview', [item['name'] if item else '파일'], '미리보기 준비 중')
            self._row_progress(0, '변환 중')
            path = None
            token = None
            try:
                item, ordered, key = self._prepare_export(file_id, names)
                token = self._cached_preview(key)
                if token:
                    self._stage('미리보기 다시 표시 중')
                    count = self._preview_meta[token]['pages']
                    for old_token, metadata in list(self._preview_meta.items()):
                        if old_token != token and not metadata['reusable']:
                            self._discard_preview(old_token)
                else:
                    token = uuid.uuid4().hex
                    path = self._temp / (token + '.pdf')
                    count = self._generate_pdf(item, ordered, key, path)
                    self._remember_preview(token, path, key, file_id, count)
                self._stage('PDF 미리보기 이미지 만드는 중')
                page = self.preview_page(token, 0)
                if 'error' in page:
                    raise ValueError(page['error'])
                if self._source_signature(item['path']) != key[:3]:
                    raise ValueError('미리보기 도중 원본 파일이 변경되었습니다. 다시 시도해주세요.')
                self._row_progress(0, '완료', f'{count}페이지 미리보기')
                return {'token': token, 'pages': count, 'page': page}
            except Exception as exc:
                if token is not None:
                    self._discard_preview(token)
                if path is not None:
                    path.unlink(missing_ok=True)
                self._row_progress(0, '실패', self._error(exc))
                return {'error': self._error(exc)}
            finally:
                self._finish_progress('미리보기 처리 완료')

    def preview_page(self, token, page):
        with self._lock:
            try:
                path = self._previews.get(token)
                if path is None or not path.is_file():
                    raise ValueError('이 미리보기가 만료되었습니다. 선택 시트 미리보기를 다시 눌러주세요.')
                metadata = self._preview_meta[token]
                item = self._files.get(metadata['file_id'])
                if not item or self._source_signature(item['path']) != metadata['key'][:3]:
                    self._discard_preview(token)
                    raise ValueError('원본 파일이 변경되었습니다. 선택 시트 미리보기를 다시 눌러주세요.')
                self._previews.move_to_end(token)
                with fitz.open(path) as document:
                    page = int(page)
                    if not 0 <= page < len(document):
                        raise ValueError('페이지 범위를 벗어났습니다.')
                    pdf_page = document[page]
                    scale = min(1.6, 1500 / max(pdf_page.rect.width, pdf_page.rect.height))
                    pixmap = pdf_page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                    return {'image': 'data:image/png;base64,' + base64.b64encode(pixmap.tobytes('png')).decode()}
            except Exception as exc:
                return {'error': self._error(exc)}

    def export_batch(self, requests, folder):
        results = []
        with self._lock:
            directory = Path(folder)
            if not directory.is_dir():
                return {'error': '유효한 저장 폴더를 선택해주세요.'}
            names = [self._files.get(r.get('id'), {}).get('name', '찾을 수 없는 파일') for r in requests]
            self._begin_progress('export', names, 'PDF 저장 준비 중')
            try:
                for index, request in enumerate(requests):
                    item = self._files.get(request.get('id'))
                    self._row_progress(index, '변환 중')
                    target = None
                    temporary = directory / ('.sheet-pdf-' + uuid.uuid4().hex + '.pdf')
                    try:
                        if not item:
                            raise ValueError('파일을 찾을 수 없습니다.')
                        stem = Path(item['name']).stem
                        number = 1
                        while True:
                            candidate = directory / (stem + (f' ({number})' if number > 1 else '') + '.pdf')
                            try:
                                with candidate.open('xb'):
                                    pass
                                target = candidate
                                break
                            except FileExistsError:
                                number += 1
                        self._export(request['id'], request.get('sheets', []), temporary)
                        os.replace(temporary, target)
                        results.append({'id': request['id'], 'name': target.name, 'path': str(target)})
                        self._row_progress(index, '완료', target.name)
                    except Exception as exc:
                        if target:
                            target.unlink(missing_ok=True)
                        self._log.exception('PDF export failed: %s', names[index])
                        results.append({'id': request.get('id'), 'error': self._error(exc)})
                        self._row_progress(index, '실패', self._error(exc))
                    finally:
                        temporary.unlink(missing_ok=True)
            finally:
                self._finish_progress('PDF 저장 완료')
        return {'results': results}

    def open_folder(self, folder):
        if Path(folder).is_dir():
            os.startfile(str(Path(folder).resolve()))

    def cleanup(self):
        with self._lock:
            self._previews.clear()
            self._preview_meta.clear()
            shutil.rmtree(self._temp, ignore_errors=True)


if __name__ == '__main__':
    multiprocessing.freeze_support()
    api = Api()
    root = Path(getattr(sys, '_MEIPASS', Path(__file__).parent))
    window = webview.create_window('시트 PDF · Excel 일괄 변환', str(root / 'ui' / 'index.html'),
        js_api=api, width=1320, height=880, min_size=(980, 650), background_color='#f4f6fa')
    api._window = window
    window.events.loaded += api._bind_drop
    def startup_probe():
        if '--startup-probe' not in sys.argv:
            return
        report = Path(sys.argv[sys.argv.index('--startup-probe') + 1])
        done = threading.Event()
        def received(result):
            report.write_text(json.dumps(result), encoding='utf-8')
            done.set()
        try:
            if not window.events.loaded.wait(15):
                raise TimeoutError('UI bridge did not load')
            window.evaluate_js('''(async () => {
                const deadline = Date.now() + 10000;
                while (document.documentElement.dataset.appReady !== 'true') {
                    if (Date.now() >= deadline) {
                        return {ui_ready: false, error: 'Frontend startup did not finish'};
                    }
                    await new Promise(resolve => setTimeout(resolve, 100));
                }
                return {ui_ready: true, bridge_response: await window.pywebview.api.get_status()};
            })()''', callback=received)
            if not done.wait(12):
                raise TimeoutError('Frontend or UI bridge did not respond')
        except Exception as exc:
            report.write_text(json.dumps({'error': str(exc)}), encoding='utf-8')
        finally:
            window.destroy()
    try:
        webview.start(startup_probe, gui='edgechromium', icon=str(root / 'ui' / 'assets' / 'sheetpdf.ico'))
    finally:
        api.cleanup()
