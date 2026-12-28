/* Native drops call the global message/addDroppedFiles functions. */
const $ = (id) => document.getElementById(id);
const api = () => window.pywebview.api;
const current = () => files.find((file) => file.id === active);
const names = (file) => file.sheets.filter((sheet) => sheet.selected).map((sheet) => sheet.name);
let files = [], active = null, folder = '', busy = false, ready = false, previewState = null;
let progressSession = null, progressRevision = -1, progressRowsKey = '';
let progressTitle = null, progressRows = null;
let lastOperationId = 0;
let bootAttempt = 0;
let bootTimer = null;
let bootConnecting = false;
const loading = {};
const fileElements = new Map();
let sheetElements = [];

function message(text) {
  const close = document.createElement('button');
  close.textContent = '×';
  close.setAttribute('aria-label', '알림 닫기');
  close.onclick = () => { $('toast').hidden = true; };
  $('toast').replaceChildren(close, document.createTextNode(text));
  $('toast').hidden = false;
}

function setBusy(value, text) {
  busy = value;
  if (text) $('status').textContent = text;
  $('status').classList.toggle('working', value);
  updateControls();
}

async function work(fn, text, operation = null, options = {}) {
  if (busy || !ready) return;
  setBusy(true, text);
  const session = startProgress(operation, { ...options, text });
  let outcome = null;
  try {
    outcome = await fn();
  } catch (error) {
    outcome = { type: 'error', detail: String(error) };
    message('처리 중 오류가 발생했습니다.\n' + error);
    $('status').textContent = '오류가 발생했습니다. 다시 시도해주세요.';
  } finally {
    await stopProgress(session);
    finishLoading(session, outcome);
    setBusy(false);
  }
}

function clearPreview() {
  previewState = null;
  $('previewtitle').textContent = 'PDF 미리보기';
  $('previewhint').textContent = 'Excel의 인쇄 영역과 용지 설정을 반영합니다.';
  $('viewer').innerHTML = '<div class="empty"><div class="symbol">▤</div>' +
    '<strong>저장될 모습을 먼저 확인하세요</strong>' +
    '<span>파일과 시트를 선택한 뒤<br>미리보기 버튼을 눌러주세요.</span></div>';
}

function updateFileSummary(file) {
  const elements = fileElements.get(file.id);
  if (!elements) return;
  elements.meta.textContent = file.result || `${names(file).length}개 시트 선택 · PDF 1개`;
  elements.row.classList.toggle('active', file.id === active);
  elements.row.setAttribute('aria-pressed', String(file.id === active));
}

function selectFile(file) {
  if (busy || file.id === active) return;
  active = file.id;
  clearPreview();
  files.forEach(updateFileSummary);
  renderSheets();
  updateControls();
}

function renderFiles() {
  const list = $('files');
  $('files-column').classList.toggle('has-files', files.length > 0);
  list.replaceChildren();
  fileElements.clear();
  if (!files.length) list.innerHTML = '<div class="empty"><strong>엑셀 파일을 추가하세요</strong>' +
    '<span>여러 엑셀 파일을<br>여기에 끌어 놓으세요.</span></div>';
  files.forEach((file) => {
    const row = document.createElement('div');
    row.className = 'file';
    row.tabIndex = 0;
    row.setAttribute('role', 'button');
    row.setAttribute('aria-label', file.name + ' 시트 선택');
    row.onclick = () => selectFile(file);
    row.onkeydown = (event) => {
      if (event.target === row && ['Enter', ' '].includes(event.key)) {
        event.preventDefault();
        selectFile(file);
      }
    };
    const top = document.createElement('div');
    top.className = 'filetop';
    const title = document.createElement('div');
    title.className = 'filename';
    title.textContent = file.name;
    title.title = file.path;
    const remove = document.createElement('button');
    remove.className = 'remove';
    remove.textContent = '×';
    remove.title = '파일 제거';
    remove.setAttribute('aria-label', file.name + ' 제거');
    remove.onclick = (event) => {
      event.stopPropagation();
      work(async () => {
        await api().remove_file(file.id);
        files = files.filter((item) => item.id !== file.id);
        if (active === file.id) {
          active = files[0]?.id || null;
          clearPreview();
          renderSheets();
        }
        renderFiles();
        $('status').textContent = `총 ${files.length}개 파일이 준비되었습니다.`;
      }, '파일 목록을 정리하는 중…');
    };
    top.append(title, remove);
    const meta = document.createElement('div');
    meta.className = 'meta';
    row.append(top, meta);
    list.append(row);
    fileElements.set(file.id, { row, meta, remove });
    updateFileSummary(file);
  });
}

function selectionChanged(file) {
  file.result = '';
  clearPreview();
  updateFileSummary(file);
  updateControls();
}

function renderSheets() {
  const file = current();
  $('sheets').replaceChildren();
  sheetElements = [];
  if (!file) return;
  file.sheets.forEach((sheet, index) => {
    const row = document.createElement('div');
    row.className = 'sheet';
    const check = document.createElement('input');
    check.type = 'checkbox';
    check.id = `sheet-${file.id}-${index}`;
    check.checked = sheet.selected;
    const label = document.createElement('label');
    label.htmlFor = check.id;
    label.textContent = sheet.name + (!sheet.visible ? ' (숨김)' : '');
    if (!sheet.visible) label.className = 'muted';
    check.onchange = () => {
      sheet.selected = check.checked;
      selectionChanged(file);
    };
    const view = document.createElement('button');
    view.textContent = '보기';
    view.title = '이 시트만 미리보기';
    view.setAttribute('aria-label', sheet.name + ' 미리보기');
    view.onclick = () => showPreview([sheet.name], sheet.name);
    row.append(check, label, view);
    $('sheets').append(row);
    sheetElements.push({ sheet, check, view });
  });
}

// Preserve list DOM, scroll positions and focus on busy changes/page navigation.
function updateControls() {
  const file = current();
  const count = files.filter((item) => names(item).length).length;
  $('filecount').textContent = files.length;
  $('sheetcount').textContent = file ? `${names(file).length} / ${file.sheets.length}` : 0;
  $('convert').textContent = count ? `${count}개 파일 PDF 변환` : '일괄 PDF 변환';
  $('convert').disabled = busy || !count || !folder || !ready;
  ['add', 'folder', 'openfolder'].forEach((id) => { $(id).disabled = busy || !ready; });
  ['all', 'none'].forEach((id) => { $(id).disabled = busy || !ready || !file; });
  $('preview').disabled = busy || !ready || !file || !names(file).length;
  $('prev').disabled = busy || !previewState || previewState.index === 0;
  $('next').disabled = busy || !previewState || previewState.index >= previewState.pages - 1;
  $('pages').textContent = previewState ? `${previewState.index + 1} / ${previewState.pages}` : '—';
  fileElements.forEach(({ row, remove }) => {
    remove.disabled = busy || !ready;
    row.setAttribute('aria-disabled', String(busy || !ready));
  });
  sheetElements.forEach(({ sheet, check, view }) => {
    check.disabled = view.disabled = busy || !ready || !sheet.visible;
  });
}

async function showPreview(selected, label) {
  const file = current();
  if (!file || busy || !ready) return;
  clearPreview();
  await work(async () => {
    const result = await api().preview(file.id, selected);
    if (result.error) {
      message(result.error);
      $('status').textContent = '미리보기를 만들지 못했습니다.';
      return { type: 'error', detail: result.error };
    }
    if (result.page.error) throw Error(result.page.error);
    previewState = { token: result.token, pages: result.pages, index: 0 };
    const image = document.createElement('img');
    image.className = 'pageimage';
    image.src = result.page.image;
    image.alt = 'PDF 인쇄 미리보기';
    $('viewer').replaceChildren(image);
    $('previewtitle').textContent = label || file.name;
    $('previewhint').textContent = `${selected.length}개 시트 · ${result.pages}페이지`;
    $('status').textContent = '미리보기가 준비되었습니다.';
  }, '선택한 시트의 미리보기를 준비하고 있습니다.', 'preview', { file: file.name, preview: true });
}

async function addFiles(loader, text = '파일 선택창에서 여러 파일을 선택하세요.', options = { waiting: true }) {
  await work(async () => {
    const result = await loader();
    const errors = [];
    let added = 0;
    result.forEach((file) => {
      if (file.error) { errors.push(file.name + ': ' + file.error); return; }
      file.sheets.forEach((sheet) => { sheet.selected = sheet.visible; });
      files.push(file);
      added++;
    });
    if (!active && files.length) { active = files[0].id; clearPreview(); }
    if (errors.length) message(errors.join('\n'));
    $('status').textContent = added
      ? `${added}개 파일 추가 · 총 ${files.length}개 준비되었습니다.`
      : errors.length ? `파일 읽기 실패 ${errors.length}개 · 오류 내용을 확인하세요.`
        : `새로 추가된 파일이 없습니다. 총 ${files.length}개 파일이 준비되었습니다.`;
    renderFiles();
    renderSheets();
    return { type: errors.length ? (added ? 'partial' : 'error') : added ? 'success' : 'empty', detail: $('status').textContent };
  }, text, 'import', options);
}

function addDroppedFiles(paths) {
  document.body.classList.remove('dropactive');
  if (!ready || busy) {
    message('현재 작업이 끝난 뒤 파일을 다시 끌어 놓아주세요.');
    return;
  }
  return addFiles(() => api().load_paths(paths), '끌어 놓은 파일을 확인하고 있습니다.', { total: paths.length });
}

function setAllSelected(selected) {
  const file = current();
  if (!file || busy) return;
  sheetElements.forEach(({ sheet, check }) => {
    sheet.selected = selected && sheet.visible;
    check.checked = sheet.selected;
  });
  selectionChanged(file);
}

async function exportFiles() {
  await work(async () => {
    const requests = files.filter((file) => names(file).length)
      .map((file) => ({ id: file.id, sheets: names(file) }));
    const result = await api().export_batch(requests, folder);
    if (result.error) throw Error(result.error);
    let success = 0;
    const errors = [];
    result.results.forEach((item) => {
      const file = files.find((file) => file.id === item.id);
      if (item.error) {
        if (file) file.result = '오류 · 다시 시도해주세요';
        errors.push((file?.name || '파일') + ': ' + item.error);
      } else {
        success++;
        if (file) file.result = '완료 · ' + item.name;
      }
      if (file) updateFileSummary(file);
    });
    $('status').textContent = `변환 완료: 성공 ${success}개` + (errors.length ? ` · 실패 ${errors.length}개` : '');
    message(`${success}개 PDF를 저장했습니다.\n${folder}` + (errors.length ? '\n\n' + errors.join('\n') : ''));
    return { type: errors.length ? (success ? 'partial' : 'error') : 'success', detail: $('status').textContent };
  }, '파일별 PDF 저장을 준비하고 있습니다.', 'export', { total: files.filter((file) => names(file).length).length });
}

async function changePage(delta) {
  if (!previewState || busy) return;
  const index = previewState.index + delta;
  if (index < 0 || index >= previewState.pages) return;
  await work(async () => {
    const result = await api().preview_page(previewState.token, index);
    if (result.error) throw Error(result.error);
    previewState.index = index;
    $('viewer').querySelector('img').src = result.image;
    $('viewer').scrollTop = 0;
    $('status').textContent = '미리보기가 준비되었습니다.';
  }, `${index + 1}페이지를 화면에 표시하고 있습니다.`, 'page', { file: current()?.name || '', preview: true, page: index + 1 });
}

// Status requests are serial and exist only during an operation. A timed-out
// auxiliary request is not retried automatically while it might still be pending.
function withTimeout(promise, milliseconds, label) {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(Error(label)), milliseconds);
    Promise.resolve(promise).then(
      (value) => { clearTimeout(timer); resolve(value); },
      (error) => { clearTimeout(timer); reject(error); },
    );
  });
}

function makeLoadingPanel() {
  const panel = $('import-progress');
  const heading = document.createElement('div');
  heading.className = 'operation-heading';
  loading.spinner = document.createElement('span');
  loading.spinner.className = 'spinner';
  loading.spinner.setAttribute('aria-hidden', 'true');
  loading.mark = document.createElement('span');
  loading.mark.className = 'operation-mark';
  loading.mark.hidden = true;
  loading.title = document.createElement('div');
  loading.title.className = 'operation-title';
  loading.title.setAttribute('aria-live', 'polite');
  loading.toggle = document.createElement('button');
  loading.toggle.type = 'button';
  loading.toggle.className = 'operation-toggle';
  loading.toggle.setAttribute('aria-controls', 'progress-details');
  loading.toggle.onclick = () => setProgressExpanded(panel.dataset.expanded !== 'true');
  heading.append(loading.spinner, loading.mark, loading.title, loading.toggle);
  loading.stage = document.createElement('div');
  loading.stage.className = 'operation-stage';
  loading.file = document.createElement('div');
  loading.file.className = 'operation-file';
  const counts = document.createElement('div');
  counts.className = 'operation-counts';
  loading.count = document.createElement('span');
  loading.count.setAttribute('aria-live', 'polite');
  loading.elapsed = document.createElement('span');
  counts.append(loading.count, loading.elapsed);
  loading.track = document.createElement('div');
  loading.track.className = 'operation-track';
  loading.track.setAttribute('role', 'progressbar');
  loading.track.setAttribute('aria-label', '파일 처리 진행');
  loading.fill = document.createElement('span');
  loading.fill.className = 'operation-fill';
  loading.track.append(loading.fill);
  progressRows = document.createElement('div');
  progressRows.className = 'operation-details';
  loading.details = document.createElement('div');
  loading.details.id = 'progress-details';
  loading.details.className = 'operation-expanded';
  loading.details.append(loading.stage, loading.track, progressRows);
  panel.replaceChildren(heading, loading.file, counts, loading.details);
  setProgressExpanded(false);
}

function setProgressExpanded(expanded) {
  $('import-progress').dataset.expanded = String(expanded);
  loading.toggle.setAttribute('aria-expanded', String(expanded));
  loading.toggle.textContent = expanded ? '처리 내역 접기' : '처리 내역 펼치기';
  loading.details.hidden = !expanded;
}

function setMeter(processed, total, determinate) {
  loading.track.classList.toggle('indeterminate', !determinate);
  if (determinate) {
    loading.track.setAttribute('aria-valuemin', '0');
    loading.track.setAttribute('aria-valuemax', String(total));
    loading.track.setAttribute('aria-valuenow', String(processed));
    loading.track.setAttribute('aria-valuetext', `${total}개 중 ${processed}개 처리`);
    loading.fill.style.width = `${total ? processed / total * 100 : 0}%`;
  } else {
    ['aria-valuemin', 'aria-valuemax', 'aria-valuenow'].forEach((name) => loading.track.removeAttribute(name));
    loading.track.setAttribute('aria-valuetext', '작업 중');
    loading.fill.style.width = '';
  }
}

function operationLabel(session) {
  return { import: '파일 읽기', preview: 'PDF 미리보기', export: 'PDF 저장', page: '페이지 불러오기', folder: '저장 폴더 선택' }[session.operation] || '작업 처리';
}

function startProgress(operation, options = {}) {
  const session = {
    operation, options, baseline: lastOperationId, stopped: false, timer: null,
    inFlight: null, snapshot: null, readFailed: false, started: Date.now(),
  };
  progressSession = session;
  progressRevision = -1;
  progressRowsKey = '';
  progressRows.replaceChildren();
  const panel = $('import-progress');
  panel.hidden = false;
  panel.dataset.outcome = 'active';
  panel.setAttribute('aria-busy', 'true');
  loading.spinner.hidden = false;
  loading.mark.hidden = true;
  loading.track.hidden = false;
  loading.title.textContent = options.waiting ? '파일 선택 대기' : operationLabel(session);
  if (operation === 'folder') loading.title.textContent = '저장 폴더 선택 대기';
  loading.stage.textContent = options.text || '작업을 준비하고 있습니다.';
  loading.file.textContent = options.file || '';
  loading.elapsed.textContent = '0초 경과';
  loading.count.textContent = options.total ? `0 / ${options.total}개 처리` : '잠시 기다려주세요';
  setProgressExpanded(files.length === 0);
  setMeter(0, options.total || 0, Boolean(options.total && ['import', 'export'].includes(operation)));
  if (options.preview) {
    $('preview-loading').hidden = false;
    $('preview-loading').classList.toggle('page-loading', operation === 'page');
    $('viewer').setAttribute('aria-busy', 'true');
    $('preview-loading-title').textContent = operation === 'page' ? `${options.page}페이지를 불러오고 있어요` : '미리보기를 준비하고 있어요';
    $('preview-loading-detail').textContent = options.file || options.text || '';
  }
  session.timer = setTimeout(() => pollProgress(session), 0);
  return session;
}

async function readProgress(session) {
  if (!['import', 'preview', 'export'].includes(session.operation) || session.readFailed) return;
  try {
    const status = await withTimeout(api().get_status(), 2500, '진행 상태 응답이 지연되었습니다.');
    lastOperationId = Math.max(lastOperationId, status.operation_id || 0);
    if (progressSession !== session || status.operation !== session.operation ||
        status.operation_id <= session.baseline) return;
    session.snapshot = status;
    renderProgress(status, !session.stopped, session);
  } catch (error) {
    session.readFailed = true;
    console.warn('진행 상태를 읽지 못했습니다.', error);
  }
}

async function pollProgress(session) {
  if (session.stopped || progressSession !== session) return;
  loading.elapsed.textContent = `${Math.floor((Date.now() - session.started) / 1000)}초 경과`;
  session.inFlight = readProgress(session);
  await session.inFlight;
  session.inFlight = null;
  if (!session.stopped && progressSession === session) {
    session.timer = setTimeout(() => pollProgress(session), 700);
  }
}

async function stopProgress(session) {
  session.stopped = true;
  clearTimeout(session.timer);
  if (session.inFlight) await session.inFlight;
  await readProgress(session);
  if (progressSession === session) progressSession = null;
}

function renderProgress(status, updateStatus = true, session = progressSession) {
  if (!session || !status.rows.length) return;
  const total = status.total ?? status.rows.length;
  const done = status.completed ?? status.rows.filter((row) => row.state === '완료').length;
  const failed = status.failed ?? status.rows.filter((row) => row.state === '실패').length;
  const skipped = status.skipped ?? status.rows.filter((row) => row.state === '이미 추가됨').length;
  const processed = status.processed ?? done + failed + skipped;
  const currentFile = status.current_file || status.rows.find((row) => ['읽는 중', '변환 중'].includes(row.state))?.name || '';
  loading.title.textContent = operationLabel(session);
  loading.stage.textContent = status.stage;
  loading.file.textContent = currentFile;
  loading.count.textContent = `${processed} / ${total}개 처리` + (failed ? ` · 실패 ${failed}` : '') + (skipped ? ` · 이미 추가 ${skipped}` : '');
  loading.elapsed.textContent = `${status.elapsed}초 경과`;
  setMeter(processed, total, ['import', 'export'].includes(status.operation));
  if (session.options.preview && updateStatus) $('preview-loading-detail').textContent = status.stage;
  if (progressRevision !== status.revision) {
    const key = JSON.stringify(status.rows);
    if (key !== progressRowsKey) {
      const rows = status.rows.map((item) => {
        const row = document.createElement('div');
        row.className = 'import-row' + (item.state === '실패' ? ' error' : '');
        row.textContent = `${item.name} — ${item.state}`;
        if (item.detail) {
          const detail = document.createElement('div');
          detail.className = 'import-detail';
          detail.textContent = item.detail;
          row.append(detail);
        }
        return row;
      });
      progressRows.replaceChildren(...rows);
      progressRowsKey = key;
    }
    progressRevision = status.revision;
  }
  if (updateStatus && status.active && busy) {
    $('status').textContent = `${operationLabel(session)} · ${currentFile || status.stage} · ${processed} / ${total}개`;
  }
}

function finishLoading(session, outcome) {
  const panel = $('import-progress');
  const status = session.snapshot;
  const failed = status?.failed || 0;
  const completed = status?.completed || 0;
  let type = outcome?.type || (failed ? (completed ? 'partial' : 'error') : 'success');
  const empty = type === 'empty' && !status?.rows.length;
  const shortTask = ['page', 'folder'].includes(session.operation) || !session.operation;
  $('preview-loading').hidden = true;
  $('viewer').setAttribute('aria-busy', 'false');
  panel.setAttribute('aria-busy', 'false');
  loading.spinner.hidden = true;
  loading.mark.hidden = false;
  loading.mark.textContent = type === 'error' ? '!' : type === 'partial' ? '!' : '✓';
  setProgressExpanded(false);
  if (empty || (shortTask && type !== 'error')) {
    panel.hidden = true;
    return;
  }
  panel.dataset.outcome = type;
  const suffix = type === 'error' ? '실패' : type === 'partial' ? '일부 완료' : '완료';
  loading.title.textContent = `${operationLabel(session)} ${suffix}`;
  loading.stage.textContent = outcome?.detail || (failed ? `성공 ${completed}개 · 실패 ${failed}개` : $('status').textContent);
  loading.file.textContent = '';
  loading.elapsed.textContent = `${Math.floor((Date.now() - session.started) / 1000)}초 소요`;
  if (status?.rows.length) {
    loading.count.textContent = `성공 ${completed}개 · 실패 ${failed}개` +
      (status.skipped ? ` · 이미 추가 ${status.skipped}개` : '');
  } else {
    loading.count.textContent = type === 'error' ? '오류 발생 · 내역에서 확인' :
      type === 'partial' ? '일부 실패 · 내역에서 확인' : '작업을 마쳤습니다.';
  }
  loading.track.classList.remove('indeterminate');
  if (status?.rows.length && ['import', 'export'].includes(session.operation)) {
    setMeter(status.processed, status.total, true);
  } else {
    loading.track.hidden = true;
  }
}

function showBootHelp() {
  if (ready) return;
  $('boot-help').hidden = false;
  $('boot-retry').hidden = false;
}

async function connectBridge() {
  if (ready || bootConnecting || !window.pywebview?.api?.get_status) return;
  const attempt = ++bootAttempt;
  bootConnecting = true;
  $('boot').hidden = false;
  $('boot').setAttribute('aria-busy', 'true');
  $('boot-spinner').hidden = false;
  $('boot-title').textContent = '시트 PDF를 시작하고 있어요';
  $('boot-detail').textContent = '화면과 파일 처리 기능의 연결을 확인하고 있습니다.';
  $('boot-retry').disabled = true;
  try {
    const status = await withTimeout(api().get_status(), 20000, '프로그램 연결 응답이 없습니다. 다시 확인해주세요.');
    if (attempt !== bootAttempt) return;
    lastOperationId = status.operation_id || 0;
    ready = true;
    clearTimeout(bootTimer);
    $('boot').hidden = true;
    $('boot').setAttribute('aria-busy', 'false');
    document.documentElement.dataset.appReady = 'true';
    updateControls();
  } catch (error) {
    if (attempt !== bootAttempt) return;
    $('boot-spinner').hidden = true;
    $('boot').setAttribute('aria-busy', 'false');
    $('boot-title').textContent = '시작 연결을 확인해주세요';
    $('boot-detail').textContent = String(error.message || error);
    showBootHelp();
  } finally {
    if (attempt === bootAttempt) {
      bootConnecting = false;
      $('boot-retry').disabled = false;
    }
  }
}

$('add').onclick = () => addFiles(() => api().add_files());
$('all').onclick = () => setAllSelected(true);
$('none').onclick = () => setAllSelected(false);
$('preview').onclick = () => { if (current()) showPreview(names(current())); };
$('convert').onclick = exportFiles;
$('prev').onclick = () => changePage(-1);
$('next').onclick = () => changePage(1);
$('folder').onclick = () => work(async () => {
  const value = await api().choose_folder();
  if (value) { folder = value; $('path').textContent = folder; $('openfolder').hidden = false; }
  $('status').textContent = '파일별 시트를 선택하고 변환하세요.';
}, '열린 폴더 선택창에서 저장할 위치를 선택해주세요.', 'folder', { waiting: true });
$('openfolder').onclick = () => work(async () => {
  await api().open_folder(folder);
  $('status').textContent = '저장 폴더를 열었습니다.';
}, '저장 폴더를 여는 중…');

let dragDepth = 0;
document.addEventListener('dragenter', (event) => {
  event.preventDefault();
  if (Array.from(event.dataTransfer?.types || []).includes('Files')) {
    dragDepth++;
    document.body.classList.add('dropactive');
  }
});
document.addEventListener('dragover', (event) => {
  event.preventDefault();
  if (event.dataTransfer) event.dataTransfer.dropEffect = busy ? 'none' : 'copy';
});
document.addEventListener('dragleave', (event) => {
  event.preventDefault();
  if (--dragDepth <= 0) { dragDepth = 0; document.body.classList.remove('dropactive'); }
});
document.addEventListener('drop', (event) => {
  event.preventDefault();
  dragDepth = 0;
  document.body.classList.remove('dropactive');
});
window.addEventListener('pywebviewready', connectBridge);
$('boot-retry').onclick = () => {
  if (!window.pywebview?.api?.get_status) {
    $('boot-detail').textContent = '아직 프로그램과 연결되지 않았습니다. 창을 닫고 다시 실행해주세요.';
    showBootHelp();
    return;
  }
  connectBridge();
};
bootTimer = setTimeout(showBootHelp, 15000);
makeLoadingPanel();
clearPreview();
renderFiles();
renderSheets();
updateControls();

// The bridge may already exist when this deferred script runs.
if (window.pywebview?.api?.get_status) connectBridge();
