const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

class Element {
  constructor(tag = 'div') {
    this.tagName = tag; this.children = []; this.attributes = {}; this.dataset = {}; this.style = {};
    this.textContent = ''; this.replacements = 0; this.hidden = false;
    const classes = new Set();
    this.classList = {
      toggle(name, value) { if (value) classes.add(name); else classes.delete(name); },
      add: (name) => classes.add(name), remove: (name) => classes.delete(name), contains: (name) => classes.has(name),
    };
  }
  setAttribute(name, value) { this.attributes[name] = value; }
  removeAttribute(name) { delete this.attributes[name]; }
  append(...items) { this.children.push(...items); }
  replaceChildren(...items) { this.children = items; this.replacements++; }
  querySelector(tag) { return this.children.find((child) => child.tagName === tag); }
  set innerHTML(value) { this.html = value; this.children = []; this.replacements++; }
  get innerHTML() { return this.html || ''; }
}

function snapshot(active = false, revision = 0, operationId = 0, rows = []) {
  const completed = rows.filter((row) => row.state === '완료').length;
  const failed = rows.filter((row) => row.state === '실패').length;
  const skipped = rows.filter((row) => row.state === '이미 추가됨').length;
  return { operation: 'import', operation_id: operationId, revision, active, elapsed: 3,
    stage: active ? '파일 여는 중' : '파일 읽기 완료', rows, completed, failed, skipped,
    processed: completed + failed + skipped, total: rows.length,
    current_file: rows.find((row) => row.state === '읽는 중')?.name || '' };
}
function deferred() { let resolve, reject; const promise = new Promise((r, j) => { resolve = r; reject = j; }); return { promise, resolve, reject }; }
async function flush() { await new Promise((resolve) => setImmediate(resolve)); }

function createApp({ bridgePresent = true, initialStatus = () => Promise.resolve(snapshot()) } = {}) {
  const elements = new Map(), listeners = new Map(), timers = new Map();
  let timerId = 0, statusCalls = 0, statusResult = initialStatus;
  const bridge = { get_status: () => { statusCalls++; return statusResult(); } };
  const document = {
    body: new Element('body'), documentElement: new Element('html'),
    getElementById(id) { if (!elements.has(id)) elements.set(id, new Element()); return elements.get(id); },
    createElement: (tag) => new Element(tag), createTextNode: (text) => ({ textContent: text }), addEventListener() {},
  };
  const window = { addEventListener: (event, fn) => listeners.set(event, fn) };
  if (bridgePresent) window.pywebview = { api: bridge };
  const context = vm.createContext({ document, window, console, Date,
    setTimeout: (fn, delay) => { const id = ++timerId; timers.set(id, { fn, delay }); return id; },
    clearTimeout: (id) => timers.delete(id),
  });
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../ui/app.js'), 'utf8'), context);
  return { context, elements, timers, bridge, document,
    run: (code) => vm.runInContext(code, context),
    attachBridge() { window.pywebview = { api: bridge }; return listeners.get('pywebviewready')(); },
    setStatus(fn) { statusResult = fn; }, calls: () => statusCalls,
    fireTimer(delay) {
      const found = [...timers.entries()].find(([, timer]) => timer.delay === delay);
      assert.ok(found, `timer ${delay} exists`);
      timers.delete(found[0]); return found[1].fn();
    },
  };
}

(async () => {
  // HTML displays boot UI before the bridge, and startup help uses no fake percent.
  const html = fs.readFileSync(path.join(__dirname, '../ui/index.html'), 'utf8');
  assert.match(html, /id="boot"[^>]*aria-busy="true"/);
  assert.doesNotMatch(html.match(/<div id="boot"[^>]*>/)[0], /hidden/);
  const delayed = createApp({ bridgePresent: false });
  assert.equal(delayed.calls(), 0);
  assert.equal(delayed.run('ready'), false);
  delayed.fireTimer(15000);
  assert.equal(delayed.elements.get('boot-help').hidden, false);
  await delayed.attachBridge();
  assert.equal(delayed.document.documentElement.dataset.appReady, 'true');
  assert.equal(delayed.elements.get('boot').hidden, true);
  assert.equal(delayed.timers.size, 0);

  // Bridge already available: handshake before controls/overlay become ready.
  const firstHandshake = deferred();
  const startup = createApp({ initialStatus: () => firstHandshake.promise });
  assert.equal(startup.run('ready'), false);
  assert.notEqual(startup.document.documentElement.dataset.appReady, 'true');
  firstHandshake.reject(Error('연결 실패'));
  await flush();
  assert.equal(startup.run('ready'), false);
  assert.equal(startup.elements.get('boot').hidden, false);
  assert.equal(startup.elements.get('boot-retry').disabled, false);
  startup.setStatus(() => Promise.resolve(snapshot()));
  await startup.elements.get('boot-retry').onclick();
  await flush();
  assert.equal(startup.run('ready'), true);
  assert.equal(startup.elements.get('boot').hidden, true);
  assert.equal(startup.timers.size, 0, 'no idle timers after boot');

  const app = createApp();
  await flush();
  assert.equal(app.timers.size, 0);
  const initialCalls = app.calls();
  const finished = deferred(), pendingStatus = deferred();
  app.context.finished = finished.promise;
  app.setStatus(() => pendingStatus.promise);
  const work = app.run("work(async () => { await finished; $('status').textContent = '완료'; }, '선택 대기', 'import', {waiting:true})");
  assert.equal(app.run('loading.title.textContent'), '파일 선택 대기');
  const polling = app.fireTimer(0);
  assert.equal(app.calls(), initialCalls + 1);
  assert.equal([...app.timers.values()].filter((timer) => timer.delay === 700).length, 0, 'no overlap while status pending');
  finished.resolve(); await flush();
  const final = snapshot(false, 2, 1, [{ name: 'A.xlsx', state: '완료', detail: '' }]);
  app.setStatus(() => Promise.resolve(final));
  pendingStatus.resolve(snapshot(true, 1, 1, [{ name: 'A.xlsx', state: '읽는 중', detail: '' }]));
  await polling; await work;
  assert.equal(app.elements.get('status').textContent, '완료', 'late active response cannot replace final footer');
  assert.equal(app.elements.get('import-progress').dataset.outcome, 'success');
  assert.equal(app.timers.size, 0);
  assert.equal(app.run('busy'), false);
  assert.equal(app.run('progressSession'), null);

  // New picker must never display the prior operation's rows, even same operation.
  const cancel = deferred(); app.context.cancelled = cancel.promise;
  app.setStatus(() => Promise.resolve(final));
  const cancelWork = app.run("work(async () => { await cancelled; return {type:'empty'}; }, '파일 선택 대기', 'import', {waiting:true})");
  await app.fireTimer(0);
  assert.equal(app.run('progressRows.children.length'), 0);
  assert.equal(app.run('loading.title.textContent'), '파일 선택 대기');
  app.setStatus(() => Promise.resolve(snapshot(false, 3, 2, [])));
  cancel.resolve(); await cancelWork;
  assert.equal(app.elements.get('import-progress').hidden, true, 'cancel hides fresh/old loading panel');
  assert.equal(app.timers.size, 0);

  // Actual file completion (including failure/skip), not elapsed time, sets the bar.
  app.context.actual = snapshot(true, 10, 3, [
    { name: 'A.xlsx', state: '완료', detail: '' }, { name: 'B.xlsx', state: '실패', detail: '읽기 오류' },
    { name: 'C.xlsx', state: '이미 추가됨', detail: '' }, { name: 'D.xlsx', state: '읽는 중', detail: '' },
  ]);
  app.run("var session = startProgress('import'); renderProgress(actual, true, session)");
  assert.equal(app.run("loading.track.attributes['aria-valuenow']"), '3');
  assert.equal(app.run("loading.track.attributes['aria-valuemax']"), '4');
  assert.equal(app.run('loading.fill.style.width'), '75%');
  assert.equal(app.run('loading.file.textContent'), 'D.xlsx');
  const replacements = app.run('progressRows.replacements');
  app.run('actual.elapsed = 30; renderProgress(actual, true, session)');
  assert.equal(app.run('progressRows.replacements'), replacements, 'elapsed-only response preserves rows');
  app.run("finishLoading(session, {type:'partial',detail:'성공 1개 · 실패 1개'})");
  assert.equal(app.elements.get('import-progress').dataset.outcome, 'partial');
  assert.match(app.run('loading.title.textContent'), /일부 완료/);
  app.setStatus(() => Promise.resolve(app.context.actual));
  await app.run('stopProgress(session)');

  // Keep prior page behind page overlay; no backend status polling is needed for raster navigation.
  app.context.fixture = { id: 'f', name: 'one.xlsx', path: 'C:\\one.xlsx', sheets: [{ name: '요약', visible: true, selected: true }] };
  app.run("files=[fixture]; active='f'; renderFiles(); renderSheets(); previewState={token:'old',pages:2,index:0}; var img=document.createElement('img'); img.src='old-page'; $('viewer').replaceChildren(img)");
  const page = deferred(); app.bridge.preview_page = () => page.promise;
  const callsBeforePage = app.calls();
  const pageWork = app.run('changePage(1)');
  assert.equal(app.elements.get('preview-loading').hidden, false);
  assert.equal(app.run("$('viewer').querySelector('img').src"), 'old-page');
  app.run('setBusy(true)'); await app.run("showPreview(['요약'])");
  assert.equal(app.run('previewState.token'), 'old');
  page.resolve({ image: 'new-page' }); await pageWork;
  assert.equal(app.elements.get('preview-loading').hidden, true);
  assert.equal(app.run("$('viewer').querySelector('img').src"), 'new-page');
  assert.equal(app.calls(), callsBeforePage, 'page navigation avoids backend status queries');
  assert.equal(app.timers.size, 0);
  const row = app.elements.get('sheets').children[0];
  assert.equal(row.children[1].htmlFor, row.children[0].id);

  // Processing history is optional while busy; completion returns space to files.
  const fileRow = app.elements.get('files').children[0];
  app.run("var historySession = startProgress('import', {total:4}); setBusy(true)");
  assert.equal(app.run("loading.toggle.attributes['aria-expanded']"), 'false', 'existing files get compact history by default');
  assert.equal(app.run('loading.toggle.type'), 'button', 'native button supports Enter/Space');
  assert.equal(app.run("loading.toggle.attributes['aria-controls']"), 'progress-details');
  app.run('loading.toggle.onclick()');
  assert.equal(app.run("loading.toggle.attributes['aria-expanded']"), 'true', 'can expand during busy work');
  assert.equal(app.run('loading.toggle.textContent'), '처리 내역 접기');
  app.run('renderProgress(actual, true, historySession)');
  assert.equal(app.run("loading.toggle.attributes['aria-expanded']"), 'true', 'status refresh preserves manual expansion');
  app.run('loading.toggle.onclick()');
  assert.equal(app.run('loading.details.hidden'), true);
  assert.equal(app.run('loading.file.textContent'), 'D.xlsx', 'current file remains visible when history collapses');
  assert.match(app.run('loading.count.textContent'), /실패 1/);
  assert.equal(app.elements.get('files').children[0], fileRow, 'history toggle never rebuilds file selection');
  assert.equal(app.run('active'), 'f');
  app.run("loading.toggle.onclick(); historySession.snapshot=actual; finishLoading(historySession, {type:'partial',detail:'성공 1개 · 실패 1개'})");
  assert.equal(app.run("loading.toggle.attributes['aria-expanded']"), 'false', 'completion auto-collapses history');
  assert.equal(app.run('loading.details.hidden'), true);
  assert.match(app.run('loading.count.textContent'), /성공 1개 · 실패 1개/);
  assert.equal(app.elements.get('import-progress').hidden, false, 'compact failure summary persists');
  assert.equal(app.elements.get('files').children[0], fileRow);
  app.run('historySession.readFailed=true');
  await app.run('stopProgress(historySession)');
  app.run('setBusy(false)');
  app.context.secondFile = { id: 'f2', name: 'two.xlsx', path: 'C:\\two.xlsx', sheets: [{name:'상세',visible:true,selected:true}] };
  app.run('files.push(secondFile); renderFiles(); selectFile(secondFile)');
  assert.equal(app.run('active'), 'f2', 'file selection remains functional after collapsing history');
  assert.equal(app.elements.get('sheets').children[0].children[1].textContent, '상세');

  // Auxiliary status timeout cannot keep the UI busy after the primary job ended.
  const hung = deferred(), job = deferred(); app.context.job = job.promise;
  app.setStatus(() => hung.promise);
  const bounded = app.run("work(async()=>{await job; $('status').textContent='저장 완료';}, '저장 준비', 'export')");
  const hangingPoll = app.fireTimer(0);
  app.fireTimer(2500); await hangingPoll;
  job.resolve(); await bounded;
  assert.equal(app.run('busy'), false);
  assert.equal(app.elements.get('status').textContent, '저장 완료');
  assert.equal(app.timers.size, 0);
  console.log('PASS: loading lifecycle, serial/late/timeout guards, actual counts, busy history toggle, completion auto-collapse, persistent failure summary, unaffected file selection');
})().catch((error) => { console.error(error); process.exitCode = 1; });
