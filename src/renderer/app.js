'use strict';
// HWP Universal Tool renderer: file list, options, progress. The main process plans destinations and runs the worker.
const bridge = window.api;   // not "api": that name is the global the preload exposes
const $ = (id) => document.getElementById(id);

const ERR = {
  read: '원본 파일을 읽을 수 없음 (경로·권한·OneDrive 동기화 상태 확인)',
  open: '한글에서 문서를 열 수 없음 (손상되었거나 암호가 걸린 문서일 수 있음)',
  print: 'PDF 인쇄·저장 명령이 실패함',
  nopdf: 'PDF가 만들어지지 않음',
  nopages: '인쇄 설정의 쪽 범위·홀짝 조건에 맞는 쪽이 없어 PDF를 만들지 않음',
  dst: '저장 폴더를 만들 수 없음',
  save: '한글이 이 형식으로 저장하지 못함 (배포용 문서·암호가 걸린 문서일 수 있음)',
  verify: '저장한 파일을 한글에서 다시 열 수 없음',
  copy: '결과 파일을 저장할 수 없음 (같은 이름의 파일이 다른 프로그램에서 열려 있는지 확인)',
  target: '알 수 없는 변환 형식',
  timeout: '제한 시간 초과로 중단함 (한글이 대화상자 등에서 멈춘 것으로 보임)',
  printer: 'Hancom PDF 변환기가 PDF를 만들지 않음 (맨 앞의 관리자 권한·보안 프로그램 창을 처리한 뒤 다시 시도)',
  crash: '변환 도중 한글이 종료됨',
  nocom: '한글(HWP) 자동화 개체를 만들 수 없음 (한컴오피스 한글 설치 확인)',
  spawn: '변환 프로그램(PowerShell)을 실행할 수 없음',
  worker: '변환 프로그램이 파일을 처리하지 못함',
  error: '알 수 없는 오류',
};
const STATUS = {
  wait: ['대기', 'pill-wait'], run: ['변환 중', 'pill-run'], done: ['완료', 'pill-done'], fail: ['실패', 'pill-fail'], skip: ['건너뜀', 'pill-skip'],
};
const TARGET = {
  pdf: { label: 'PDF', ext: '.pdf', hint: 'hwp·hwpx 문서를 PDF로 만듦. 변환 방식·인쇄 설정·압축은 아래에서 선택.' },
  hwp: { label: 'HWP', ext: '.hwp', hint: 'hwpx 문서를 한글 기본 형식(.hwp)으로 저장함. 이미 hwp인 파일은 건너뜀. 저장한 파일을 다시 열어 쪽수·글자가 원본과 같은지 확인함.' },
  hwpx: { label: 'HWPX', ext: '.hwpx', hint: 'hwp 문서를 개방형 형식(.hwpx)으로 저장함. 이미 hwpx인 파일은 건너뜀. 저장한 파일을 다시 열어 쪽수·글자가 원본과 같은지 확인함.' },
};
const ICON = {
  open: '<svg viewBox="0 0 24 24"><path d="M14 3h7v7M21 3l-9 9M19 14v5a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7a2 2 0 0 1 2-2h5"/></svg>',
  folder: '<svg viewBox="0 0 24 24"><path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/></svg>',
  retry: '<svg viewBox="0 0 24 24"><path d="M20 11a8 8 0 1 0-2.3 5.7M20 4v7h-7"/></svg>',
  remove: '<svg viewBox="0 0 24 24"><path d="M6 6l12 12M18 6L6 18"/></svg>',
};

let items = [];             // { id, path, root, name, dir, status, dst, pages, bytes, ms, code, msg, target, ... }
let seq = 0;
let settings = {};
let env = null;
let running = false;
let stopping = false;
let batch = null;           // { total, finished, processed, t0, current }
let lastOutDir = '';
const rowEls = new Map();

// ---------------------------------------------------------------- helpers
function esc(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}
function baseName(p) { return String(p || '').split(/[\\/]/).pop(); }
function dirName(p) {
  const s = String(p || '');
  const i = Math.max(s.lastIndexOf('\\'), s.lastIndexOf('/'));
  return i > 0 ? s.slice(0, i) : '';
}
function fmtBytes(n) {
  if (n == null) return '';
  if (n < 1024) return n + ' B';
  if (n < 1048576) return Math.round(n / 1024) + ' KB';
  return (n / 1048576).toFixed(1) + ' MB';
}
function fmtSec(ms) {
  const s = ms / 1000;
  if (s < 60) return s.toFixed(1) + '초';
  const m = Math.floor(s / 60);
  return m + '분 ' + Math.round(s - m * 60) + '초';
}
function setStatus(text) { $('status').textContent = text; }
function curTarget() { return TARGET[settings.target] ? settings.target : 'pdf'; }
function extOf(p) { const m = /\.[^.\\/]+$/.exec(String(p || '')); return m ? m[0].toLowerCase() : ''; }
// a file the current target would convert (HWP/HWPX sources already in that format are skipped)
function convertible(it) { const t = curTarget(); return t === 'pdf' || extOf(it.path) !== TARGET[t].ext; }

// ---------------------------------------------------------------- list
function newItem(e) {
  return { id: 'f' + (++seq), path: e.path, root: e.root || null, name: baseName(e.path), dir: dirName(e.path), status: 'wait', dst: '', pages: null, bytes: null, ms: null, code: '', msg: '',
    cstate: '', before: null, cmsg: '',     // cstate: '' | run | done | same | fail (compression)
    target: '', skipWhy: '', pages2: null, same: null };   // target of the result shown; skipWhy: same | exists
}

function rowHtml(it) {
  const [label, cls] = STATUS[it.status] || STATUS.wait;
  const pill = `<span class="pill ${cls}">${it.status === 'run' ? '<span class="spin"></span>' : ''}${label}</span>`;
  let result = '<div class="rmain dim">—</div>';
  let resultTitle = '';
  if (it.status === 'run') {
    result = `<div class="rmain">${esc(baseName(it.dst) || '')}</div><div class="rsub">변환 중…</div>`;
    resultTitle = it.dst;
  } else if (it.status === 'done') {
    const elsewhere = dirName(it.dst).toLowerCase() !== it.dir.toLowerCase();
    let size = esc(fmtBytes(it.bytes));
    if (it.cstate === 'run') size += ' · 압축 중…';
    else if (it.cstate === 'done') {
      size = `${esc(fmtBytes(it.before))} → <span class="saved">${esc(fmtBytes(it.bytes))}</span> (${Math.round((100 * it.bytes) / it.before)}%)`;
    } else if (it.cstate === 'same') size += ' · 압축해도 줄지 않음';
    else if (it.cstate === 'fail') size += ' · 압축 못 함';
    let check = '';
    if (it.same === false || (it.pages2 != null && it.pages2 !== it.pages)) {
      check = `<span class="differ">다시 열어 보니 원본과 다름${it.pages2 !== it.pages ? ` (${it.pages2}쪽)` : ''}</span>`;
    } else if (it.same === true) check = '<span class="checked">다시 열어 확인함</span>';
    const sub = [size, check, it.ms != null ? fmtSec(it.ms) : '', elsewhere ? esc(dirName(it.dst)) : ''].filter(Boolean).join(' · ');
    result = `<div class="rmain">${esc(baseName(it.dst))}</div><div class="rsub">${sub}</div>`;
    resultTitle = it.dst + (it.cmsg ? '\n' + it.cmsg : '')
      + (it.same === false ? '\n저장한 파일을 다시 열어 비교한 글자가 원본과 다름. 한글에서 열어 확인 필요' : '');
  } else if (it.status === 'fail') {
    result = `<div class="rmain err">${esc(ERR[it.code] || ERR.error)}</div>`;
    resultTitle = it.msg || '';
  } else if (it.status === 'skip') {
    if (it.skipWhy === 'same') {
      result = `<div class="rmain">이미 ${esc((TARGET[it.target] || TARGET.pdf).label)} 문서라 건너뜀</div>`;
    } else {
      result = `<div class="rmain">같은 이름의 파일이 있어 건너뜀</div><div class="rsub">${esc(baseName(it.dst))}</div>`;
      resultTitle = it.dst;
    }
  }
  const dis = running ? ' disabled' : '';
  const btn = (act, title, extra) => `<button class="icon-btn" data-act="${act}" data-id="${it.id}" title="${title}"${extra || ''}>${ICON[act === 'show' ? 'folder' : act]}</button>`;
  let acts = '';
  if (it.status === 'done') acts = btn('open', '결과 파일 열기') + btn('show', '폴더에서 보기') + btn('retry', '다시 변환', dis);
  else if (it.status === 'fail') acts = btn('retry', '다시 변환', dis) + btn('remove', '목록에서 빼기', dis);
  else if (it.status === 'skip') acts = (it.dst && it.skipWhy !== 'same' ? btn('show', '기존 파일 위치 보기') : '') + btn('remove', '목록에서 빼기', dis);
  else if (it.status === 'wait') acts = btn('remove', '목록에서 빼기', dis);
  return `<td>${pill}</td>`
    + `<td title="${esc(it.path)}"><div class="fname">${esc(it.name)}</div><div class="fdir">${esc(it.dir)}</div></td>`
    + `<td title="${esc(resultTitle)}">${result}</td>`
    + `<td class="num">${it.pages != null ? it.pages : ''}</td>`
    + `<td><div class="acts">${acts}</div></td>`;
}

function updateRow(it) {
  const tr = rowEls.get(it.id);
  if (!tr) return;
  tr.className = it.status === 'run' ? 'is-run' : '';
  tr.innerHTML = rowHtml(it);
}

function rebuild() {
  const tbody = $('rows');
  tbody.textContent = '';
  rowEls.clear();
  const frag = document.createDocumentFragment();
  for (const it of items) {
    const tr = document.createElement('tr');
    tr.dataset.id = it.id;
    tr.className = it.status === 'run' ? 'is-run' : '';
    tr.innerHTML = rowHtml(it);
    rowEls.set(it.id, tr);
    frag.appendChild(tr);
  }
  tbody.appendChild(frag);
  $('empty').classList.toggle('hidden', items.length > 0);
  $('list').classList.toggle('hidden', items.length === 0);
  refreshSummary();
}

function counts() {
  const c = { total: items.length, wait: 0, run: 0, done: 0, fail: 0, skip: 0 };
  for (const it of items) c[it.status]++;
  return c;
}

function refreshSummary() {
  const c = counts();
  $('summary').innerHTML = items.length
    ? `<span>전체<b>${c.total}</b></span><span>대기<b>${c.wait + c.run}</b></span><span class="s-ok">완료<b>${c.done}</b></span>`
      + (c.fail ? `<span class="s-bad">실패<b>${c.fail}</b></span>` : '')
      + (c.skip ? `<span class="s-skip">건너뜀<b>${c.skip}</b></span>` : '')
    : '<span>목록이 비어 있음</span>';
  const todo = items.filter((i) => (i.status === 'wait' || i.status === 'fail') && convertible(i)).length;
  const blocked = env && !env.com;
  const label = TARGET[curTarget()].label;
  $('start').disabled = running || todo === 0 || blocked;
  $('start').textContent = todo ? `${label}로 변환 (${todo}개)` : `${label}로 변환`;
  $('clearDone').disabled = running || !(c.done + c.skip);
  $('clearAll').disabled = running || !items.length;
  $('addFiles').disabled = running;
  $('addFolder').disabled = running;
}

function addResult(res, what) {
  const known = new Set(items.map((i) => i.path.toLowerCase()));
  let added = 0;
  let dup = 0;
  for (const e of (res && res.entries) || []) {
    const k = e.path.toLowerCase();
    if (known.has(k)) { dup++; continue; }
    known.add(k);
    items.push(newItem(e));
    added++;
  }
  rebuild();
  if (!res) return;
  const parts = [];
  if (added) parts.push(`${added}개 추가함`);
  else if (what === 'folder' && !dup) parts.push(settings.recursive ? '폴더(하위 폴더 포함)에 hwpx·hwp 파일이 없음' : '폴더에 hwpx·hwp 파일이 없음 (하위 폴더는 「하위 폴더 포함」 선택 시 검색)');
  if (dup) parts.push(`이미 목록에 있는 ${dup}개 제외`);
  if (res.ignored) parts.push(`hwpx·hwp가 아닌 항목 ${res.ignored}개 무시`);
  if (res.truncated) parts.push('한 번에 20,000개까지만 추가함');
  if (parts.length) setStatus(parts.join(' · '));
}

// ---------------------------------------------------------------- options
function applySettings() {
  const t = curTarget();
  for (const r of document.querySelectorAll('input[name="target"]')) r.checked = r.value === t;
  $('targetHint').textContent = TARGET[t].hint;
  $('pdfMethodCard').classList.toggle('hidden', t !== 'pdf');
  $('pdfCompressCard').classList.toggle('hidden', t !== 'pdf');
  $('envPrinter').classList.toggle('hidden', t !== 'pdf');
  $('conflictRename').textContent = `새 이름으로 저장 (예: 문서 (1)${TARGET[t].ext})`;
  for (const r of document.querySelectorAll('input[name="method"]')) r.checked = r.value === settings.method;
  for (const r of document.querySelectorAll('input[name="outMode"]')) r.checked = r.value === settings.outMode;
  $('outDir').textContent = settings.outDir || '폴더를 선택하지 않음';
  $('outDir').title = settings.outDir || '';
  $('keepTree').checked = !!settings.keepTree;
  $('conflict').value = settings.conflict || 'rename';
  $('recursive').checked = !!settings.recursive;
  $('openWhenDone').checked = !!settings.openWhenDone;
  $('timeoutSec').value = settings.timeoutSec || 180;
  $('compress').checked = settings.compress !== false;
  $('compressLevel').value = settings.compressLevel || 'recommended';
  $('compressLevelBox').classList.toggle('off', settings.compress === false);
  const folder = settings.outMode === 'folder';
  $('outDirBox').classList.toggle('off', !folder);
  $('keepTreeBox').classList.toggle('off', !folder);
  $('pdfPrintCard').classList.toggle('hidden', t !== 'pdf');
  applyPrint();
}

// ---------------------------------------------------------------- print options (Hancom PDF printer route)
// The main process keeps the defaults (PRINT_DEFAULTS) and normalises what is saved; this mirrors only what the
// badges compare against.
const PR_FLAG_DEFAULTS = { image: true, drawObj: true, formObj: true, clickHere: false, markPen: false, revision: true, memo: false,
  memoContents: false, barcode: true, pronounce: false, wallPaper: false };
const LAYOUT_HINT = {
  single: '원본 1쪽을 PDF 1쪽으로 만듦. 문서에 모아 찍기 같은 인쇄 방식이 저장되어 있어도 따르지 않음.',
  doc: '문서마다 저장된 인쇄 방식(모아 찍기 등)과 배율을 그대로 씀. 한글에서 그 문서를 인쇄할 때와 같은 배치.',
  auto: '쪽 크기를 프린터 용지(보통 A4)와 비교해 한 장에 들어가는 만큼 모아 찍음.',
  fit: '모든 쪽을 프린터 용지(보통 A4) 크기에 맞춰 늘리거나 줄임.',
  tile: '쪽을 확대해 여러 장에 나눠 찍음. 큰 표·도면을 이어 붙여 볼 때 사용.',
  booklet: '반으로 접으면 소책자가 되도록 두 쪽씩 순서를 바꿔 한 장에 배치함.',
};
function nupHint(n) { return `프린터 용지(보통 A4) 한 장에 원본 ${n}쪽을 줄여 배치함.`; }
function pr() { return settings.print || {}; }
function wmOf() { return pr().wm || {}; }

function applyPrint() {
  const p = pr();
  const w = wmOf();
  if (!p.layout) return;
  const saveas = effectiveMethod() === 'saveas';
  $('prSaveasNote').classList.toggle('hidden', !saveas);
  for (const sec of document.querySelectorAll('.pr-sec')) sec.classList.toggle('off', saveas);   // layout only for SaveAs
  $('prLayout').value = p.layout;
  const nup = /^nup(\d+)$/.exec(p.layout);
  $('prLayoutHint').textContent = nup ? nupHint(nup[1]) : LAYOUT_HINT[p.layout] || '';
  $('prTileBox').classList.toggle('hidden', p.layout !== 'tile');
  $('prZoom').value = p.zoom;
  $('prOverlap').value = p.overlap;
  for (const r of document.querySelectorAll('input[name="prRange"]')) r.checked = r.value === p.range;
  $('prRangeBox').classList.toggle('off', p.range !== 'custom');
  if (document.activeElement !== $('prRangeText')) $('prRangeText').value = p.rangeText || '';
  $('prUsePageNum').checked = !!p.usePageNum;
  $('prEvenOdd').value = String(p.evenOdd);
  $('prReverse').checked = !!p.reverse;
  for (const c of document.querySelectorAll('input[data-pr]')) c.checked = !!p[c.dataset.pr];
  $('prColor').value = String(p.color);
  $('prCropMark').value = String(p.cropMark);
  $('prBinder').value = String(p.binder);
  $('prHead').checked = !!p.head;
  $('prFoot').checked = !!p.foot;
  $('prHeadBox').classList.toggle('off', !p.head);
  $('prFootBox').classList.toggle('off', !p.foot);
  for (const t of document.querySelectorAll('input[data-prt]')) if (document.activeElement !== t) t.value = p[t.dataset.prt] || '';
  $('prWmType').value = w.type;
  $('prWmText').classList.toggle('hidden', w.type !== 'text');
  $('prWmImage').classList.toggle('hidden', w.type !== 'image');
  $('prWmCommon').classList.toggle('hidden', w.type === 'keep');
  if (document.activeElement !== $('prWmString')) $('prWmString').value = w.text || '';
  if (document.activeElement !== $('prWmFont')) $('prWmFont').value = w.font || '';
  $('prWmSize').value = w.size;
  $('prWmColor').value = w.color;
  $('prWmAngle').value = w.angle;
  $('prWmImagePath').textContent = w.image || '그림을 선택하지 않음';
  $('prWmImagePath').title = w.image || '';
  $('prWmEffect').value = String(w.effect);
  $('prWmFill').value = String(w.fill);
  $('prWmBright').value = w.brightness;
  $('prWmContrast').value = w.contrast;
  $('prWmAlpha').value = w.transparency;
  $('prWmPos').value = String(w.posPage);
  $('prWmFront').checked = !!w.front;
  $('prWmWashout').checked = w.washout !== false;
  // badges: how many choices of a folded section differ from the defaults
  const nRange = (p.range === 'custom' && String(p.rangeText || '').trim() ? 1 : 0) + (p.evenOdd ? 1 : 0) + (p.reverse ? 1 : 0);
  const nObj = Object.keys(PR_FLAG_DEFAULTS).filter((k) => !!p[k] !== PR_FLAG_DEFAULTS[k]).length
    + (p.color ? 1 : 0) + (p.cropMark ? 1 : 0) + (p.binder ? 1 : 0);
  const nHf = (p.head ? 1 : 0) + (p.foot ? 1 : 0);
  $('prBadgeRange').textContent = nRange ? `${nRange}개 변경` : '';
  $('prBadgeObj').textContent = nObj ? `${nObj}개 변경` : '';
  $('prBadgeHf').textContent = nHf ? '사용' : '';
  $('prBadgeWm').textContent = w.type === 'text' ? '글자' : w.type === 'image' ? '그림' : '';
}

async function savePrint(patch, wmPatch) {
  const next = patch === null ? {} : Object.assign({}, pr(), patch || {});
  if (patch !== null) next.wm = Object.assign({}, wmOf(), wmPatch || {});
  settings.print = next;
  applyPrint();
  try {
    const s = await bridge.setSettings({ print: next });
    if (s && s.print) { settings.print = s.print; applyPrint(); }   // normalised (and the defaults after 기본값으로)
  } catch (e) { /* not fatal */ }
}
function numVal(el, lo, hi, d) {
  const n = Math.round(Number(el.value));
  return Number.isFinite(n) ? Math.min(hi, Math.max(lo, n)) : d;
}
async function save(patch) {
  Object.assign(settings, patch);
  applySettings();
  try { await bridge.setSettings(patch); } catch (e) { /* not fatal */ }
}
function effectiveMethod() {
  if (env && !env.printer) return 'saveas';
  return settings.method === 'saveas' ? 'saveas' : 'printer';
}

async function refreshEnv(force) {
  const hw = $('envHwp');
  const pr = $('envPrinter');
  hw.className = 'chip chip-wait'; hw.innerHTML = '<i></i>한글 확인 중';
  pr.className = 'chip chip-wait'; pr.innerHTML = '<i></i>Hancom PDF 프린터 확인 중';
  try { env = await bridge.envCheck(!!force); } catch (e) { env = { com: false, printer: false }; }
  if (env.com) {
    const prod = (env.product || 'HWP').replace(/^HWP/i, '한글').trim();
    hw.className = 'chip chip-ok';
    hw.innerHTML = `<i></i>${esc(prod)}${env.version ? ' · ' + esc(env.version) : ''}`;
    hw.title = env.exe || '';
  } else {
    hw.className = 'chip chip-bad';
    hw.innerHTML = '<i></i>한컴오피스 한글 없음';
    hw.title = 'HWPFrame.HwpObject 자동화 개체가 등록되어 있지 않음';
  }
  pr.className = env.printer ? 'chip chip-ok' : 'chip chip-bad';
  pr.innerHTML = env.printer ? '<i></i>Hancom PDF 프린터' : '<i></i>Hancom PDF 프린터 없음';
  pr.classList.toggle('hidden', curTarget() !== 'pdf');   // only PDF needs the printer
  const printerRadio = document.querySelector('input[name="method"][value="printer"]');
  printerRadio.disabled = !env.printer;
  $('printerMissing').classList.toggle('hidden', !!env.printer);
  if (!env.printer && settings.method === 'printer') {
    document.querySelector('input[name="method"][value="saveas"]').checked = true;
  } else {
    applySettings();
  }
  if (!env.com && !running) setStatus('한컴오피스 한글이 설치되어 있지 않아 변환할 수 없음');
  else if (!running && $('status').textContent.startsWith('한컴오피스 한글이')) setStatus('준비됨');
  refreshSummary();
}

// ---------------------------------------------------------------- run
function lockUi(on) {
  $('side').classList.toggle('locked', on);
  $('recursive').disabled = on;
  $('start').classList.toggle('hidden', on);
  $('stop').classList.toggle('hidden', !on);
  $('stop').disabled = false;
  $('stop').textContent = '중지';
}

async function start() {
  const todo = items.filter((i) => i.status === 'wait' || i.status === 'fail');
  if (!todo.length || running) return;
  if (settings.outMode === 'folder' && !settings.outDir) {
    setStatus('저장할 폴더부터 선택 필요');
    const p = await bridge.pickOutDir('');
    if (!p) return;
    await save({ outDir: p });
  }
  for (const it of todo) resetItem(it);
  running = true;
  stopping = false;
  batch = { total: todo.length, finished: 0, processed: 0, t0: Date.now(), current: '', label: TARGET[curTarget()].label };
  hideBanner();
  lockUi(true);
  rebuild();
  $('bar').classList.remove('done');
  updateProgress();
  const opts = {
    target: curTarget(), method: effectiveMethod(), outMode: settings.outMode, outDir: settings.outDir, keepTree: !!settings.keepTree,
    conflict: settings.conflict, openWhenDone: !!settings.openWhenDone, timeoutSec: Number(settings.timeoutSec) || 180,
    compress: settings.compress !== false, compressLevel: settings.compressLevel || 'recommended',
    print: settings.print || null,
  };
  const r = await bridge.start(todo.map((i) => ({ id: i.id, path: i.path, root: i.root })), opts);
  if (!r || !r.ok) {
    running = false;
    lockUi(false);
    rebuild();
    const why = { busy: '이미 변환 중임', nooutdir: '저장할 폴더를 선택해야 함', outdir: '저장 폴더를 만들 수 없음: ' + ((r && r.msg) || '') };
    setStatus(why[r && r.error] || '변환을 시작할 수 없음');
  }
}

function updateProgress() {
  if (!batch) return;
  const pct = batch.total ? Math.round((batch.finished / batch.total) * 100) : 0;
  $('bar').style.width = pct + '%';
  if (running) {
    const head = stopping ? '중지 중… 지금 파일까지 처리함'
      : `${batch.label}로 변환 중 (${Math.min(batch.finished + 1, batch.total)}/${batch.total})${batch.fallback ? ' · PDF로 저장하기 방식' : ''}`;
    setStatus(batch.current && !stopping ? `${head} · ${batch.current}` : head);
    if (batch.processed > 0 && batch.finished < batch.total) {
      const avg = (Date.now() - batch.t0) / batch.processed;
      const left = Math.max(0, avg * (batch.total - batch.finished));
      $('eta').textContent = `남은 시간 약 ${fmtSec(left).replace(/\.\d초/, '초')}`;
    } else {
      $('eta').textContent = '';
    }
  }
}

function byId(id) { return items.find((i) => i.id === id); }
function resetItem(it) {
  Object.assign(it, { status: 'wait', code: '', msg: '', dst: '', pages: null, bytes: null, ms: null, cstate: '', before: null, cmsg: '',
    target: '', skipWhy: '', pages2: null, same: null });
}
// the list shows results for the selected format: switching it puts the files finished for another format back to "대기"
function setTarget(t) {
  if (running || !TARGET[t]) return;
  let back = 0;
  for (const it of items) if (it.status !== 'wait' && it.status !== 'run' && it.target && it.target !== t) { resetItem(it); back++; }
  save({ target: t });
  rebuild();
  if (back) setStatus(`${back}개를 ${TARGET[t].label} 변환 대기로 되돌림`);
}

function onEvent(ev) {
  if (ev.type === 'log') return appendLog(ev.text, ev.level);
  const it = ev.id ? byId(ev.id) : null;
  switch (ev.type) {
    case 'batch-start':
      if (batch) batch.total = ev.total;
      break;
    case 'plan':
      if (!it) break;
      it.dst = ev.dst;
      it.target = ev.target || curTarget();
      if (ev.skip) { it.status = 'skip'; it.skipWhy = ev.skip; batch.finished++; updateRow(it); }
      break;
    case 'start':
      if (!it) break;
      it.status = 'run';
      batch.current = it.name;
      updateRow(it);
      scrollIntoViewIfNeeded(it.id);
      break;
    case 'done':
      if (!it) break;
      Object.assign(it, { status: 'done', pages: ev.pages, bytes: ev.bytes, ms: ev.ms, dst: ev.dst || it.dst, target: ev.target || it.target,
        pages2: ev.pages2 != null ? ev.pages2 : null, same: typeof ev.same === 'boolean' ? ev.same : null });
      batch.finished++; batch.processed++;
      updateRow(it);
      break;
    case 'fail':
      if (!it) break;
      Object.assign(it, { status: 'fail', code: ev.code || 'error', msg: ev.msg || '', ms: ev.ms });
      batch.finished++; batch.processed++;
      updateRow(it);
      appendLog(`실패: ${it.name} — ${ERR[it.code] || ERR.error}${ev.msg ? ' (' + ev.msg + ')' : ''}`, 'error');
      break;
    case 'compressing':
      if (!it) break;
      it.cstate = 'run';
      updateRow(it);
      break;
    case 'compressed':
      if (!it) break;
      if (ev.ok && ev.written) {
        Object.assign(it, { cstate: 'done', before: ev.before, bytes: ev.after, cmsg: '' });
      } else if (ev.ok) {
        Object.assign(it, { cstate: 'same', cmsg: ev.kept ? '압축하면 글자가 달라져 원본 유지' : '' });
      } else {
        Object.assign(it, { cstate: 'fail', cmsg: '압축 못 함: ' + (ev.msg || ev.error || '') });
      }
      updateRow(it);
      break;
    case 'method':
      // the Hancom PDF printer made no PDF and the user chose to go on with "PDF로 저장하기" (this run only)
      if (batch) batch.fallback = ev.method === 'saveas';
      break;
    case 'cancel':
      if (!it) break;
      it.status = 'wait';
      updateRow(it);
      break;
    case 'batch-end': {
      running = false;
      stopping = false;
      lockUi(false);
      rebuild();
      $('bar').style.width = batch && batch.total ? Math.round((batch.finished / batch.total) * 100) + '%' : '0%';
      if (!ev.stopped) $('bar').classList.add('done');
      $('eta').textContent = '';
      const firstDone = items.find((i) => i.status === 'done' && i.dst);
      lastOutDir = settings.outMode === 'folder' && settings.outDir ? settings.outDir : (firstDone ? dirName(firstDone.dst) : '');
      const text = `${ev.stopped ? '중지됨 · ' : ''}완료 ${ev.done}개`
        + (ev.failed ? ` · 실패 ${ev.failed}개` : '') + (ev.skipped ? ` · 건너뜀 ${ev.skipped}개` : '')
        + (ev.saved > 0 ? ` · 압축으로 ${fmtBytes(ev.saved)} 줄임` : '')
        + (ev.differ ? ` · 다시 열어 보니 원본과 다른 파일 ${ev.differ}개` : '') + ` · ${fmtSec(ev.ms || 0)}`;
      setStatus(text);
      showBanner(text, ev.done > 0 && !!lastOutDir);
      batch = null;
      break;
    }
    default:
      break;
  }
  if (running) updateProgress();
  refreshSummary();
}

function scrollIntoViewIfNeeded(id) {
  const tr = rowEls.get(id);
  const wrap = $('tableWrap');
  if (!tr) return;
  const top = tr.offsetTop;
  const head = 38;
  if (top < wrap.scrollTop + head || top + tr.offsetHeight > wrap.scrollTop + wrap.clientHeight) {
    wrap.scrollTop = Math.max(0, top - wrap.clientHeight / 2);
  }
}

// ---------------------------------------------------------------- banner, log
let bannerTimer = null;
function showBanner(text, canOpen) {
  $('bannerText').textContent = text;
  $('bannerOpen').classList.toggle('hidden', !canOpen);
  $('banner').classList.remove('hidden');
  clearTimeout(bannerTimer);
  bannerTimer = setTimeout(hideBanner, 20000);
}
function hideBanner() { $('banner').classList.add('hidden'); clearTimeout(bannerTimer); }

function appendLog(text, level) {
  const pre = $('log');
  const line = document.createElement('div');
  const t = new Date();
  const hh = String(t.getHours()).padStart(2, '0');
  const mm = String(t.getMinutes()).padStart(2, '0');
  const ss = String(t.getSeconds()).padStart(2, '0');
  line.textContent = `${hh}:${mm}:${ss}  ${text}`;
  if (level === 'warn' || level === 'error') line.className = 'l-' + level;
  pre.appendChild(line);
  while (pre.childNodes.length > 500) pre.removeChild(pre.firstChild);
  pre.scrollTop = pre.scrollHeight;
}

// ---------------------------------------------------------------- wiring
$('addFiles').addEventListener('click', async () => addResult(await bridge.pickFiles(), 'files'));
$('addFolder').addEventListener('click', async () => addResult(await bridge.pickFolders(!!settings.recursive), 'folder'));
$('recursive').addEventListener('change', (e) => save({ recursive: e.target.checked }));
$('clearDone').addEventListener('click', () => { items = items.filter((i) => i.status !== 'done' && i.status !== 'skip'); rebuild(); });
$('clearAll').addEventListener('click', () => { items = []; rebuild(); hideBanner(); setStatus('준비됨'); });
$('start').addEventListener('click', start);
$('stop').addEventListener('click', async () => {
  stopping = true;
  $('stop').disabled = true;
  $('stop').textContent = '중지 중…';
  updateProgress();
  await bridge.stop();
});
$('envRefresh').addEventListener('click', () => refreshEnv(true));
$('pickOut').addEventListener('click', async () => {
  const p = await bridge.pickOutDir(settings.outDir || '');
  if (p) save({ outDir: p, outMode: 'folder' });
});
for (const r of document.querySelectorAll('input[name="method"]')) r.addEventListener('change', (e) => save({ method: e.target.value }));
for (const r of document.querySelectorAll('input[name="target"]')) r.addEventListener('change', (e) => setTarget(e.target.value));
for (const r of document.querySelectorAll('input[name="outMode"]')) r.addEventListener('change', (e) => save({ outMode: e.target.value }));
$('keepTree').addEventListener('change', (e) => save({ keepTree: e.target.checked }));
$('conflict').addEventListener('change', (e) => save({ conflict: e.target.value }));
$('openWhenDone').addEventListener('change', (e) => save({ openWhenDone: e.target.checked }));
$('compress').addEventListener('change', (e) => save({ compress: e.target.checked }));
$('compressLevel').addEventListener('change', (e) => save({ compressLevel: e.target.value }));
$('timeoutSec').addEventListener('change', (e) => {
  const v = Math.min(3600, Math.max(20, Math.round(Number(e.target.value) || 180)));
  save({ timeoutSec: v });
});
// print options
$('prReset').addEventListener('click', () => savePrint(null));
$('prLayout').addEventListener('change', (e) => savePrint({ layout: e.target.value }));
$('prZoom').addEventListener('change', (e) => savePrint({ zoom: numVal(e.target, 100, 400, 200) }));
$('prOverlap').addEventListener('change', (e) => savePrint({ overlap: numVal(e.target, 0, 50, 0) }));
for (const r of document.querySelectorAll('input[name="prRange"]')) {
  r.addEventListener('change', (e) => {
    savePrint({ range: e.target.value });
    if (e.target.value === 'custom') $('prRangeText').focus();
  });
}
$('prRangeText').addEventListener('input', (e) => {
  // digits, "-", "," and spaces only (Hangul's own page range syntax)
  const v = e.target.value.replace(/[^0-9,\- ]/g, '');
  if (v !== e.target.value) e.target.value = v;
});
$('prRangeText').addEventListener('change', (e) => savePrint({ rangeText: e.target.value.trim(), range: 'custom' }));
$('prUsePageNum').addEventListener('change', (e) => savePrint({ usePageNum: e.target.checked }));
$('prEvenOdd').addEventListener('change', (e) => savePrint({ evenOdd: Number(e.target.value) }));
$('prReverse').addEventListener('change', (e) => savePrint({ reverse: e.target.checked }));
for (const c of document.querySelectorAll('input[data-pr]')) c.addEventListener('change', (e) => savePrint({ [e.target.dataset.pr]: e.target.checked }));
$('prColor').addEventListener('change', (e) => savePrint({ color: Number(e.target.value) }));
$('prCropMark').addEventListener('change', (e) => savePrint({ cropMark: Number(e.target.value) }));
$('prBinder').addEventListener('change', (e) => savePrint({ binder: Number(e.target.value) }));
$('prHead').addEventListener('change', (e) => savePrint({ head: e.target.checked }));
$('prFoot').addEventListener('change', (e) => savePrint({ foot: e.target.checked }));
for (const t of document.querySelectorAll('input[data-prt]')) t.addEventListener('change', (e) => savePrint({ [e.target.dataset.prt]: e.target.value }));
$('prWmType').addEventListener('change', async (e) => {
  await savePrint({}, { type: e.target.value });
  if (e.target.value === 'image' && !wmOf().image) $('prWmPick').click();
  if (e.target.value === 'text' && !wmOf().text) $('prWmString').focus();
});
$('prWmString').addEventListener('change', (e) => savePrint({}, { text: e.target.value }));
$('prWmFont').addEventListener('change', (e) => savePrint({}, { font: e.target.value.trim() }));
$('prWmSize').addEventListener('change', (e) => savePrint({}, { size: numVal(e.target, 25, 254, 60) }));
$('prWmColor').addEventListener('change', (e) => savePrint({}, { color: e.target.value }));
$('prWmAngle').addEventListener('change', (e) => savePrint({}, { angle: numVal(e.target, -360, 360, 45) }));
$('prWmPick').addEventListener('click', async () => {
  const p = await bridge.pickImage(wmOf().image || '');
  if (p) savePrint({}, { image: p, type: 'image' });
});
$('prWmEffect').addEventListener('change', (e) => savePrint({}, { effect: Number(e.target.value) }));
$('prWmFill').addEventListener('change', (e) => savePrint({}, { fill: Number(e.target.value) }));
$('prWmBright').addEventListener('change', (e) => savePrint({}, { brightness: numVal(e.target, -100, 100, 0) }));
$('prWmContrast').addEventListener('change', (e) => savePrint({}, { contrast: numVal(e.target, -100, 100, 0) }));
$('prWmAlpha').addEventListener('change', (e) => savePrint({}, { transparency: numVal(e.target, 0, 100, 0) }));
$('prWmWashout').addEventListener('change', (e) => savePrint({}, { washout: e.target.checked }));
$('prWmPos').addEventListener('change', (e) => savePrint({}, { posPage: Number(e.target.value) }));
$('prWmFront').addEventListener('change', (e) => savePrint({}, { front: e.target.checked }));

$('logToggle').addEventListener('click', () => $('logDrawer').classList.toggle('hidden'));
$('logClear').addEventListener('click', () => { $('log').textContent = ''; });
$('bannerClose').addEventListener('click', hideBanner);
$('bannerOpen').addEventListener('click', () => { if (lastOutDir) bridge.openPath(lastOutDir); });

$('rows').addEventListener('click', (e) => {
  const b = e.target.closest('button[data-act]');
  if (!b || b.disabled) return;
  const it = byId(b.dataset.id);
  if (!it) return;
  const act = b.dataset.act;
  if (act === 'open') bridge.openPath(it.dst);
  else if (act === 'show') bridge.showItem(it.dst);
  else if (act === 'retry') {
    resetItem(it);
    updateRow(it);
    refreshSummary();
  } else if (act === 'remove') {
    items = items.filter((i) => i.id !== it.id);
    rebuild();
  }
});
$('rows').addEventListener('dblclick', (e) => {
  const tr = e.target.closest('tr');
  const it = tr && byId(tr.dataset.id);
  if (it && it.status === 'done' && !e.target.closest('button')) bridge.openPath(it.dst);
});

// drag and drop of files and folders anywhere on the window
let dragDepth = 0;
const hasFiles = (e) => e.dataTransfer && Array.from(e.dataTransfer.types || []).includes('Files');
window.addEventListener('dragenter', (e) => {
  e.preventDefault();
  if (!hasFiles(e) || running) return;
  dragDepth++;
  $('dropveil').classList.remove('hidden');
});
window.addEventListener('dragleave', (e) => {
  e.preventDefault();
  dragDepth = Math.max(0, dragDepth - 1);
  if (!dragDepth) $('dropveil').classList.add('hidden');
});
window.addEventListener('dragover', (e) => {
  e.preventDefault();
  if (e.dataTransfer) e.dataTransfer.dropEffect = running ? 'none' : 'copy';
});
window.addEventListener('drop', async (e) => {
  e.preventDefault();
  dragDepth = 0;
  $('dropveil').classList.add('hidden');
  if (running || !e.dataTransfer) return;
  const paths = Array.from(e.dataTransfer.files || []).map((f) => bridge.pathForFile(f)).filter(Boolean);
  if (paths.length) addResult(await bridge.expandPaths(paths, !!settings.recursive), 'drop');
});

window.addEventListener('keydown', (e) => {
  if (e.ctrlKey && e.key.toLowerCase() === 'o' && !running) { e.preventDefault(); $('addFiles').click(); }
});

bridge.onEvent(onEvent);
setInterval(() => { if (running) updateProgress(); }, 1000);

(async () => {
  try { settings = await bridge.getSettings(); } catch (e) { settings = {}; }
  applySettings();
  try {
    const info = await bridge.appInfo();
    document.title = `HWP Universal Tool ${info.version}`;
  } catch (e) { /* title stays */ }
  rebuild();
  refreshEnv(false);
})();

// test hook (tools/ui-test.js drives the window over CDP)
window.__hwput = {
  add: async (paths, recursive) => addResult(await bridge.expandPaths(paths, !!recursive), 'drop'),
  items: () => items.map((i) => ({ name: i.name, status: i.status, dst: i.dst, pages: i.pages, code: i.code, msg: i.msg,
    bytes: i.bytes, before: i.before, cstate: i.cstate, target: i.target, skipWhy: i.skipWhy, pages2: i.pages2, same: i.same })),
  running: () => running,
  start,
  save,
  savePrint: (p, w) => savePrint(p || {}, w),
  resetPrint: () => savePrint(null),
  setTarget,
  settings: () => Object.assign({}, settings),
  env: () => env,
};
