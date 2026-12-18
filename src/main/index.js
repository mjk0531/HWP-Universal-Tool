'use strict';
// HWP Universal Tool - Electron main process: window, settings, file lists and the conversion runs.
// The conversion itself is src/worker/hwpconv.ps1 (Hancom Office Hangul over COM): hwp/hwpx to PDF through the
// "Hancom PDF" printer, and hwpx <-> hwp with Hangul's own "save as".
const { app, BrowserWindow, ipcMain, dialog, shell, Menu, session } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');
const { spawn, execFile } = require('child_process');
const { Worker } = require('worker_threads');

// The real %TEMP%, read before anything changes it: the hidden Hangul instance only works silently on files in
// there (see the worker), so conversions run in %TEMP%\hwput-<pid>-<time> and that folder is deleted afterwards.
const SYS_TEMP = process.env.TEMP || process.env.TMP || os.tmpdir();

// Everything else lives beside the app, never in %APPDATA% / %LOCALAPPDATA%:
//   packaged: <folder of the exe>\data      dev: <project>\data      (HWPUT_DATA overrides)
//   data\settings.json            settings
//   data\local\<COMPUTERNAME>\    Electron profile, caches, logs, temp of this PC
function resolveDataDir() {
  if (process.env.HWPUT_DATA) return process.env.HWPUT_DATA;
  if (process.env.PORTABLE_EXECUTABLE_DIR) return path.join(process.env.PORTABLE_EXECUTABLE_DIR, 'data');
  if (app.isPackaged) return path.join(path.dirname(process.execPath), 'data');
  return path.join(__dirname, '..', '..', 'data');
}
let DATA_DIR = resolveDataDir();
const PC = (process.env.COMPUTERNAME || os.hostname() || 'pc').replace(/[^\w.-]/g, '_');
try {
  const local = path.join(DATA_DIR, 'local', PC);
  fs.mkdirSync(path.join(local, 'tmp'), { recursive: true });
  app.setPath('userData', path.join(local, 'electron'));
  app.setPath('sessionData', path.join(local, 'electron'));
  app.setPath('crashDumps', path.join(local, 'crashes'));
  app.setPath('logs', path.join(local, 'logs'));
  app.setPath('temp', path.join(local, 'tmp'));
} catch (e) {
  // read-only app folder (e.g. under Program Files): keep the OS defaults
  DATA_DIR = null;
}

const ROOT = path.join(__dirname, '..', '..');
const WORKER = path.join(__dirname, '..', 'worker', 'hwpconv.ps1');
const POWERSHELL = path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
const SETTINGS = DATA_DIR ? path.join(DATA_DIR, 'settings.json') : null;
const EXTS = new Set(['.hwpx', '.hwp']);
const APP_NAME = 'HWP Universal Tool';
// what a run converts to; HWP/HWPX sources already in the target format are skipped
const TARGETS = { pdf: { ext: '.pdf', label: 'PDF' }, hwp: { ext: '.hwp', label: 'HWP' }, hwpx: { ext: '.hwpx', label: 'HWPX' } };

const DEFAULTS = {
  target: 'pdf',          // pdf | hwp | hwpx
  method: 'printer',      // PDF: printer = "Hancom PDF" printer, saveas = Hangul "PDF로 저장하기"
  outMode: 'same',        // same = beside the source, folder = outDir
  outDir: '',
  keepTree: true,         // outMode folder + files added from a folder: mirror its subfolders
  conflict: 'rename',     // rename | overwrite | skip
  recursive: true,        // folder scan includes subfolders
  openWhenDone: false,
  timeoutSec: 180,        // one file taking longer than this = Hangul is stuck: kill it, go on with the next
  compress: true,         // PDF: compress each PDF right after it is made (src/compress, the PDF_Tool algorithm)
  compressLevel: 'recommended',   // higher-quality | recommended | smaller-size
  print: null,            // PDF by the Hancom PDF printer: Hangul print options, see PRINT_DEFAULTS
};
const LEVEL_NAMES = { 'higher-quality': '고품질', recommended: '권장', 'smaller-size': '저용량' };

// Hangul's print options for the printer route (worker Set-PrintOptions). The document's own print settings (e.g. a
// document saved with "2쪽씩 모아 찍기") are not used unless layout is "doc": by default every page becomes one PDF page.
// Defaults = Hangul's own (GetDefault('Print'), 2026-12-18) except the layout.
const PRINT_DEFAULTS = {
  layout: 'single',       // single | doc | nup2 | nup3 | nup4 | nup6 | nup8 | nup9 | nup16 | auto | fit | tile | booklet
  zoom: 200, overlap: 0,  // tile only: zoom %, overlap in mm
  range: 'all', rangeText: '', usePageNum: false,   // custom: pages like "1-3, 5"; usePageNum = the document's page numbers
  evenOdd: 0, reverse: false,                       // 0 all, 1 odd, 2 even
  image: true, drawObj: true, formObj: true, clickHere: false, markPen: false, memo: false, memoContents: false,
  revision: true, barcode: true, pronounce: false, wallPaper: false, lastBlank: false, withoutBlank: false,
  cropMark: 0, binder: 0, color: 0,                 // color: 0 as is, 1 gray, 2 light gray
  head: false, headL: '^c', headC: '^n', headR: '^p',
  foot: false, footL: '^f', footC: '^t', footR: '^P쪽 중 ^p쪽',
  // lastBlank / withoutBlank: Hangul items that changed nothing in a test with a blank last page: not in the window,
  // always Hangul's default. wm.transparency: % (AlphaText 0 = opaque, 255 = invisible, measured). wm.washout: Hangul's
  // "워터마크 효과" (WaterMarkEff, on by default): the mark prints at about a quarter of its strength (measured 2026-12-18:
  // pure red at AlphaText 0 came out 248,192,192 with it, 248,0,0 without). Transparency 0 + washout = Hangul's defaults.
  wm: { type: 'keep', text: '', font: '', size: 60, color: '#808080', transparency: 0, washout: true, angle: 45, front: false, posPage: 0,
    image: '', effect: 0, brightness: 0, contrast: 0, fill: 6 },
};
const LAYOUT_NAMES = {
  single: '한 쪽씩', doc: '문서에 저장된 인쇄 방식', nup2: '2쪽씩 모아 찍기', nup3: '3쪽씩 모아 찍기', nup4: '4쪽씩 모아 찍기',
  nup6: '6쪽씩 모아 찍기', nup8: '8쪽씩 모아 찍기', nup9: '9쪽씩 모아 찍기', nup16: '16쪽씩 모아 찍기', auto: '자동으로 모아 찍기',
  fit: '공급 용지에 맞추어', tile: '나눠 찍기', booklet: '소책자 모양으로 찍기',
};
// Hangul's PrintMethod values -> names (worker done event: pm used, docPm saved in the document)
const PM_NAMES = ['자동 인쇄', '공급 용지에 맞추어', '나눠 찍기', '자동으로 모아 찍기', '2쪽씩 모아 찍기', '3쪽씩 모아 찍기',
  '4쪽씩 모아 찍기', '6쪽씩 모아 찍기', '8쪽씩 모아 찍기', '9쪽씩 모아 찍기', '16쪽씩 모아 찍기', '소책자 모양으로 찍기'];

function clampInt(v, lo, hi, d) {
  const n = Math.round(Number(v));
  return Number.isFinite(n) ? Math.min(hi, Math.max(lo, n)) : d;
}
function normPrint(p) {
  const src = p && typeof p === 'object' ? p : {};
  const o = Object.assign({}, PRINT_DEFAULTS, src);
  o.wm = Object.assign({}, PRINT_DEFAULTS.wm, src.wm && typeof src.wm === 'object' ? src.wm : {});
  if (!LAYOUT_NAMES[o.layout]) o.layout = 'single';
  o.zoom = clampInt(o.zoom, 100, 400, 200);
  o.overlap = clampInt(o.overlap, 0, 50, 0);
  o.range = o.range === 'custom' ? 'custom' : 'all';
  o.rangeText = String(o.rangeText || '').replace(/[^0-9,\- ]/g, '').slice(0, 200);
  o.evenOdd = clampInt(o.evenOdd, 0, 2, 0);
  o.cropMark = clampInt(o.cropMark, 0, 1, 0);
  o.binder = clampInt(o.binder, 0, 4, 0);
  o.color = clampInt(o.color, 0, 2, 0);
  for (const k of ['usePageNum', 'reverse', 'image', 'drawObj', 'formObj', 'clickHere', 'markPen', 'memo', 'memoContents',
    'revision', 'barcode', 'pronounce', 'wallPaper', 'lastBlank', 'withoutBlank', 'head', 'foot']) o[k] = !!o[k];
  for (const k of ['headL', 'headC', 'headR', 'footL', 'footC', 'footR']) o[k] = String(o[k] == null ? '' : o[k]).slice(0, 120);
  const w = o.wm;
  w.type = ['keep', 'text', 'image'].includes(w.type) ? w.type : 'keep';
  w.text = String(w.text || '').slice(0, 200);
  w.font = String(w.font || '').slice(0, 60);
  w.size = clampInt(w.size, 25, 254, 60);
  w.color = /^#[0-9a-f]{6}$/i.test(String(w.color)) ? String(w.color).toLowerCase() : '#808080';
  w.transparency = clampInt(w.transparency, 0, 100, 0);
  w.washout = w.washout !== false;
  w.angle = clampInt(w.angle, -360, 360, 45);
  w.front = !!w.front;
  w.posPage = clampInt(w.posPage, 0, 1, 0);
  w.image = String(w.image || '');
  w.effect = clampInt(w.effect, 0, 2, 0);
  w.brightness = clampInt(w.brightness, -100, 100, 0);
  w.contrast = clampInt(w.contrast, -100, 100, 0);
  w.fill = clampInt(w.fill, 0, 15, 6);
  return o;
}
// what the worker reads (hwpconv.ps1 Set-PrintOptions): colour as COLORREF, flags as numbers
function workerPrint(p) {
  const o = normPrint(p);
  const hex = o.wm.color.slice(1);
  const colorref = parseInt(hex.slice(0, 2), 16) | (parseInt(hex.slice(2, 4), 16) << 8) | (parseInt(hex.slice(4, 6), 16) << 16);
  return Object.assign({}, o, { wm: Object.assign({}, o.wm, { color: colorref, front: o.wm.front ? 1 : 0, washout: o.wm.washout ? 1 : 0 }) });
}
// one line for the log: what differs from the defaults
function printSummary(p) {
  const o = normPrint(p);
  const d = PRINT_DEFAULTS;
  const parts = [LAYOUT_NAMES[o.layout] + (o.layout === 'tile' ? ` ${o.zoom}%` : '')];
  if (o.range === 'custom' && o.rangeText.trim()) parts.push(`범위 ${o.rangeText.trim()}${o.usePageNum ? ' (문서 쪽 번호)' : ''}`);
  if (o.evenOdd) parts.push(o.evenOdd === 1 ? '홀수 쪽' : '짝수 쪽');
  if (o.reverse) parts.push('역순');
  if (o.color) parts.push(o.color === 1 ? '회색조' : '연한 회색');
  const objs = ['image', 'drawObj', 'formObj', 'clickHere', 'markPen', 'memo', 'memoContents', 'revision', 'barcode', 'pronounce', 'wallPaper', 'lastBlank', 'withoutBlank']
    .filter((k) => o[k] !== d[k]).length;
  if (objs) parts.push(`개체·쪽 선택 ${objs}개 변경`);
  if (o.cropMark) parts.push('편집 용지 표시');
  if (o.binder) parts.push('바인더 구멍');
  if (o.head) parts.push('머리말 자동');
  if (o.foot) parts.push('꼬리말 자동');
  if (o.wm.type !== 'keep') parts.push(o.wm.type === 'text' ? '글자 워터마크' : '그림 워터마크');
  return parts.join(', ');
}

function readSettings() {
  let s = {};
  if (SETTINGS) { try { s = JSON.parse(fs.readFileSync(SETTINGS, 'utf8')); } catch (e) { s = {}; } }
  const r = Object.assign({}, DEFAULTS, s);
  r.print = normPrint(r.print);
  return r;
}
function writeSettings(patch) {
  const s = Object.assign(readSettings(), patch || {});
  s.print = normPrint(s.print);
  if (!SETTINGS) return s;
  try {
    fs.mkdirSync(DATA_DIR, { recursive: true });
    const tmp = SETTINGS + '.tmp';
    fs.writeFileSync(tmp, JSON.stringify(s, null, 2), 'utf8');
    fs.renameSync(tmp, SETTINGS);
  } catch (e) { /* settings are a convenience */ }
  return s;
}

let win = null;
function send(ev) {
  if (win && !win.isDestroyed()) win.webContents.send('convert:event', ev);
}
function log(text, level) { send({ type: 'log', level: level || 'info', text }); }

// ---------------------------------------------------------------- environment check
function runPs(script, timeoutMs) {
  // ASCII/Unicode-safe one-shot PowerShell: -EncodedCommand carries the script as UTF-16LE
  return new Promise((resolve) => {
    const full = '[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)\n' + script;
    const enc = Buffer.from(full, 'utf16le').toString('base64');
    execFile(POWERSHELL, ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', enc],
      { windowsHide: true, timeout: timeoutMs || 20000, encoding: 'buffer', maxBuffer: 4 * 1024 * 1024 },
      (err, stdout) => resolve({ err, out: stdout ? stdout.toString('utf8') : '' }));
  });
}

let envCache = null;
async function checkEnv(force) {
  if (envCache && !force) return envCache;
  const script = `
$r = [ordered]@{ com = $false; exe = ''; version = ''; product = ''; printer = $false }
$clsid = (Get-ItemProperty 'Registry::HKEY_CLASSES_ROOT\\HWPFrame.HwpObject\\CLSID' -ErrorAction SilentlyContinue).'(default)'
if ($clsid) {
  $r.com = $true
  foreach ($k in @("Registry::HKEY_CLASSES_ROOT\\CLSID\\$clsid\\LocalServer32", "Registry::HKEY_CLASSES_ROOT\\WOW6432Node\\CLSID\\$clsid\\LocalServer32")) {
    $v = (Get-ItemProperty $k -ErrorAction SilentlyContinue).'(default)'
    if ($v) { $r.exe = ($v -replace '"', '' -replace '\\s+-\\w+.*$', '').Trim(); break }
  }
  if ($r.exe -and (Test-Path -LiteralPath $r.exe)) {
    $vi = (Get-Item -LiteralPath $r.exe).VersionInfo
    $r.version = [string]$vi.ProductVersion
    $r.product = [string]$vi.FileDescription
  }
}
try { $r.printer = [bool](Get-Printer -Name 'Hancom PDF' -ErrorAction Stop) } catch { $r.printer = $false }
$r | ConvertTo-Json -Compress`;
  const { out } = await runPs(script, 30000);
  let r = { com: false, printer: false, version: '', product: '', exe: '' };
  try { r = Object.assign(r, JSON.parse(out.trim().split(/\r?\n/).pop())); } catch (e) { /* keep defaults */ }
  envCache = r;
  return r;
}

// ---------------------------------------------------------------- file lists
async function scanDir(root, recursive, out, limit) {
  const stack = [root];
  while (stack.length && out.length < limit) {
    const dir = stack.pop();
    let ents;
    try { ents = await fs.promises.readdir(dir, { withFileTypes: true }); } catch (e) { continue; }
    ents.sort((a, b) => a.name.localeCompare(b.name, 'ko'));
    const subdirs = [];
    for (const e of ents) {
      if (e.name.startsWith('~$') || e.name.startsWith('.')) continue;
      const p = path.join(dir, e.name);
      if (e.isDirectory()) { if (recursive) subdirs.push(p); continue; }
      if (EXTS.has(path.extname(e.name).toLowerCase())) out.push({ path: p, root });
    }
    for (let i = subdirs.length - 1; i >= 0; i--) stack.push(subdirs[i]);
  }
}

async function expandPaths(paths, recursive) {
  const entries = [];
  let ignored = 0;
  const LIMIT = 20000;
  for (const p of paths || []) {
    let st;
    try { st = await fs.promises.stat(p); } catch (e) { ignored++; continue; }
    if (st.isDirectory()) await scanDir(p, recursive, entries, LIMIT);
    else if (EXTS.has(path.extname(p).toLowerCase())) entries.push({ path: p, root: null });
    else ignored++;
  }
  return { entries, ignored, truncated: entries.length >= LIMIT };
}

// ---------------------------------------------------------------- destination planning
function existsFile(p) { try { return fs.statSync(p).isFile(); } catch (e) { return false; } }

function planJobs(items, opts) {
  const T = TARGETS[opts.target] || TARGETS.pdf;
  // the sources of this run are never a destination: "a.hwpx" -> HWP must not replace a listed "a.hwp"
  const reserved = new Set(items.map((it) => it.path.toLowerCase()));
  const plan = [];
  for (const it of items) {
    const base = path.basename(it.path).replace(/\.(hwpx|hwp)$/i, '');
    if (opts.target !== 'pdf' && path.extname(it.path).toLowerCase() === T.ext) {
      plan.push({ id: it.id, src: it.path, dst: '', skip: 'same' });
      continue;
    }
    let dir = path.dirname(it.path);
    if (opts.outMode === 'folder' && opts.outDir) {
      dir = opts.outDir;
      if (opts.keepTree && it.root) {
        const rel = path.relative(it.root, path.dirname(it.path));
        if (rel && !rel.startsWith('..') && !path.isAbsolute(rel)) dir = path.join(opts.outDir, rel);
      }
    }
    let dst = path.join(dir, base + T.ext);
    const taken = (p) => reserved.has(p.toLowerCase());
    const uniq = () => {
      for (let n = 1; n < 10000; n++) {
        const c = path.join(dir, `${base} (${n})${T.ext}`);
        if (!taken(c) && !existsFile(c)) return c;
      }
      return path.join(dir, `${base} (${Date.now()})${T.ext}`);
    };
    let skip = false;
    if (taken(dst)) dst = uniq();                       // two sources of this run -> same name, or a listed source
    else if (existsFile(dst)) {
      if (opts.conflict === 'skip') skip = 'exists';
      else if (opts.conflict === 'rename') dst = uniq();
    }
    if (!skip) reserved.add(dst.toLowerCase());
    plan.push({ id: it.id, src: it.path, dst, skip });
  }
  return plan;
}

// ---------------------------------------------------------------- process helpers
function isAlive(pid) {
  try { process.kill(pid, 0); return true; } catch (e) { return e.code === 'EPERM'; }
}
function killHwp(pid) {
  // only a process that is still Hwp.exe (a pid can be reused after Hangul quit)
  return new Promise((resolve) => {
    if (!pid || !isAlive(pid)) return resolve(false);
    execFile('tasklist', ['/FI', `PID eq ${pid}`, '/FO', 'CSV', '/NH'], { windowsHide: true }, (err, out) => {
      if (err || !/"hwp\.exe"/i.test(String(out))) return resolve(false);
      execFile('taskkill', ['/PID', String(pid), '/F'], { windowsHide: true }, () => resolve(true));
    });
  });
}
const delay = (ms) => new Promise((r) => setTimeout(r, ms));

function cleanStaleWorkDirs() {
  try {
    for (const n of fs.readdirSync(SYS_TEMP)) {
      const m = /^(?:hwput|hwpx2pdf)-(\d+)-\d+$/.exec(n);   // hwpx2pdf-: before 2.0.0
      if (!m) continue;
      const pid = Number(m[1]);
      if (pid === process.pid || isAlive(pid)) continue;
      try { fs.rmSync(path.join(SYS_TEMP, n), { recursive: true, force: true }); } catch (e) { /* in use */ }
    }
  } catch (e) { /* no temp listing */ }
}

// ---------------------------------------------------------------- compression (worker thread)
// One worker thread compresses finished PDFs one after another while Hangul goes on with the next file.
let cWorker = null;
const cPending = new Map();
let cSeq = 0;
function compressWorker() {
  if (cWorker) return cWorker;
  const w = new Worker(path.join(__dirname, '..', 'compress', 'worker.js'));
  const failAll = (msg) => {
    for (const [key, done] of cPending) done({ key, ok: false, error: 'worker', msg });
    cPending.clear();
    if (cWorker === w) cWorker = null;
  };
  w.on('message', (m) => { const done = cPending.get(m.key); if (done) { cPending.delete(m.key); done(m); } });
  w.on('error', (e) => failAll(String((e && e.message) || e)));
  w.on('exit', (code) => failAll(`worker exited (${code})`));
  w.unref();
  cWorker = w;
  return w;
}
function compressFile(file, level) {
  return new Promise((resolve) => {
    const key = ++cSeq;
    cPending.set(key, resolve);
    try {
      compressWorker().postMessage({ key, path: file, level });
    } catch (e) {
      cPending.delete(key);
      resolve({ key, ok: false, error: 'worker', msg: e.message });
    }
  });
}

async function compressOne(r, id, dst) {
  send({ type: 'compressing', id });
  const m = await compressFile(dst, r.opts.compressLevel);
  send({ type: 'compressed', id, ok: m.ok, written: !!m.written, kept: !!m.kept, before: m.before, after: m.after, error: m.error, msg: m.msg, ms: m.ms });
  if (m.ok && m.written) { r.compressed++; r.saved += m.before - m.after; }
  else if (!m.ok) log(`압축 못 함 (변환한 PDF는 그대로 둠): ${path.basename(dst)}${m.msg ? ' · ' + m.msg : ''}`, 'warn');
  else if (m.kept) log(`압축하면 글자가 달라져 원본 PDF 유지: ${path.basename(dst)}`, 'warn');
}

// ---------------------------------------------------------------- conversion run
let run = null;   // { queue, stopped, worker, hwpPids, current, workDir, opts }

function runWorker(r) {
  return new Promise((resolve) => {
    const jobFile = path.join(r.workDir, 'jobs.json');
    fs.writeFileSync(jobFile, JSON.stringify(r.queue.map((j) => ({ id: j.id, src: j.src, dst: j.dst }))), 'utf8');
    const res = { fatal: null, inFlight: null, timedOut: false, progressed: 0, ended: false, stuck: null };
    try { fs.rmSync(path.join(r.workDir, 'stop'), { force: true }); } catch (e) { /* none */ }
    const args = ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', WORKER,
      '-JobFile', jobFile, '-WorkDir', r.workDir, '-Target', r.opts.target, '-Method', r.opts.method === 'saveas' ? 'saveas' : 'printer'];
    if (r.opts.target === 'pdf') {
      // printer: all of it; "PDF로 저장하기": the page layout only (the worker writes it into the document's print info)
      const printFile = path.join(r.workDir, 'print.json');
      fs.writeFileSync(printFile, JSON.stringify(workerPrint(r.opts.print)), 'utf8');
      args.push('-PrintFile', printFile);
    }
    let proc;
    try {
      proc = spawn(POWERSHELL, args, { windowsHide: true, cwd: r.workDir });
    } catch (e) {
      res.fatal = { code: 'spawn', msg: e.message };
      return resolve(res);
    }
    r.worker = proc;
    let timer = null;
    // Killing Hangul is the last resort (a real hang, or closing the window): a killed Hangul leaves its print job in
    // the Hancom PDF queue and its ~DF*.TMP files in %TEMP%, and has crashed on the way out. Stop = "stop" file.
    const killAll = () => {
      r.hadKill = true;
      try { proc.kill(); } catch (e) { /* gone */ }
      for (const pid of r.hwpPids) killHwp(pid);
    };
    r.killNow = killAll;
    const arm = () => {
      clearTimeout(timer);
      timer = setTimeout(() => {
        res.timedOut = true;
        log(`제한 시간(${r.opts.timeoutSec}초) 초과: 한글을 종료하고 다음 파일로 넘어감`, 'warn');
        killAll();
      }, Math.max(20, Number(r.opts.timeoutSec) || 180) * 1000);
    };
    const finishOne = (id) => {
      clearTimeout(timer);
      r.current = null;
      r.queue = r.queue.filter((j) => j.id !== id);
      res.progressed++;
    };
    let buf = '';
    let errText = '';
    proc.stdout.on('data', (d) => {
      buf += d.toString('utf8');
      let i;
      while ((i = buf.indexOf('\n')) >= 0) {
        const line = buf.slice(0, i).trim();
        buf = buf.slice(i + 1);
        if (!line) continue;
        let ev;
        try { ev = JSON.parse(line); } catch (e) { log(line, 'debug'); continue; }
        if (ev.ev === 'hwp') {
          r.hwpPids = String(ev.pid || '').split(/[,\s]+/).map(Number).filter(Boolean);
        } else if (ev.ev === 'start') {
          r.current = ev.id;
          arm();
          send({ type: 'start', id: ev.id });
        } else if (ev.ev === 'done') {
          const job = r.queue.find((j) => j.id === ev.id);
          send({ type: 'done', id: ev.id, pages: ev.pages, bytes: ev.bytes, ms: ev.ms, dst: job ? job.dst : '', target: r.opts.target,
            pages2: ev.pages2, same: ev.same });
          r.done.push(job ? job.dst : '');
          // printer route: the document's own print method, when it is not the plain one (e.g. saved with 모아 찍기)
          if (ev.docPm > 0 && job) {
            const docName = PM_NAMES[ev.docPm] || `인쇄 방식 ${ev.docPm}`;
            log(ev.pm === ev.docPm
              ? `문서에 저장된 인쇄 방식 「${docName}」 그대로 인쇄함: ${path.basename(job.src)}`
              : `문서에 저장된 인쇄 방식 「${docName}」 대신 「${PM_NAMES[ev.pm] || ev.pm}」로 인쇄함: ${path.basename(job.src)}`);
          }
          if (ev.same === false || (ev.pages2 != null && ev.pages2 !== ev.pages)) {
            r.differ++;
            log(`저장한 파일을 다시 열어 보니 원본과 다름 (쪽 ${ev.pages} → ${ev.pages2}${ev.same === false ? ', 글자 다름' : ''}): ${job ? path.basename(job.dst) : ev.id}`, 'warn');
          }
          if (r.opts.target === 'pdf' && r.opts.compress && job) r.compressChain = r.compressChain.then(() => compressOne(r, ev.id, job.dst)).catch(() => {});
          finishOne(ev.id);
        } else if (ev.ev === 'fail') {
          send({ type: 'fail', id: ev.id, code: ev.code, msg: ev.msg, ms: ev.ms });
          r.failed++;
          finishOne(ev.id);
        } else if (ev.ev === 'stuck') {
          // the file is not finished: it stays in the queue, runBatch decides how to go on
          clearTimeout(timer);
          r.current = null;
          res.stuck = { id: ev.id, msg: ev.msg, fg: ev.fg || null, seen: Array.isArray(ev.seen) ? ev.seen : [], now: ev.now || null,
            own: r.hwpPids.slice() };
        } else if (ev.ev === 'warn') {
          log(`인쇄 설정 일부를 적용하지 못함: ${ev.msg || ''}`, 'warn');
        } else if (ev.ev === 'fatal') {
          res.fatal = { code: ev.code, msg: ev.msg };
        } else if (ev.ev === 'end') {
          res.ended = true;
        }
      }
    });
    proc.stderr.on('data', (d) => { errText += d.toString('utf8'); });
    proc.on('exit', async () => {
      clearTimeout(timer);
      r.worker = null;
      if (errText.trim()) log(errText.trim().split(/\r?\n/).slice(0, 6).join(' / '), 'debug');
      if (r.current) { res.inFlight = r.current; r.current = null; }
      // Hangul quits on its own before "end" (the worker waits for it); a killed run can leave it behind
      await delay(res.ended ? 500 : 300);
      for (const pid of r.hwpPids) await killHwp(pid);
      r.hwpPids = [];
      resolve(res);
    });
  });
}

// The Hancom PDF converter quits without writing while the foreground window belongs to an elevated or protected
// program (2026-12-15: an AhnLab Safe Transaction prompt). Once a normal window is in front it works again, so
// "다시 시도" after the user has dealt with that window is the usual way out.
function fgLabel(fg) {
  if (!fg || !fg.pid) return '';
  if (fg.pid === process.pid) return APP_NAME;
  return fg.title ? `${fg.title} (${fg.name || 'pid ' + fg.pid})` : (fg.name || `pid ${fg.pid}`);
}

// Windows of other programs that were in front while the file was printing (our own window and the Hangul doing the
// conversion left out): atQuit = the one in front when the converter was found gone, during = the others, in the
// order they came up. The window in front when "stuck" is reported can be an innocent one.
function stuckWindows(stuck) {
  const own = (stuck && stuck.own) || [];
  const foreign = (w) => w && w.pid && w.pid !== process.pid && !own.includes(w.pid);
  const atQuit = stuck && foreign(stuck.fg) ? stuck.fg : null;
  const during = [];
  for (const w of (stuck && stuck.seen) || []) {
    if (!foreign(w) || (atQuit && w.pid === atQuit.pid) || during.some((x) => x.pid === w.pid)) continue;
    during.push(w);
  }
  return { atQuit, during };
}

async function askPrinterStuck(left, stuck) {
  // HWPUT_STUCK_CHOICE=saveas|stop answers without a dialog (tools/ui-test.js)
  if (/^(saveas|stop)$/.test(process.env.HWPUT_STUCK_CHOICE || '')) return process.env.HWPUT_STUCK_CHOICE;
  const { atQuit, during } = stuckWindows(stuck);
  const any = !!(atQuit || during.length);
  try { if (win.isMinimized()) win.restore(); win.show(); win.focus(); } catch (e) { /* closing */ }
  const lines = [];
  if (atQuit) lines.push(`변환기가 멈춘 순간 맨 앞에 있던 창: ${fgLabel(atQuit)}`);
  if (during.length) {
    lines.push(atQuit ? '인쇄하는 동안 맨 앞에 왔던 다른 창:' : '인쇄하는 동안 맨 앞에 왔던 다른 프로그램 창:');
    for (const w of during) lines.push(`  · ${fgLabel(w)}`);
  }
  if (any) lines.push('');
  lines.push('관리자 권한으로 실행된 프로그램이나 보안 프로그램(예: AhnLab Safe Transaction)의 알림 창이 맨 앞에 있으면 ' +
    'Hancom PDF 변환기가 PDF를 쓰지 않고 바로 끝남. 그런 창을 처리하거나 닫은 뒤 「다시 시도」를 누르면 이어서 변환함. ' +
    '잠깐 나타났다 사라진 알림 창 때문일 수도 있으므로, 그런 창이 보이지 않으면 먼저 「다시 시도」.');
  if (!any) lines.push('그런 창이 없는데도 계속되면 PC를 다시 시작한 뒤 변환.');
  lines.push('', `「PDF로 저장하기」로 계속하면 남은 ${left}개를 변환하지만, 가로 쪽의 오른쪽 칸·그림(직인 등)이 빠질 수 있고 메모가 함께 찍힘.`);
  const r = await dialog.showMessageBox(win, {
    type: 'warning',
    title: APP_NAME,
    buttons: ['다시 시도', '「PDF로 저장하기」로 계속', '중지'],
    defaultId: 0,
    cancelId: 2,
    noLink: true,
    message: 'Hancom PDF 변환기가 PDF를 만들지 않음',
    detail: lines.join('\n'),
  });
  return ['retry', 'saveas', 'stop'][r.response] || 'stop';
}

function requestStop(r) {
  // graceful: the worker finishes the file in progress, quits Hangul and ends
  r.stopped = true;
  try { fs.writeFileSync(path.join(r.workDir, 'stop'), 'stop'); } catch (e) { /* worker gone */ }
}

async function runBatch(items, opts) {
  const plan = planJobs(items, opts);
  if (!TARGETS[opts.target]) opts = Object.assign({}, opts, { target: 'pdf' });
  const workDir = path.join(SYS_TEMP, `hwput-${process.pid}-${Date.now()}`);
  fs.mkdirSync(workDir, { recursive: true });
  const solidBefore = fs.existsSync(path.join(SYS_TEMP, 'SolidDocuments'));
  const r = { queue: [], stopped: false, worker: null, hwpPids: [], current: null, workDir, opts, done: [], failed: 0, skipped: 0, hadKill: false,
    compressChain: Promise.resolve(), compressed: 0, saved: 0, differ: 0 };
  run = r;
  const t0 = Date.now();
  for (const p of plan) {
    send({ type: 'plan', id: p.id, dst: p.dst, skip: p.skip, target: opts.target });
    if (p.skip) r.skipped++;
    else r.queue.push(p);
  }
  log(`변환 시작: ${TARGETS[opts.target].label}로 ${r.queue.length}개 (건너뜀 ${r.skipped}개)`
    + (opts.target === 'pdf'
      ? `, 방식 ${opts.method === 'saveas' ? `한글 PDF로 저장 (쪽 배치: ${LAYOUT_NAMES[normPrint(opts.print).layout]})` : `Hancom PDF 프린터 (인쇄: ${printSummary(opts.print)})`}, 압축 ${opts.compress ? LEVEL_NAMES[opts.compressLevel] || '권장' : '안 함'}`
      : ', 한글 「다른 이름으로 저장하기」 후 다시 열어 확인'));
  send({ type: 'batch-start', total: plan.length, queued: r.queue.length });

  while (r.queue.length && !r.stopped) {
    const res = await runWorker(r);
    if (res.stuck) {
      const job = r.queue.find((j) => j.id === res.stuck.id);
      const sw = stuckWindows(res.stuck);
      log(`Hancom PDF 변환기가 PDF를 만들지 않음: ${job ? path.basename(job.src) : ''}`
        + (sw.atQuit ? ` · 멈춘 순간 맨 앞 창: ${fgLabel(sw.atQuit)}` : '')
        + (sw.during.length ? ` · 인쇄 중 맨 앞에 왔던 창: ${sw.during.map(fgLabel).join(', ')}` : '')
        + (!sw.atQuit && !sw.during.length ? ' · 인쇄 중 맨 앞에 다른 프로그램 창 없음' : ''), 'error');
      const choice = r.stopped ? 'stop' : await askPrinterStuck(r.queue.length, res.stuck);
      if (choice === 'retry' && !r.stopped) {
        log('다시 시도함');
        continue;                          // the stuck file is still first in the queue
      }
      if (choice === 'saveas' && !r.stopped) {
        r.opts = Object.assign({}, r.opts, { method: 'saveas' });
        send({ type: 'method', method: 'saveas' });
        log('남은 파일은 「PDF로 저장하기」 방식으로 변환함 (인쇄 설정은 쪽 배치만 적용됨)', 'warn');
        continue;                          // the stuck file is still first in the queue
      }
      if (job) { send({ type: 'fail', id: job.id, code: 'printer', msg: res.stuck.msg }); r.failed++; }
      r.queue = r.queue.filter((j) => j.id !== res.stuck.id);
      r.stopped = true;
      break;
    }
    if (res.fatal) {
      const msg = res.fatal.code === 'nocom' ? '한글(HWP) 자동화 개체를 만들 수 없음' : res.fatal.msg;
      log(`변환 불가: ${msg}`, 'error');
      for (const j of r.queue) { send({ type: 'fail', id: j.id, code: res.fatal.code, msg: res.fatal.msg }); r.failed++; }
      r.queue = [];
      break;
    }
    if (res.inFlight) {
      if (r.stopped && !res.timedOut) {
        send({ type: 'cancel', id: res.inFlight });
      } else {
        send({ type: 'fail', id: res.inFlight, code: res.timedOut ? 'timeout' : 'crash', msg: '' });
        r.failed++;
      }
      r.queue = r.queue.filter((j) => j.id !== res.inFlight);
    } else if (!res.progressed && !r.stopped) {
      log('변환 프로그램이 아무 파일도 처리하지 못하고 끝남', 'error');
      for (const j of r.queue) { send({ type: 'fail', id: j.id, code: 'worker', msg: '' }); r.failed++; }
      r.queue = [];
    }
  }
  for (const j of r.queue) send({ type: 'cancel', id: j.id });

  // a killed worker cannot remove its print job from the Hancom PDF queue (the printer keeps printed jobs)
  if (r.hadKill) {
    await runPs("try { Get-PrintJob -PrinterName 'Hancom PDF' -ErrorAction Stop | Where-Object { $_.DocumentName -match '^(hwput|hwpx2pdf)_\\d+\\.hwpx?$' } | " +
      'ForEach-Object { Remove-PrintJob -PrinterName \'Hancom PDF\' -ID $_.Id -Confirm:$false -ErrorAction SilentlyContinue } } catch {}', 30000);
  }
  try { fs.rmSync(workDir, { recursive: true, force: true, maxRetries: 5, retryDelay: 300 }); } catch (e) { /* in use */ }
  // "PDF로 저장하기" leaves an empty %TEMP%\SolidDocuments behind
  const solid = path.join(SYS_TEMP, 'SolidDocuments');
  if (!solidBefore) { try { if (!fs.readdirSync(solid).length) fs.rmdirSync(solid); } catch (e) { /* not there */ } }

  await r.compressChain;   // PDFs still being compressed belong to this run
  const summary = { type: 'batch-end', done: r.done.length, failed: r.failed, skipped: r.skipped, stopped: r.stopped, ms: Date.now() - t0,
    compressed: r.compressed, saved: r.saved, differ: r.differ, target: opts.target };
  run = null;
  send(summary);
  log(`끝: 완료 ${summary.done}, 실패 ${summary.failed}, 건너뜀 ${summary.skipped}${r.stopped ? ' (중지됨)' : ''}, ${(summary.ms / 1000).toFixed(1)}초`
    + (r.compressed ? `, 압축 ${r.compressed}개로 ${(r.saved / 1024).toFixed(0)} KB 줄임` : '')
    + (r.differ ? `, 다시 열어 보니 원본과 다른 파일 ${r.differ}개` : ''));

  if (opts.openWhenDone && r.done.length) {
    const target = opts.outMode === 'folder' && opts.outDir ? opts.outDir : path.dirname(r.done[0]);
    shell.openPath(target);
  }
}

// ---------------------------------------------------------------- IPC
ipcMain.handle('app:info', () => ({ version: app.getVersion(), dataDir: DATA_DIR, packaged: app.isPackaged }));
ipcMain.handle('env:check', (_e, force) => checkEnv(!!force));
ipcMain.handle('settings:get', () => readSettings());
ipcMain.handle('settings:set', (_e, patch) => writeSettings(patch));

ipcMain.handle('files:pick', async () => {
  const r = await dialog.showOpenDialog(win, {
    title: '변환할 한글 문서 선택',
    properties: ['openFile', 'multiSelections'],
    filters: [{ name: '한글 문서 (*.hwpx, *.hwp)', extensions: ['hwpx', 'hwp'] }, { name: '모든 파일', extensions: ['*'] }],
  });
  if (r.canceled) return { entries: [], ignored: 0 };
  return expandPaths(r.filePaths, false);
});
ipcMain.handle('folders:pick', async (_e, recursive) => {
  const r = await dialog.showOpenDialog(win, { title: '한글 문서가 든 폴더 선택', properties: ['openDirectory', 'multiSelections'] });
  if (r.canceled) return { entries: [], ignored: 0 };
  return expandPaths(r.filePaths, !!recursive);
});
ipcMain.handle('paths:expand', (_e, paths, recursive) => expandPaths(paths, !!recursive));
ipcMain.handle('outdir:pick', async (_e, current) => {
  const r = await dialog.showOpenDialog(win, {
    title: '변환한 파일을 저장할 폴더 선택', defaultPath: current || undefined, properties: ['openDirectory', 'createDirectory'],
  });
  return r.canceled ? null : r.filePaths[0];
});
ipcMain.handle('image:pick', async (_e, current) => {
  const r = await dialog.showOpenDialog(win, {
    title: '워터마크로 넣을 그림 선택', defaultPath: current || undefined, properties: ['openFile'],
    filters: [{ name: '그림 (*.png, *.jpg, *.bmp, *.gif)', extensions: ['png', 'jpg', 'jpeg', 'bmp', 'gif'] }],
  });
  return r.canceled ? null : r.filePaths[0];
});

ipcMain.handle('convert:start', async (_e, items, opts) => {
  if (run) return { ok: false, error: 'busy' };
  const o = Object.assign(readSettings(), opts || {});
  o.print = normPrint(o.print);
  if (o.outMode === 'folder') {
    if (!o.outDir) return { ok: false, error: 'nooutdir' };
    try { fs.mkdirSync(o.outDir, { recursive: true }); } catch (e) { return { ok: false, error: 'outdir', msg: e.message }; }
  }
  runBatch(items || [], o).catch((e) => {
    log('변환 중 오류: ' + (e && e.stack || e), 'error');
    run = null;
    send({ type: 'batch-end', done: 0, failed: 0, skipped: 0, stopped: true, ms: 0, error: String(e && e.message || e) });
  });
  return { ok: true };
});
ipcMain.handle('convert:stop', () => {
  if (!run) return false;
  log('중지 요청: 지금 변환 중인 파일까지만 처리함', 'warn');
  requestStop(run);
  return true;
});

ipcMain.handle('shell:open', (_e, p) => shell.openPath(p));
ipcMain.handle('shell:show', (_e, p) => { shell.showItemInFolder(p); return true; });

// ---------------------------------------------------------------- window
function createWindow() {
  const s = readSettings();
  const b = s.bounds || {};
  win = new BrowserWindow({
    width: b.width || 1180,
    height: b.height || 760,
    x: b.x, y: b.y,
    minWidth: 900,
    minHeight: 600,
    title: APP_NAME,
    backgroundColor: '#f4f6f9',
    show: false,
    autoHideMenuBar: true,
    // packaged: the window takes the exe icon (an icon file read from the app folder would be copied to %TEMP%)
    icon: app.isPackaged ? undefined : path.join(ROOT, 'build', 'icon.png'),
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, nodeIntegration: false, sandbox: true, spellcheck: false },
  });
  if (s.maximized) win.maximize();
  win.loadFile(path.join(__dirname, '..', 'renderer', 'index.html'));
  win.once('ready-to-show', () => win.show());
  win.webContents.on('will-navigate', (e) => e.preventDefault());   // a dropped file must not replace the page
  win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));

  let quitting = false;
  win.on('close', async (e) => {
    if (!quitting && run) {
      e.preventDefault();
      const r = await dialog.showMessageBox(win, {
        type: 'warning', buttons: ['중지하고 종료', '계속 변환'], defaultId: 1, cancelId: 1,
        title: APP_NAME, message: '변환이 진행 중임', detail: '지금 종료하면 남은 파일은 변환되지 않음.',
      });
      if (r.response !== 0) return;
      quitting = true;
      if (run) {
        // let Hangul finish the file in progress and quit by itself; kill only if that takes too long
        const rr = run;
        requestStop(rr);
        win.setTitle(`${APP_NAME} - 중지 중…`);
        for (let i = 0; i < 120 && run === rr; i++) await delay(250);
        if (run === rr && rr.killNow) {
          rr.killNow();
          for (let i = 0; i < 60 && run === rr; i++) await delay(250);   // print-queue cleanup after a kill
        }
      }
      win.close();
      return;
    }
    try {
      const max = win.isMaximized();
      writeSettings({ maximized: max, bounds: max ? (readSettings().bounds || {}) : win.getBounds() });
    } catch (err) { /* ignore */ }
  });
}

const single = app.requestSingleInstanceLock();
if (!single) {
  app.quit();
} else {
  app.on('second-instance', () => { if (win) { if (win.isMinimized()) win.restore(); win.focus(); } });
  app.whenReady().then(() => {
    // No network at all: Electron's session spellchecker otherwise downloads Hunspell dictionaries from Google at
    // start, and a security program (AhnLab Safe Transaction) then pops "인터넷 연결 탐지" in front, which also makes
    // the Hancom PDF converter fail while it is the foreground window.
    const ses = session.defaultSession;
    ses.setSpellCheckerEnabled(false);
    try { ses.setSpellCheckerLanguages([]); } catch (e) { /* not on this platform */ }
    Menu.setApplicationMenu(null);
    cleanStaleWorkDirs();
    createWindow();
    checkEnv(false).catch(() => {});
  });
  app.on('window-all-closed', () => app.quit());
}
