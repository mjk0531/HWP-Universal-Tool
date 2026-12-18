// End-to-end test: launches the app (dev Electron or a packaged exe) with a debugging port and a throwaway data
// folder, drops a folder of sample hwpx files on the window, converts them for real through Hangul and checks the
// PDFs, the print options (a sample saved with "2쪽씩 모아 찍기": one page per page by default, layouts, range,
// footer, watermark, nothing to print, SaveAs), then the "same name" policies, stop, the SaveAs method and a broken file, then hwpx -> hwp -> hwpx with
// Hangul's "save as" (results opened again, sources never overwritten). Saves screenshots.
//   node tools/ui-test.js --src <folder with 4+ .hwpx samples> [--exe "dist/.../HWPUniversalTool.exe"] [--out C:/Temp/hwput_ui]
//     [--print-src <a .hwpx with 4+ pages for the print options; default: the longest sample>]
// Samples are not in the repo (real documents); files named like 근태기록부/인건비 are used as the landscape cases.
// Everything it writes goes under --out (outside %TEMP%, like a user's own folders).
// With the Hancom PDF printer broken (see README), set HWPUT_STUCK_CHOICE=saveas to answer the app's question.
'use strict';
const { spawn } = require('child_process');
const fs = require('fs');
const path = require('path');

const ROOT = path.join(__dirname, '..');
const args = process.argv.slice(2);
const opt = (k, d) => { const i = args.indexOf(k); return i >= 0 ? args[i + 1] : d; };
const OUT = path.resolve(opt('--out', fs.existsSync('D:\\Temp') ? 'D:/Temp/hwput_ui' : 'C:/Temp/hwput_ui'));
const EXE = opt('--exe', null);
const SRC = opt('--src', process.env.HWPUT_SAMPLES || '');
const PRINT_SRC = opt('--print-src', process.env.HWPUT_PRINT_SAMPLE || '');
const PORT = 9353;
const SHOTS = path.join(OUT, 'shots' + (EXE ? '-exe' : ''));
const DATA = path.join(OUT, 'data' + (EXE ? '-exe' : ''));
const IN = path.join(OUT, '입력 문서');
const PDFOUT = path.join(OUT, 'PDF 출력');
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const log = (...a) => console.log(`[${new Date().toLocaleTimeString()}]`, ...a);

let ws; let id = 0;
const pending = new Map();
const consoleErrors = [];
const send = (method, params) => new Promise((r, j) => {
  const k = ++id;
  const timer = setTimeout(() => { pending.delete(k); j(new Error(`CDP ${method} timed out`)); }, 120000);
  pending.set(k, (d) => { clearTimeout(timer); r(d); });
  ws.send(JSON.stringify({ id: k, method, params }));
});
async function ev(expr) {
  const r = await send('Runtime.evaluate', { expression: expr, awaitPromise: true, returnByValue: true });
  if (r.result.exceptionDetails) throw new Error('eval: ' + JSON.stringify(r.result.exceptionDetails).slice(0, 600));
  return r.result.result.value;
}
async function waitFor(expr, sec, what) {
  for (let i = 0; i < sec * 4; i++) {
    try { if (await ev(expr)) return true; } catch (e) { /* busy */ }
    await sleep(250);
  }
  throw new Error('timeout: ' + (what || expr));
}
async function shot(name) {
  await sleep(400);
  const r = await send('Page.captureScreenshot', { format: 'png' });
  fs.writeFileSync(path.join(SHOTS, name + '.png'), Buffer.from(r.result.data, 'base64'));
  log('shot', name);
}
const click = (sel) => ev(`(() => { const e = document.querySelector(${JSON.stringify(sel)}); if (!e) throw new Error('no ' + ${JSON.stringify(sel)}); e.click(); return true; })()`);
const H = 'window.__hwput';
const items = () => ev(`${H}.items()`);
const results = {};
const check = (name, ok, detail) => {
  results[name] = { ok: !!ok, detail };
  log(ok ? 'PASS' : 'FAIL', name, detail !== undefined ? JSON.stringify(detail).slice(0, 400) : '');
};
const headOf = (p, n) => { try { const fd = fs.openSync(p, 'r'); const b = Buffer.alloc(n); fs.readSync(fd, b, 0, n, 0); fs.closeSync(fd); return b; } catch (e) { return Buffer.alloc(0); } };
const isHwp = (p) => headOf(p, 8).toString('hex') === 'd0cf11e0a1b11ae1';                       // OLE compound file
const isHwpx = (p) => { const h = headOf(p, 128).toString('latin1'); return h.startsWith('PK') && h.includes('application/hwp+zip'); };
const sha1 = (p) => require('crypto').createHash('sha1').update(fs.readFileSync(p)).digest('hex');
// Hangul's own temp files in %TEMP% ($tm*.tmp from "save as", ~DF*.TMP): a run must not leave new ones behind
const tempLeftovers = () => fs.readdirSync(process.env.TEMP).filter((n) => /^\$tm.*\.tmp$|^~DF.*\.tmp$/i.test(n));
const isPdf = (p) => {
  try { const b = fs.readFileSync(p); return b.slice(0, 5).toString() === '%PDF-' && b.slice(-2048).toString('latin1').includes('%%EOF'); } catch (e) { return false; }
};
// PDF pages (count, sizes, text) with the app's own mupdf
let mupdfMod = null;
async function pdfInfo(p) {
  if (!mupdfMod) mupdfMod = await import(require('url').pathToFileURL(path.join(ROOT, 'node_modules', 'mupdf', 'dist', 'mupdf.js')).href);
  const doc = mupdfMod.Document.openDocument(fs.readFileSync(p), 'application/pdf');
  const n = doc.countPages();
  const sizes = [];
  for (let i = 0; i < n; i++) { const b = doc.loadPage(i).getBounds(); sizes.push([Math.round(b[2] - b[0]), Math.round(b[3] - b[1])]); }
  // pixels of page i that are clearly red (r well above g and b), at half size: a red watermark is drawn as a picture
  const red = (i) => {
    const px = doc.loadPage(i).toPixmap(mupdfMod.Matrix.scale(0.5, 0.5), mupdfMod.ColorSpace.DeviceRGB, false, true).getPixels();
    let c = 0;
    for (let k = 0; k < px.length; k += 3) if (px[k] - px[k + 1] > 60 && px[k] - px[k + 2] > 60) c++;
    return c;
  };
  return { n, sizes, red, text: (i) => doc.loadPage(i).toStructuredText('preserve-whitespace').asText() };
}
// a copy of a sample whose own print settings say "2쪽씩 모아 찍기" (hwpx settings.xml PrintInfo/PrintMethod 4), like
// the documents that came out 2 pages per PDF page before 2.1.0
function saveWithPrintMethod(file, pm) {
  const script = `$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$utf8 = New-Object System.Text.UTF8Encoding($false)
$z = [System.IO.Compression.ZipFile]::Open($env:HWPUT_PATCH, 'Update')
$e = $z.GetEntry('settings.xml')
$r = New-Object System.IO.StreamReader($e.Open(), $utf8); $t = $r.ReadToEnd(); $r.Close(); $e.Delete()
if ($t -notmatch 'xmlns:config=') { $t = $t -replace '<ha:HWPApplicationSetting ', '<ha:HWPApplicationSetting xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" ' }
$t = [regex]::Replace($t, '<config:config-item-set name="PrintInfo">.*?</config:config-item-set>', '')
$t = $t.Replace('</ha:HWPApplicationSetting>', '<config:config-item-set name="PrintInfo"><config:config-item name="PrintMethod" type="short">${pm}</config:config-item><config:config-item name="ZoomX" type="short">100</config:config-item><config:config-item name="ZoomY" type="short">100</config:config-item></config:config-item-set></ha:HWPApplicationSetting>')
$w = New-Object System.IO.StreamWriter($z.CreateEntry('settings.xml').Open(), $utf8); $w.Write($t); $w.Close(); $z.Dispose()
'ok'`;
  const r = require('child_process').spawnSync('powershell', ['-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(script, 'utf16le').toString('base64')],
    { encoding: 'utf8', env: Object.assign({}, process.env, { HWPUT_PATCH: file }) });
  if (!/ok/.test(r.stdout)) throw new Error('could not write the print method into ' + file + ': ' + r.stderr);
}

async function runAndWait(sec) {
  await click('#start');
  await waitFor(`${H}.running()`, 20, 'run started');
  await waitFor(`!${H}.running()`, sec, 'run finished');
}

function prepareInput() {
  fs.rmSync(OUT, { recursive: true, force: true });
  fs.mkdirSync(SHOTS, { recursive: true });
  fs.mkdirSync(path.join(IN, '하위 폴더'), { recursive: true });
  const names = fs.existsSync(SRC) ? fs.readdirSync(SRC).filter((n) => /\.hwpx$/i.test(n)) : [];
  if (names.length < 4) throw new Error(`need a folder with at least 4 .hwpx samples: npm test -- --src <folder> (tried ${SRC})`);
  const pick = names.slice(0, 6);
  pick.slice(0, 4).forEach((n) => fs.copyFileSync(path.join(SRC, n), path.join(IN, n)));
  pick.slice(4).forEach((n) => fs.copyFileSync(path.join(SRC, n), path.join(IN, '하위 폴더', n)));
  // landscape pages + seal: the files the SaveAs route gets wrong
  for (const n of names.filter((x) => /근태기록부|인건비/.test(x))) fs.copyFileSync(path.join(SRC, n), path.join(IN, '하위 폴더', n));
  fs.writeFileSync(path.join(IN, '깨진 파일.hwpx'), 'this is not a hwpx document');
  fs.writeFileSync(path.join(IN, '메모.txt'), 'not a hangul file');
  const all = [];
  const walk = (d) => { for (const e of fs.readdirSync(d, { withFileTypes: true })) { const p = path.join(d, e.name); if (e.isDirectory()) walk(p); else if (/\.hwpx?$/i.test(e.name)) all.push(p); } };
  walk(IN);
  return all;
}

async function main() {
  const inputs = prepareInput();
  log('inputs', inputs.length, 'in', IN);
  fs.mkdirSync(DATA, { recursive: true });
  fs.writeFileSync(path.join(DATA, 'settings.json'), JSON.stringify({
    method: 'printer', outMode: 'folder', outDir: PDFOUT, keepTree: true, conflict: 'rename', recursive: true,
    openWhenDone: false, timeoutSec: 120, bounds: { width: 1280, height: 800 },
  }, null, 2));
  const env = Object.assign({}, process.env, { HWPUT_DATA: DATA });
  const app = EXE
    ? spawn(EXE, [`--remote-debugging-port=${PORT}`], { env, stdio: 'ignore' })
    : spawn(path.join(ROOT, 'node_modules', 'electron', 'dist', 'electron.exe'), ['.', `--remote-debugging-port=${PORT}`], { cwd: ROOT, env, stdio: 'ignore' });
  let target = null;
  for (let i = 0; i < 80 && !target; i++) {
    await sleep(500);
    try { target = (await (await fetch(`http://127.0.0.1:${PORT}/json`)).json()).find((x) => x.type === 'page'); } catch (e) { /* not yet */ }
  }
  if (!target) throw new Error('no renderer');
  ws = new WebSocket(target.webSocketDebuggerUrl);
  await new Promise((r, j) => { ws.onopen = r; ws.onerror = j; });
  ws.onmessage = (m) => {
    const d = JSON.parse(m.data);
    if (d.id && pending.has(d.id)) { pending.get(d.id)(d); pending.delete(d.id); return; }
    if (d.method === 'Runtime.exceptionThrown') consoleErrors.push(d.params.exceptionDetails.exception ? d.params.exceptionDetails.exception.description : d.params.exceptionDetails.text);
    if (d.method === 'Runtime.consoleAPICalled' && d.params.type === 'error') consoleErrors.push(d.params.args.map((a) => a.value || a.description).join(' '));
  };
  await send('Runtime.enable', {});
  await send('Page.enable', {});
  await send('Emulation.setDeviceMetricsOverride', { width: 1280, height: 800, deviceScaleFactor: 1, mobile: false });
  try {
    await waitFor(`window.__hwput && ${H}.env() !== null`, 60, 'environment checked');
    const envr = await ev(`${H}.env()`);
    check('env', envr.com && envr.printer, envr);
    results.font = await ev("getComputedStyle(document.body).fontFamily + ' / loaded=' + document.fonts.check('16px Pretendard')");
    await shot('00_empty');

    // ---- 1. drop the input folder on the window (real CDP drag with a file list)
    for (const type of ['dragEnter', 'dragOver', 'drop']) {
      await send('Input.dispatchDragEvent', { type, x: 400, y: 400, data: { items: [], files: [IN], dragOperationsMask: 1 } });
      await sleep(150);
    }
    await waitFor(`${H}.items().length > 0`, 20, 'dropped folder listed');
    let list = await items();
    check('drop folder (recursive, .txt ignored)', list.length === inputs.length, { listed: list.length, expected: inputs.length });
    await shot('01_listed');

    // ---- 2. convert everything: Hancom PDF printer, into a separate folder keeping the subfolder
    const t0 = Date.now();
    await click('#start');
    await waitFor(`${H}.items().some((i) => i.status === 'run')`, 30, 'a file is converting');
    await shot('02_running');
    await waitFor(`!${H}.running()`, 600, 'run finished');
    results.convertSec = (Date.now() - t0) / 1000;
    list = await items();
    const done = list.filter((i) => i.status === 'done');
    const bad = list.find((i) => i.name === '깨진 파일.hwpx');
    check('all good files converted', done.length === inputs.length - 1, list.map((i) => [i.name, i.status, i.code, i.pages]));
    check('broken file fails with "open"', bad && bad.status === 'fail' && bad.code === 'open', bad);
    const pdfOk = done.every((i) => isPdf(i.dst) && i.dst.startsWith(PDFOUT));
    check('PDFs exist, are complete and sit in the output folder', pdfOk, done.map((i) => path.relative(OUT, i.dst)));
    check('subfolder kept', done.some((i) => i.dst.includes(path.join(PDFOUT, '하위 폴더'))));
    // compression (on by default, "권장"): every PDF went through it, the shown size is the file's size, nothing left over
    const sizeOf = (p) => { try { return fs.statSync(p).size; } catch (e) { return -1; } };
    check('compressed after conversion', done.every((i) => ['done', 'same'].includes(i.cstate)) && done.some((i) => i.cstate === 'done')
      && done.every((i) => sizeOf(i.dst) === i.bytes) && done.filter((i) => i.cstate === 'done').every((i) => i.bytes < i.before),
    done.map((i) => [i.name, i.cstate, i.before, i.bytes, sizeOf(i.dst)]));
    const tmpLeft = [];
    const walkTmp = (d) => { for (const e of fs.readdirSync(d, { withFileTypes: true })) { const p = path.join(d, e.name); if (e.isDirectory()) walkTmp(p); else if (/^~\$|\.tmp$/i.test(e.name)) tmpLeft.push(p); } };
    walkTmp(PDFOUT);
    check('no compression temp files left', tmpLeft.length === 0, tmpLeft);
    const bannerText = await ev("document.getElementById('status').textContent");
    check('status shows the saving', /압축으로 .+ 줄임/.test(bannerText), bannerText);
    const workLeft = fs.readdirSync(process.env.TEMP).filter((n) => /^hwput-/.test(n));
    check('temp work folder removed', workLeft.length === 0, workLeft);
    const q = require('child_process').spawnSync('powershell', ['-NoProfile', '-Command',
      "@(Get-PrintJob -PrinterName 'Hancom PDF' | Where-Object { $_.DocumentName -like 'hwput_*' }).Count"], { encoding: 'utf8' });
    check('no print jobs of ours left in the Hancom PDF queue', q.stdout.trim() === '0', q.stdout.trim());
    // a broken Hancom PDF printer is detected and (HWPUT_STUCK_CHOICE=saveas) the run goes on with SaveAs
    results.printerRoute = (await ev("document.getElementById('log').textContent")).includes('방식으로 변환함')
      ? 'printer made no PDF -> SaveAs fallback' : 'Hancom PDF printer';
    await shot('03_done');
    await printOptionTests(done, inputs);

    // ---- 3. same names again: "rename" makes "<name> (1).pdf"
    await ev(`${H}.save({ outMode: 'folder', outDir: ${JSON.stringify(PDFOUT)}, conflict: 'rename', compress: true })`);
    await click('#clearAll');
    await ev(`${H}.add(${JSON.stringify([IN])}, true)`);
    await ev(`(() => { document.querySelectorAll('button[data-act="retry"]').forEach((b) => b.click()); return true; })()`);
    await runAndWait(600);
    list = await items();
    check('conflict rename -> (1).pdf', list.filter((i) => i.status === 'done').every((i) => / \(1\)\.pdf$/.test(i.dst)), list.map((i) => baseName(i.dst)));

    // ---- 4. "skip"
    await ev(`${H}.save({ conflict: 'skip' })`);
    await ev(`(() => { document.querySelectorAll('button[data-act="retry"]').forEach((b) => b.click()); return true; })()`);
    await runAndWait(120);
    list = await items();
    check('conflict skip', list.filter((i) => i.name !== '깨진 파일.hwpx').every((i) => i.status === 'skip'), list.map((i) => i.status));
    await shot('04_skipped');

    // ---- 5. stop after the first file (overwrite so nothing is skipped)
    await ev(`${H}.save({ conflict: 'overwrite' })`);
    await click('#clearAll');
    await ev(`${H}.add(${JSON.stringify([IN])}, true)`);
    await click('#start');
    await waitFor(`${H}.items().some((i) => i.status === 'done')`, 120, 'first file done');
    await click('#stop');
    await waitFor(`!${H}.running()`, 60, 'stopped');
    list = await items();
    const c = { done: list.filter((i) => i.status === 'done').length, wait: list.filter((i) => i.status === 'wait').length };
    check('stop leaves the rest waiting', c.done >= 1 && c.wait >= 1 && c.done + c.wait >= list.length - 1, c);
    await shot('05_stopped');

    // ---- 6. SaveAs method into the same folder as the source
    await click('#clearAll');
    await ev(`${H}.save({ method: 'saveas', outMode: 'same', conflict: 'overwrite' })`);
    const one = inputs.find((p) => /근태기록부/.test(p)) || inputs[0];
    await ev(`${H}.add(${JSON.stringify([one])}, false)`);
    await runAndWait(180);
    list = await items();
    const sameDst = one.replace(/\.hwpx?$/i, '.pdf');
    check('saveas beside the source', list[0].status === 'done' && list[0].dst === sameDst && isPdf(sameDst), list[0]);
    await ev(`${H}.save({ method: 'printer' })`);

    // ---- 7. dark theme screenshot of a finished list
    await click('#clearAll');
    await ev(`${H}.save({ outMode: 'folder', conflict: 'rename' })`);
    await ev(`${H}.add(${JSON.stringify([IN])}, true)`);
    await runAndWait(600);
    await click('#logToggle');
    await shot('06_light_log');
    await click('#logToggle');
    await send('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-color-scheme', value: 'dark' }] });
    await shot('07_dark');
    await send('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-color-scheme', value: 'light' }] });

    // ---- 8. hwpx -> HWP (Hangul "save as"): each result opened again and compared with its source
    const HWPOUT = path.join(OUT, 'HWP 출력');
    const HWPXOUT = path.join(OUT, 'HWPX 출력');
    const tmBefore = tempLeftovers();
    const hidden = (id) => `document.getElementById('${id}').classList.contains('hidden')`;
    await click('#clearAll');
    await click('input[name="target"][value="hwp"]');
    check('PDF options hidden for HWP', await ev(`${hidden('pdfMethodCard')} && ${hidden('pdfPrintCard')} && ${hidden('pdfCompressCard')} && ${hidden('envPrinter')}`));
    await ev(`${H}.save({ outMode: 'folder', outDir: ${JSON.stringify(HWPOUT)}, conflict: 'rename' })`);
    await ev(`${H}.add(${JSON.stringify([IN])}, true)`);
    const startText = await ev("document.getElementById('start').textContent");
    check('start button names the format', startText === `HWP로 변환 (${inputs.length}개)`, startText);
    await runAndWait(600);
    list = await items();
    const hdone = list.filter((i) => i.status === 'done');
    const hbad = list.find((i) => i.name === '깨진 파일.hwpx');
    check('hwpx -> hwp: all good files', hdone.length === inputs.length - 1 && hbad && hbad.status === 'fail' && hbad.code === 'open',
      list.map((i) => [i.name, i.status, i.code]));
    check('hwp results are HWP documents in the output folder (subfolder kept)', hdone.every((i) => i.target === 'hwp' && i.dst.startsWith(HWPOUT)
      && /\.hwp$/i.test(i.dst) && isHwp(i.dst)) && hdone.some((i) => i.dst.includes(path.join(HWPOUT, '하위 폴더'))), hdone.map((i) => path.relative(OUT, i.dst)));
    check('hwp opened again: same pages and text', hdone.every((i) => i.same === true && i.pages2 === i.pages), hdone.map((i) => [i.name, i.pages, i.pages2, i.same]));
    const pdfPages = new Map(done.map((i) => [i.name, i.pages]));
    check('hwp page counts equal the PDF run', hdone.every((i) => pdfPages.get(i.name) === i.pages), hdone.map((i) => [i.name, pdfPages.get(i.name), i.pages]));
    await shot('08_hwp_done');

    // ---- 9. hwp -> HWPX beside the sources with "overwrite": a listed source is never a destination
    const MIX = path.join(OUT, '같은 폴더');
    fs.mkdirSync(MIX, { recursive: true });
    const first = hdone[0];
    const base = first.name.replace(/\.hwpx$/i, '');
    fs.copyFileSync(first.dst, path.join(MIX, base + '.hwp'));
    fs.copyFileSync(inputs.find((p) => path.basename(p) === first.name), path.join(MIX, base + '.hwpx'));
    const keep = sha1(path.join(MIX, base + '.hwpx'));
    await click('#clearAll');
    await click('input[name="target"][value="hwpx"]');
    await ev(`${H}.save({ outMode: 'same', conflict: 'overwrite' })`);
    await ev(`${H}.add(${JSON.stringify([MIX])}, false)`);
    await runAndWait(180);
    list = await items();
    const sk = list.find((i) => /\.hwpx$/i.test(i.name));
    const cv = list.find((i) => /\.hwp$/i.test(i.name));
    check('a file already in the format is skipped', sk && sk.status === 'skip' && sk.skipWhy === 'same', sk);
    check('a listed source is never overwritten', cv && cv.status === 'done' && baseName(cv.dst) === `${base} (1).hwpx` && isHwpx(cv.dst)
      && sha1(path.join(MIX, base + '.hwpx')) === keep, cv);

    // ---- 10. all the HWP results -> HWPX into a folder
    await click('#clearAll');
    await ev(`${H}.save({ outMode: 'folder', outDir: ${JSON.stringify(HWPXOUT)}, conflict: 'rename' })`);
    await ev(`${H}.add(${JSON.stringify([HWPOUT])}, true)`);
    await runAndWait(600);
    list = await items();
    check('hwp -> hwpx: all converted, HWPX documents, same pages and text', list.length === hdone.length && list.every((i) => i.status === 'done'
      && i.dst.startsWith(HWPXOUT) && isHwpx(i.dst) && i.same === true && i.pages2 === i.pages), list.map((i) => [i.name, i.status, i.pages, i.pages2, i.same]));
    await shot('09_hwpx_done');
    await click('input[name="target"][value="pdf"]');
    list = await items();
    check('switching the format puts finished files back to waiting', list.every((i) => i.status === 'wait'), list.map((i) => i.status));
    check('PDF options shown again', await ev(`!${hidden('pdfMethodCard')} && !${hidden('pdfCompressCard')}`));
    const tmNew = tempLeftovers().filter((n) => !tmBefore.includes(n));
    check('no Hangul temp files left in %TEMP%', tmNew.length === 0, tmNew);
    check('temp work folders removed', fs.readdirSync(process.env.TEMP).filter((n) => /^hwput-/.test(n)).length === 0);
  } finally {
    try {
      const logText = await ev("document.getElementById('log').textContent");
      results.printerFallbacks = (logText.match(/방식으로 변환함/g) || []).length;   // runs where the converter made no PDF
    } catch (e) { /* app gone */ }
    results.consoleErrors = consoleErrors;
    fs.writeFileSync(path.join(OUT, `results${EXE ? '-exe' : ''}.json`), JSON.stringify(results, null, 2));
    const failed = Object.entries(results).filter(([, v]) => v && v.ok === false).map(([k]) => k);
    log('summary:', failed.length ? 'FAILED ' + failed.join(', ') : 'all checks passed', '| console errors', consoleErrors.length, '| convert', results.convertSec, 's | font', results.font,
      '| printer fallbacks', results.printerFallbacks);
    try { process.kill(app.pid); } catch (e) { /* gone */ }
    spawn('taskkill', ['/PID', String(app.pid), '/T', '/F'], { stdio: 'ignore' });
  }
}
function baseName(p) { return String(p || '').split(/[\\/]/).pop(); }

// ---- 2b. print options: a document saved with "2쪽씩 모아 찍기" through the Hancom PDF printer (and SaveAs)
async function printOptionTests(done, inputs) {
  const PRIN = path.join(OUT, '인쇄 설정');
  const PROUT = path.join(OUT, '인쇄 설정 출력');
  fs.mkdirSync(PRIN, { recursive: true });
  // --print-src <hwpx with 4+ pages> (or HWPUT_PRINT_SAMPLE), else the longest of the samples
  const multi = done.slice().sort((a, b) => b.pages - a.pages)[0];
  const src = PRINT_SRC && fs.existsSync(PRINT_SRC) ? PRINT_SRC : multi && inputs.find((p) => path.basename(p) === multi.name);
  if (!src || (src !== PRINT_SRC && multi.pages < 4)) { check('print options: a sample with 4+ pages', false, multi); return; }
  const twoUp = path.join(PRIN, '모아찍기 문서.hwpx');
  fs.copyFileSync(src, twoUp);
  saveWithPrintMethod(twoUp, 4);
  log('print options on', baseName(src), 'saved as 2-up');
  const hidden = (id) => `document.getElementById('${id}').classList.contains('hidden')`;
  check('print card shown for PDF', await ev(`!${hidden('pdfPrintCard')} && ${hidden('prSaveasNote')}`));
  await ev(`${H}.save({ outMode: 'folder', outDir: ${JSON.stringify(PROUT)}, conflict: 'overwrite', compress: false, method: 'printer' })`);
  const logText = () => ev("document.getElementById('log').textContent");
  const convert = async (print, wm, sec) => {
    await ev(`${H}.resetPrint()`);
    if (print || wm) await ev(`${H}.savePrint(${JSON.stringify(print || {})}, ${JSON.stringify(wm || null)})`);
    await click('#clearAll');
    await ev(`${H}.add(${JSON.stringify([twoUp])}, false)`);
    await runAndWait(sec || 240);
    return (await items())[0];
  };
  const keep = (it, name) => { const p = path.join(PROUT, name); fs.copyFileSync(it.dst, p); return p; };

  // default: one page per page although the document says 2 per sheet
  let it = await convert(null);
  const n = it.pages || 0;   // the document's page count as Hangul reports it
  const single = it.status === 'done' ? await pdfInfo(keep(it, 'single.pdf')) : null;
  check('print default = one page per page', single && single.n === n, { status: it.status, code: it.code, pdfPages: single && single.n, docPages: n });
  check('log names the document\'s own 2-up setting', /「2쪽씩 모아 찍기」 대신/.test(await logText()));
  // the document's own setting
  it = await convert({ layout: 'doc' });
  let info = it.status === 'done' ? await pdfInfo(it.dst) : null;
  check('layout "doc" keeps 2 per sheet', info && info.n === Math.ceil(n / 2) && info.sizes[0][0] > info.sizes[0][1], { status: it.status, pdfPages: info && info.n, sizes: info && info.sizes.slice(0, 2) });
  // 4 per sheet
  it = await convert({ layout: 'nup4' });
  info = it.status === 'done' ? await pdfInfo(it.dst) : null;
  check('layout nup4', info && info.n === Math.ceil(n / 4), { status: it.status, pdfPages: info && info.n });
  // pages 2-3, reversed, grey (grey printing splits the text runs differently: compare the glyphs, not their order)
  it = await convert({ range: 'custom', rangeText: '2-3', reverse: true, color: 1 });
  info = it.status === 'done' ? await pdfInfo(it.dst) : null;
  const sig = (s) => s.replace(/\s+/g, '').split('').sort().join('');
  check('range 2-3 reversed', info && single && info.n === 2 && sig(info.text(0)) === sig(single.text(2)) && sig(info.text(1)) === sig(single.text(1)),
    { status: it.status, pdfPages: info && info.n });
  // automatic footer: ^f is the source's name, not the copy the worker prints
  it = await convert({ foot: true, footL: '^f', footC: '', footR: '^P쪽 중 ^p쪽' });
  info = it.status === 'done' ? await pdfInfo(it.dst) : null;
  const t0 = info ? info.text(0) : '';
  check('auto footer prints the source name and page count', info && info.n === n && t0.includes('모아찍기 문서.hwpx') && !/hwput_/.test(t0) && t0.includes(`${n}쪽 중 1쪽`),
    t0.split('\n').filter((l) => /hwpx|쪽 중/.test(l)));
  // text watermark, "watermark effect" off: the colour as chosen (with Hangul's effect on it prints at about a quarter
  // of its strength, too pale for this red test)
  it = await convert(null, { type: 'text', text: 'E2E 워터마크', size: 50, color: '#d02020', transparency: 40, angle: 30, washout: false });
  info = it.status === 'done' ? await pdfInfo(it.dst) : null;
  const redWm = info ? info.red(0) : 0;
  const redPlain = single ? single.red(0) : 0;
  check('text watermark (red pixels on page 1)', info && info.n === n && redWm > redPlain + 300, { status: it.status, pdfPages: info && info.n, redWm, redPlain });
  await ev("(() => { document.querySelectorAll('.pr-sec').forEach((d) => { d.open = true; }); document.getElementById('side').scrollTop = document.getElementById('pdfPrintCard').offsetTop - 10; return true; })()");
  await shot('03b_print_options');
  await ev("(() => { document.querySelectorAll('.pr-sec').forEach((d) => { d.open = false; }); document.getElementById('side').scrollTop = 0; return true; })()");
  // nothing to print: page 1 and even pages only -> its own message, no "converter stuck" question
  const tNo = Date.now();
  it = await convert({ range: 'custom', rangeText: '1', evenOdd: 2 }, null, 120);
  check('no matching page -> "nopages"', it.status === 'fail' && it.code === 'nopages', { status: it.status, code: it.code, sec: (Date.now() - tNo) / 1000 });
  // SaveAs: the layout goes in through the document's print info
  await ev(`${H}.save({ method: 'saveas' })`);
  check('SaveAs: note shown, other sections off', await ev(`!${hidden('prSaveasNote')} && document.getElementById('prSecRange').classList.contains('off')`));
  it = await convert(null);
  info = it.status === 'done' ? await pdfInfo(it.dst) : null;
  check('SaveAs default = one page per page', info && info.n === n, { status: it.status, pdfPages: info && info.n });
  it = await convert({ layout: 'nup4' });
  info = it.status === 'done' ? await pdfInfo(it.dst) : null;
  check('SaveAs nup4', info && info.n === Math.ceil(n / 4), { status: it.status, pdfPages: info && info.n });
  // back to the defaults for the rest of the test
  await ev(`${H}.resetPrint()`);
  await ev(`${H}.save({ method: 'printer', compress: true })`);
  const q = require('child_process').spawnSync('powershell', ['-NoProfile', '-Command',
    "@(Get-PrintJob -PrinterName 'Hancom PDF' | Where-Object { $_.DocumentName -like 'hwput_*' }).Count"], { encoding: 'utf8' });
  check('print options: no print jobs left', q.stdout.trim() === '0', q.stdout.trim());
}

main().catch((e) => { console.error(e); process.exitCode = 1; });
