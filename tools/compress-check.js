// Checks src/compress on a folder of PDFs without touching them: size before/after, page text identical, and a visual
// comparison (every page rendered before and after at 96 dpi with MuPDF: mean difference and share of pixels that
// changed by more than 48/255). The page with the largest difference is saved as PNG pair for a look.
//   node tools/compress-check.js <folder with PDFs> [--level recommended|higher-quality|smaller-size] [--out <folder>]
'use strict';
const fs = require('fs');
const path = require('path');
const { compressPdf } = require('../src/compress/compress');

const args = process.argv.slice(2);
const opt = (k, d) => { const i = args.indexOf(k); return i >= 0 ? args[i + 1] : d; };
const DIR = args[0];
const LEVEL = opt('--level', 'recommended');
const OUT = opt('--out', path.join('C:/Temp', 'hwpx2pdf_compress_check', LEVEL));
if (!DIR || !fs.existsSync(DIR)) { console.error('usage: node tools/compress-check.js <folder with PDFs> [--level ...]'); process.exit(2); }

function render(mupdf, bytes) {
  const doc = mupdf.Document.openDocument(bytes, 'application/pdf');
  const pages = [];
  try {
    for (let i = 0; i < doc.countPages(); i++) {
      const page = doc.loadPage(i);
      const pm = page.toPixmap(mupdf.Matrix.scale(96 / 72, 96 / 72), mupdf.ColorSpace.DeviceRGB, false, true);
      pages.push({ w: pm.getWidth(), h: pm.getHeight(), stride: pm.getStride(), px: pm.getPixels().slice(), png: () => null, pm });
      page.destroy();
    }
  } finally { doc.destroy(); }
  return pages;
}

function texts(mupdf, bytes) {
  const doc = mupdf.Document.openDocument(bytes, 'application/pdf');
  try {
    const t = [];
    for (let i = 0; i < doc.countPages(); i++) { const p = doc.loadPage(i); const s = p.toStructuredText(); t.push(s.asText()); s.destroy(); p.destroy(); }
    return t;
  } finally { doc.destroy(); }
}

function diff(a, b) {
  if (a.w !== b.w || a.h !== b.h) return { mean: 255, changed: 1 };
  let sum = 0; let changed = 0;
  for (let y = 0; y < a.h; y++) {
    for (let x = 0; x < a.w * 3; x += 3) {
      const i = y * a.stride + x; const j = y * b.stride + x;
      const d = Math.max(Math.abs(a.px[i] - b.px[j]), Math.abs(a.px[i + 1] - b.px[j + 1]), Math.abs(a.px[i + 2] - b.px[j + 2]));
      sum += d; if (d > 48) changed++;
    }
  }
  const n = a.w * a.h;
  return { mean: sum / n, changed: changed / n };
}

(async () => {
  const mupdf = await import('mupdf');
  fs.mkdirSync(OUT, { recursive: true });
  const kb = (n) => (n / 1024).toFixed(0) + ' KB';
  let before = 0; let after = 0; let bad = 0;
  for (const name of fs.readdirSync(DIR).filter((n) => /\.pdf$/i.test(n))) {
    const input = fs.readFileSync(path.join(DIR, name));
    const t0 = Date.now();
    const r = await compressPdf(input, LEVEL);
    const ms = Date.now() - t0;
    const sameText = JSON.stringify(texts(mupdf, input)) === JSON.stringify(texts(mupdf, r.bytes));
    const pa = render(mupdf, input); const pb = render(mupdf, r.bytes);
    let worst = { mean: 0, changed: 0, page: -1 };
    for (let i = 0; i < pa.length; i++) {
      const d = i < pb.length ? diff(pa[i], pb[i]) : { mean: 255, changed: 1 };
      if (d.mean > worst.mean) worst = Object.assign(d, { page: i });
    }
    const pagesOk = pa.length === pb.length;
    if (worst.page >= 0) {
      const stem = name.replace(/\.pdf$/i, '');
      fs.writeFileSync(path.join(OUT, `${stem} p${worst.page + 1} a.png`), pa[worst.page].pm.asPNG());
      fs.writeFileSync(path.join(OUT, `${stem} p${worst.page + 1} b.png`), pb[worst.page].pm.asPNG());
    }
    for (const p of pa.concat(pb)) p.pm.destroy();
    fs.writeFileSync(path.join(OUT, name), r.bytes);
    before += r.originalSize; after += r.outputSize;
    const ok = sameText && pagesOk && worst.changed < 0.01;
    if (!ok) bad++;
    console.log(`${ok ? 'ok ' : 'BAD'} ${kb(r.originalSize).padStart(7)} -> ${kb(r.outputSize).padStart(7)} (${(100 * r.outputSize / r.originalSize).toFixed(0).padStart(3)}%)`
      + ` text ${sameText ? 'same' : 'DIFF'} pages ${pa.length}/${pb.length} worst p${worst.page + 1} mean ${worst.mean.toFixed(2)} changed ${(worst.changed * 100).toFixed(2)}%`
      + ` img ${r.imageStats.imagesReplaced}/${r.imageStats.imagesFound}${r.keptOriginal ? ' KEPT ORIGINAL' : ''} ${ms} ms | ${name}`);
  }
  console.log(`total ${kb(before)} -> ${kb(after)} (${(100 * after / before).toFixed(0)}%), ${bad} file(s) flagged; output + worst-page PNGs in ${OUT}`);
})();
