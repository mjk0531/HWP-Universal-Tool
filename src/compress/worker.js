'use strict';
// Compression worker thread (worker_threads): main posts { key, path, level } one at a time, the file is compressed in
// place and only when the result is smaller and every page's text is unchanged (see compress.js). The window stays
// responsive while MuPDF works.
const { parentPort } = require('worker_threads');
const fs = require('fs');
const path = require('path');
const { compressPdf } = require('./compress');

parentPort.on('message', async (job) => {
  const t0 = Date.now();
  const reply = (r) => parentPort.postMessage(Object.assign({ key: job.key, ms: Date.now() - t0 }, r));
  let input;
  try {
    input = fs.readFileSync(job.path);
  } catch (e) {
    return reply({ ok: false, error: 'read', msg: e.message });
  }
  let r;
  try {
    r = await compressPdf(input, job.level);
  } catch (e) {
    return reply({ ok: false, error: 'compress', msg: String((e && e.message) || e), before: input.length });
  }
  if (r.keptOriginal || r.outputSize >= r.originalSize) {
    return reply({ ok: true, written: false, kept: r.keptOriginal, before: r.originalSize, after: r.originalSize });
  }
  // write beside the PDF, then replace it in one step: a half-written PDF never takes the original's place
  const tmp = path.join(path.dirname(job.path), '~$' + path.basename(job.path) + '.tmp');
  try {
    fs.writeFileSync(tmp, r.bytes);
    fs.renameSync(tmp, job.path);
  } catch (e) {
    try { fs.rmSync(tmp, { force: true }); } catch (e2) { /* gone */ }
    return reply({ ok: false, error: 'write', msg: e.message, before: r.originalSize });
  }
  return reply({ ok: true, written: true, before: r.originalSize, after: r.outputSize, images: r.imageStats.imagesReplaced });
});
