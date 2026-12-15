'use strict';
// PDF compression for the converted files: a Node port of compressPdf() in PDF_Tool (src/lib/compress.ts, commit 7784a1c
// "Compress: keep text, seal masks and colours intact"), same levels and the same two phases:
//   Phase 1 (pdf-lib): re-encode embedded RGB / gray rasters (JPEG, Flate) as smaller JPEGs, downsampled to the level's
//     size limit. Only the stored base samples are re-encoded; every other key of the image stays: above all /SMask and
//     /Mask, which is how Hangul PDFs draw a seal (직인) - dropping it turns the seal into an opaque box over the text.
//     Images that can't be re-encoded without a visible change (CMYK and other colour spaces, colour-key masks, /Decode
//     arrays, 16-bit, ...) are left as they are. Text, fonts and vectors are untouched.
//   Phase 2 (MuPDF): subset fonts, garbage-collect with deduplication, compress streams, object streams. Content-stream
//     clean/sanitize runs on a copy and is kept only when every page's text still matches the original; if even the plain
//     save changes text, the original file is returned untouched.
// Differences from the browser version, none of them in what gets changed: the canvas work (JPEG decode, downscale, JPEG
// encode) is done with MuPDF (Image, DrawDevice, Pixmap.asJPEG at the same quality), Flate samples are inflated with zlib,
// and the document's metadata is kept (pdf-lib would otherwise stamp itself as Producer).
// MuPDF is AGPL-3.0-or-later.
const zlib = require('zlib');
const {
  PDFArray, PDFBool, PDFDict, PDFDocument, PDFName, PDFNumber, PDFRawStream, PDFRef, PDFStream,
} = require('pdf-lib');

/* ---------- levels (same as PDF_Tool) ---------- */

const LEVEL_PRESETS = {
  'higher-quality': { imageQuality: 0.88, maxImagePx: 2400 },
  recommended: { imageQuality: 0.8, maxImagePx: 2000 },
  'smaller-size': { imageQuality: 0.65, maxImagePx: 1280 },
};
const DEFAULT_LEVEL = 'recommended';

let mupdfPromise = null;
const getMupdf = () => (mupdfPromise = mupdfPromise || import('mupdf'));

/* ---------- public API ---------- */

/**
 * @param {Uint8Array} input   the PDF
 * @param {string} level       'higher-quality' | 'recommended' | 'smaller-size'
 * @returns {Promise<{bytes: Uint8Array, originalSize: number, outputSize: number, keptOriginal: boolean, imageStats: object}>}
 */
async function compressPdf(input, level) {
  const preset = LEVEL_PRESETS[level] || LEVEL_PRESETS[DEFAULT_LEVEL];
  const inputBytes = new Uint8Array(input);
  const mupdf = await getMupdf();

  const phase1 = await recompressEmbeddedImages(mupdf, inputBytes, preset);

  let finalBytes;
  let keptOriginal = false;
  try {
    const pass = runMupdfPass(mupdf, inputBytes, phase1.bytes);
    finalBytes = pass.bytes;
    keptOriginal = pass.keptOriginal;
    if (pass.keptOriginal) {
      phase1.stats.imagesReplaced = 0;
      phase1.stats.bytesSaved = 0;
    }
  } catch (e) {
    // MuPDF failed: the phase-1 result still is a valid, smaller-or-equal PDF
    finalBytes = phase1.bytes;
  }
  return {
    bytes: finalBytes,
    originalSize: inputBytes.byteLength,
    outputSize: finalBytes.byteLength,
    keptOriginal,
    imageStats: phase1.stats,
  };
}

/* ===========================================================
 * Phase 1 - image recompression
 * =========================================================== */

async function recompressEmbeddedImages(mupdf, bytes, options) {
  const pdf = await PDFDocument.load(bytes, { ignoreEncryption: true, updateMetadata: false });

  // Refs used as another image's SMask / Mask are alpha / stencil companions, not pictures: never re-encode them.
  const alphaCompanionRefs = new Set();
  for (const [, obj] of pdf.context.enumerateIndirectObjects()) {
    if (!(obj instanceof PDFRawStream)) continue;
    const sm = obj.dict.get(PDFName.of('SMask'));
    if (sm) alphaCompanionRefs.add(sm.toString());
    const m = obj.dict.get(PDFName.of('Mask'));
    if (m) alphaCompanionRefs.add(m.toString());
  }

  const candidates = [];
  for (const [ref, obj] of pdf.context.enumerateIndirectObjects()) {
    if (!(obj instanceof PDFRawStream)) continue;
    if (obj.dict.get(PDFName.of('Subtype')) !== PDFName.of('Image')) continue;
    if (alphaCompanionRefs.has(ref.toString())) continue;
    candidates.push({ ref, stream: obj });
  }

  const stats = { imagesFound: candidates.length, imagesReplaced: 0, bytesSaved: 0, jpegHandled: 0, flateHandled: 0, otherSkipped: 0 };

  for (const { ref, stream } of candidates) {
    try {
      const rep = recompressOneImage(mupdf, pdf, stream, options, stats);
      if (rep) {
        // Rewrite only the encoding keys; SMask / Mask and the rest stay on the image (see the header).
        const newDict = stream.dict.clone(pdf.context);
        newDict.delete(PDFName.of('DecodeParms'));
        newDict.delete(PDFName.of('Decode'));
        newDict.set(PDFName.of('Width'), PDFNumber.of(rep.width));
        newDict.set(PDFName.of('Height'), PDFNumber.of(rep.height));
        newDict.set(PDFName.of('ColorSpace'), rep.colorSpace);
        newDict.set(PDFName.of('BitsPerComponent'), PDFNumber.of(8));
        newDict.set(PDFName.of('Filter'), PDFName.of('DCTDecode'));
        newDict.set(PDFName.of('Length'), PDFNumber.of(rep.bytes.byteLength));
        pdf.context.assign(ref, PDFRawStream.of(newDict, rep.bytes));
        stats.imagesReplaced += 1;
        stats.bytesSaved += stream.contents.byteLength - rep.bytes.byteLength;
      }
    } catch (e) {
      stats.otherSkipped += 1;
    }
  }
  return { bytes: await pdf.save({ useObjectStreams: true }), stats };
}

function recompressOneImage(mupdf, pdf, stream, options, stats) {
  const filterKind = imageFilterKind(stream.dict);
  const plan = filterKind === 'other' ? null : planImage(pdf, stream, filterKind);
  if (!plan) {
    stats.otherSkipped += 1;
    return null;
  }
  // Both decoders return the stored base samples, never composited with the image's SMask / Mask.
  let pixels = null;
  if (filterKind === 'jpeg') {
    stats.jpegHandled += 1;
    pixels = decodeJpegImage(mupdf, stream, plan.channels);
  } else {
    stats.flateHandled += 1;
    pixels = decodeFlateImage(stream, plan.channels);
  }
  if (!pixels) return null;
  // a decode that doesn't fit the image's unit square (e.g. a rotated JPEG) is left alone
  if (pixels.width !== numberOf(stream.dict, 'Width') || pixels.height !== numberOf(stream.dict, 'Height')) return null;

  const [targetW, targetH] = plan.keepSize
    ? [pixels.width, pixels.height]
    : clampDimensions(pixels.width, pixels.height, options.maxImagePx);
  const newBytes = encodeJpeg(mupdf, pixels, targetW, targetH, options.imageQuality);

  if (newBytes.byteLength >= stream.contents.byteLength) return null;   // only when it actually saves bytes
  return { bytes: newBytes, width: targetW, height: targetH, colorSpace: plan.colorSpace };
}

/** Can the image be re-encoded as an RGB JPEG without a visible change, and with which colour space? null = leave it. */
function planImage(pdf, stream, kind) {
  const d = stream.dict;
  if (d.get(PDFName.of('ImageMask')) === PDFBool.True) return null;            // stencil masks are not pictures
  if (d.lookup(PDFName.of('Mask')) instanceof PDFArray) return null;           // colour-key mask: exact sample values matter
  if (!isDefaultDecode(d.lookup(PDFName.of('Decode')))) return null;
  const bpc = numberOf(d, 'BitsPerComponent');
  if (bpc !== undefined && bpc !== 8) return null;

  const color = imageColor(pdf, d.get(PDFName.of('ColorSpace')), kind);
  if (!color) return null;

  if (kind === 'jpeg') {
    const dp = d.lookup(PDFName.of('DecodeParms'));
    if (dp instanceof PDFDict && dp.has(PDFName.of('ColorTransform'))) return null;
    if (jpegComponents(stream.contents) !== color.channels) return null;
  }

  const smask = d.lookup(PDFName.of('SMask'));
  const keepSize = smask instanceof PDFStream && smask.dict.has(PDFName.of('Matte'));
  if (keepSize && color.channels !== 3) return null;
  return Object.assign({}, color, { keepSize });
}

/** RGB and gray only; an ICC-profiled RGB JPEG keeps its ICCBased colour space. */
function imageColor(pdf, raw, kind) {
  const cs = raw instanceof PDFRef ? pdf.context.lookup(raw) : raw;
  if (cs === PDFName.of('DeviceRGB')) return { channels: 3, colorSpace: PDFName.of('DeviceRGB') };
  if (cs === PDFName.of('DeviceGray')) return { channels: 1, colorSpace: PDFName.of('DeviceRGB') };
  if (kind !== 'jpeg' || !raw || !(cs instanceof PDFArray) || cs.size() < 2) return null;
  const family = cs.lookup(0);
  if (family === PDFName.of('ICCBased')) {
    const profile = cs.lookup(1);
    if (profile instanceof PDFStream && numberOf(profile.dict, 'N') === 3) return { channels: 3, colorSpace: raw };
  }
  if (family === PDFName.of('CalRGB')) return { channels: 3, colorSpace: raw };
  return null;
}

function isDefaultDecode(decode) {
  if (!decode) return true;
  if (!(decode instanceof PDFArray)) return false;
  for (let i = 0; i < decode.size(); i++) {
    const v = decode.lookup(i);
    if (!(v instanceof PDFNumber) || v.asNumber() !== (i % 2 === 0 ? 0 : 1)) return false;
  }
  return true;
}

/** Colour components declared in a JPEG's SOFn header (0 = not found). */
function jpegComponents(b) {
  if (b[0] !== 0xff || b[1] !== 0xd8) return 0;
  let i = 2;
  while (i + 3 < b.length) {
    if (b[i] !== 0xff) return 0;
    const marker = b[i + 1];
    if (marker === 0xff) { i += 1; continue; }
    if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd8)) { i += 2; continue; }
    if (marker === 0xd9 || marker === 0xda) return 0;
    const isSof = marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc;
    if (isSof) return i + 9 < b.length ? b[i + 9] : 0;
    i += 2 + ((b[i + 2] << 8) | b[i + 3]);
  }
  return 0;
}

function imageFilterKind(dict) {
  const filter = dict.get(PDFName.of('Filter'));
  const last = filter instanceof PDFArray && filter.size() > 0 ? filter.get(filter.size() - 1) : filter;
  if (last === PDFName.of('DCTDecode')) return 'jpeg';
  if (last === PDFName.of('FlateDecode')) return 'flate';
  return 'other';
}

/** Raw JPEG samples as RGBA (no colour management, like createImageBitmap(..., {colorSpaceConversion: 'none'})). */
function decodeJpegImage(mupdf, stream, channels) {
  let img = null;
  let pm = null;
  try {
    img = new mupdf.Image(stream.contents);
    pm = img.toPixmap();
    const n = pm.getNumberOfComponents();
    if (pm.getAlpha() || n !== channels) return null;
    const width = pm.getWidth();
    const height = pm.getHeight();
    const stride = pm.getStride();
    const src = pm.getPixels();
    const data = new Uint8ClampedArray(width * height * 4);
    for (let y = 0; y < height; y++) {
      let p = y * stride;
      let q = y * width * 4;
      for (let x = 0; x < width; x++, q += 4) {
        if (n === 3) { data[q] = src[p]; data[q + 1] = src[p + 1]; data[q + 2] = src[p + 2]; p += 3; }
        else { data[q] = data[q + 1] = data[q + 2] = src[p]; p += 1; }
        data[q + 3] = 255;
      }
    }
    return { width, height, data };
  } catch (e) {
    return null;
  } finally {
    if (pm) pm.destroy();
    if (img) img.destroy();
  }
}

function decodeFlateImage(stream, channels) {
  const d = stream.dict;
  const width = numberOf(d, 'Width');
  const height = numberOf(d, 'Height');
  if (!width || !height) return null;
  const bpc = numberOf(d, 'BitsPerComponent') ?? 8;
  if (bpc !== 8) return null;

  let raw;
  try {
    raw = new Uint8Array(zlib.inflateSync(stream.contents));
  } catch (e) {
    return null;
  }

  let predictor = 1;
  let columns = width;
  const dp = d.get(PDFName.of('DecodeParms'));
  if (dp instanceof PDFDict) {
    predictor = numberOf(dp, 'Predictor') ?? 1;
    columns = numberOf(dp, 'Columns') ?? width;
  }

  let pixels;
  if (predictor === 1) {
    pixels = raw;
  } else if (predictor >= 10 && predictor <= 15) {
    pixels = reversePngPredictor(raw, columns, height, channels);
    if (!pixels.length) return null;
  } else {
    return null;
  }
  if (pixels.length < width * height * channels) return null;

  const data = new Uint8ClampedArray(width * height * 4);
  if (channels === 3) {
    for (let p = 0, q = 0; q < data.length; p += 3, q += 4) {
      data[q] = pixels[p]; data[q + 1] = pixels[p + 1]; data[q + 2] = pixels[p + 2]; data[q + 3] = 255;
    }
  } else {
    for (let p = 0, q = 0; q < data.length; p += 1, q += 4) {
      data[q] = data[q + 1] = data[q + 2] = pixels[p]; data[q + 3] = 255;
    }
  }
  return { width, height, data };
}

/** Reverse the per-row PNG predictor filter (types 0-4). */
function reversePngPredictor(raw, width, height, channels) {
  const rowBytes = width * channels;
  const out = new Uint8Array(height * rowBytes);
  let prevRow = new Uint8Array(rowBytes);
  let inPos = 0;
  for (let y = 0; y < height; y++) {
    if (inPos >= raw.length) return new Uint8Array(0);
    const filter = raw[inPos++];
    const rowEnd = Math.min(inPos + rowBytes, raw.length);
    const row = raw.subarray(inPos, rowEnd);
    inPos = rowEnd;
    const outRow = out.subarray(y * rowBytes, (y + 1) * rowBytes);
    for (let x = 0; x < rowBytes; x++) {
      const left = x >= channels ? outRow[x - channels] : 0;
      const above = prevRow[x];
      const upperLeft = x >= channels ? prevRow[x - channels] : 0;
      const cur = row[x] ?? 0;
      let val = cur;
      switch (filter) {
        case 1: val = (cur + left) & 0xff; break;
        case 2: val = (cur + above) & 0xff; break;
        case 3: val = (cur + Math.floor((left + above) / 2)) & 0xff; break;
        case 4: {
          const p = left + above - upperLeft;
          const pa = Math.abs(p - left);
          const pb = Math.abs(p - above);
          const pc = Math.abs(p - upperLeft);
          const pred = pa <= pb && pa <= pc ? left : pb <= pc ? above : upperLeft;
          val = (cur + pred) & 0xff;
          break;
        }
        default: break;   // 0 (None) and unknown filters
      }
      outRow[x] = val;
    }
    prevRow = outRow;
  }
  return out;
}

/** RGBA pixels -> RGB JPEG at targetW x targetH (smooth downscale, white under any transparency like the canvas). */
function encodeJpeg(mupdf, pixels, targetW, targetH, quality) {
  const { width, height, data } = pixels;
  const owned = [];
  try {
    const src = new mupdf.Pixmap(mupdf.ColorSpace.DeviceRGB, [0, 0, width, height], false);
    owned.push(src);
    const stride = src.getStride();
    const out = src.getPixels();
    for (let y = 0; y < height; y++) {
      let p = y * width * 4;
      let q = y * stride;
      for (let x = 0; x < width; x++, p += 4, q += 3) {
        const a = data[p + 3];
        if (a === 255) { out[q] = data[p]; out[q + 1] = data[p + 1]; out[q + 2] = data[p + 2]; }
        else {
          out[q] = (data[p] * a + 255 * (255 - a)) / 255;
          out[q + 1] = (data[p + 1] * a + 255 * (255 - a)) / 255;
          out[q + 2] = (data[p + 2] * a + 255 * (255 - a)) / 255;
        }
      }
    }
    let target = src;
    if (targetW !== width || targetH !== height) {
      const image = new mupdf.Image(src);
      owned.push(image);
      target = new mupdf.Pixmap(mupdf.ColorSpace.DeviceRGB, [0, 0, targetW, targetH], false);
      owned.push(target);
      target.clear(255);
      const dev = new mupdf.DrawDevice(mupdf.Matrix.identity, target);
      owned.push(dev);
      dev.fillImage(image, [targetW, 0, 0, targetH, 0, 0], 1);
      dev.close();
    }
    return new Uint8Array(target.asJPEG(Math.round(quality * 100)));   // canvas toBlob(q) = libjpeg quality q*100
  } finally {
    for (const o of owned.reverse()) { try { o.destroy(); } catch (e) { /* freed */ } }
  }
}

/* ===========================================================
 * Phase 2 - MuPDF structural pass
 * =========================================================== */

const MUPDF_SAVE_OPTIONS = {
  compress: true,
  'compress-images': true,
  'compress-fonts': true,
  garbage: 'deduplicate',   // remove unreferenced objects and merge identical streams (sweeps phase-1 orphans)
  objstms: true,
};
// clean + sanitize: smaller on most files but on some it removes every character from a page -> only on a checked copy
const MUPDF_CLEAN_OPTIONS = Object.assign({}, MUPDF_SAVE_OPTIONS, { clean: true, sanitize: true });

function runMupdfPass(mupdf, original, bytes) {
  const reference = pageTexts(mupdf, original);
  const plain = mupdfSave(mupdf, bytes, MUPDF_SAVE_OPTIONS, true);
  if (!sameTexts(pageTexts(mupdf, plain), reference)) return { bytes: original, keptOriginal: true };
  try {
    const cleaned = mupdfSave(mupdf, plain, MUPDF_CLEAN_OPTIONS, false);
    if (cleaned.byteLength < plain.byteLength && sameTexts(pageTexts(mupdf, cleaned), reference)) {
      return { bytes: cleaned, keptOriginal: false };
    }
  } catch (e) {
    // keep the plain save
  }
  return { bytes: plain, keptOriginal: false };
}

function mupdfSave(mupdf, bytes, options, subset) {
  const doc = mupdf.PDFDocument.openDocument(bytes, 'application/pdf');
  try {
    if (subset) {
      try { doc.subsetFonts(); } catch (e) { /* encrypted streams or unusual fonts: go on with the structural save */ }
    }
    const buf = doc.saveToBuffer(options);
    try {
      return buf.asUint8Array().slice();   // a view into WASM memory: copy it out before it is freed
    } finally {
      buf.destroy();
    }
  } finally {
    doc.destroy();
  }
}

function pageTexts(mupdf, bytes) {
  const doc = mupdf.Document.openDocument(bytes, 'application/pdf');
  try {
    const texts = [];
    const n = doc.countPages();
    for (let i = 0; i < n; i++) {
      const page = doc.loadPage(i);
      try {
        const text = page.toStructuredText();
        texts.push(text.asText());
        text.destroy();
      } finally {
        page.destroy();
      }
    }
    return texts;
  } finally {
    doc.destroy();
  }
}

const sameTexts = (a, b) => a.length === b.length && a.every((t, i) => t === b[i]);

/* ---------- helpers ---------- */

function clampDimensions(width, height, maxPx) {
  if (maxPx <= 0 || (width <= maxPx && height <= maxPx)) return [width, height];
  const scale = Math.min(maxPx / width, maxPx / height);
  return [Math.max(1, Math.round(width * scale)), Math.max(1, Math.round(height * scale))];
}

function numberOf(dict, key) {
  const v = dict.lookup(PDFName.of(key));
  return v instanceof PDFNumber ? v.asNumber() : undefined;
}

module.exports = { compressPdf, LEVEL_PRESETS, DEFAULT_LEVEL };
