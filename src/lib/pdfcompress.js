// PDF compressor: shrinks images inside the PDF (downscale + JPEG re-encode) and repacks
// the file structure. Text and vector graphics are untouched, so they stay sharp and
// selectable. "max" instead turns every page into a compressed image (best for scans).

export const LEVELS = {
  light: { label: 'Light', desc: 'Best quality. Re-encodes large pictures gently.', maxDim: 2400, quality: 0.85 },
  recommended: { label: 'Recommended', desc: 'Good quality, much smaller. Pictures scaled to screen/print size.', maxDim: 1600, quality: 0.72 },
  strong: { label: 'Strong', desc: 'Smallest while keeping text selectable. Pictures look softer.', maxDim: 1100, quality: 0.6 },
  max: { label: 'Maximum (scans)', desc: 'Every page becomes a compressed picture. Text can no longer be selected or searched.', dpi: 110, quality: 0.6 },
};

async function inflate(u8) {
  const stream = new Blob([u8]).stream().pipeThrough(new DecompressionStream('deflate'));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

/** Reverses PNG row filters (PDF Predictor >= 10). */
function unPredict(data, cols, colors) {
  const bpp = colors, rowLen = cols * colors;
  const rows = Math.floor(data.length / (rowLen + 1));
  const out = new Uint8Array(rows * rowLen);
  for (let r = 0; r < rows; r++) {
    const f = data[r * (rowLen + 1)];
    const src = r * (rowLen + 1) + 1, dst = r * rowLen, prev = dst - rowLen;
    for (let i = 0; i < rowLen; i++) {
      const x = data[src + i];
      const a = i >= bpp ? out[dst + i - bpp] : 0;
      const b = r > 0 ? out[prev + i] : 0;
      const c = r > 0 && i >= bpp ? out[prev + i - bpp] : 0;
      let v;
      if (f === 1) v = x + a;
      else if (f === 2) v = x + b;
      else if (f === 3) v = x + ((a + b) >> 1);
      else if (f === 4) { const p = a + b - c, pa = Math.abs(p - a), pb = Math.abs(p - b), pc = Math.abs(p - c); v = x + (pa <= pb && pa <= pc ? a : pb <= pc ? b : c); }
      else v = x;
      out[dst + i] = v & 255;
    }
  }
  return out;
}

const toBytes = (blob) => blob.arrayBuffer().then((b) => new Uint8Array(b));
const jpeg = (canvas, q) => new Promise((res, rej) => canvas.toBlob((b) => (b ? res(b) : rej(new Error('encode failed'))), 'image/jpeg', q));

/** Returns { bytes, before, after, changed } — `bytes` is the original if no saving was possible. */
export async function compressPdf(input, levelKey = 'recommended', onProgress) {
  const level = LEVELS[levelKey] || LEVELS.recommended;
  const before = input.byteLength;
  const out = level.dpi ? await flatten(input, level, onProgress) : await recompressImages(input, level, onProgress);
  if (!out || out.byteLength >= before * 0.98) return { bytes: input, before, after: before, changed: false };
  return { bytes: out, before, after: out.byteLength, changed: true };
}

async function recompressImages(input, level, onProgress) {
  const { PDFDocument, PDFName, PDFRawStream, PDFArray } = await import('pdf-lib');
  const doc = await PDFDocument.load(input, { ignoreEncryption: true, updateMetadata: false });
  const ctx = doc.context;
  const N = (n) => PDFName.of(n);
  const images = ctx.enumerateIndirectObjects().filter(([, o]) => o instanceof PDFRawStream && o.dict.lookup(N('Subtype')) === N('Image'));
  let done = 0;
  for (const [ref, obj] of images) {
    onProgress?.(`Compressing images… ${++done} of ${images.length}`);
    try {
      const d = obj.dict;
      if (d.lookup(N('ImageMask'))?.asBoolean?.() || d.lookup(N('Decode'))) continue;
      const w = d.lookup(N('Width'))?.asNumber?.(), h = d.lookup(N('Height'))?.asNumber?.();
      if (!w || !h || w * h < 160 * 160) continue;
      const f = d.lookup(N('Filter'));
      const filters = f instanceof PDFArray ? f.asArray().map(String) : f ? [String(f)] : [];
      if (filters.length !== 1) continue;
      // Colour space → number of components (skip CMYK, Indexed, Lab, etc.)
      const cs = d.lookup(N('ColorSpace'));
      let comps = 0;
      if (String(cs) === '/DeviceRGB') comps = 3;
      else if (String(cs) === '/DeviceGray') comps = 1;
      else if (cs instanceof PDFArray && String(cs.get(0)) === '/ICCBased') { const n = cs.lookup(1)?.dict?.lookup(N('N'))?.asNumber?.(); if (n === 1 || n === 3) comps = n; }
      if (!comps) continue;
      let canvas;
      if (filters[0] === '/DCTDecode') {
        const bmp = await createImageBitmap(new Blob([obj.contents], { type: 'image/jpeg' }));
        canvas = document.createElement('canvas');
        canvas.width = bmp.width; canvas.height = bmp.height;
        canvas.getContext('2d').drawImage(bmp, 0, 0);
        bmp.close?.();
      } else if (filters[0] === '/FlateDecode') {
        if (d.lookup(N('BitsPerComponent'))?.asNumber?.() !== 8) continue;
        let raw = await inflate(obj.contents);
        const parms = d.lookup(N('DecodeParms'));
        const pred = parms?.lookup?.(N('Predictor'))?.asNumber?.() || 1;
        if (pred >= 10) raw = unPredict(raw, w, comps);
        else if (pred !== 1) continue;
        if (raw.length < w * h * comps) continue;
        canvas = document.createElement('canvas');
        canvas.width = w; canvas.height = h;
        const c2 = canvas.getContext('2d');
        const id = c2.createImageData(w, h);
        for (let i = 0, j = 0; i < w * h; i++, j += comps) {
          const k = i * 4;
          if (comps === 3) { id.data[k] = raw[j]; id.data[k + 1] = raw[j + 1]; id.data[k + 2] = raw[j + 2]; } else { id.data[k] = id.data[k + 1] = id.data[k + 2] = raw[j]; }
          id.data[k + 3] = 255;
        }
        c2.putImageData(id, 0, 0);
      } else continue;
      // Downscale oversized images, then re-encode as JPEG.
      const k = Math.min(1, level.maxDim / Math.max(canvas.width, canvas.height));
      let src = canvas;
      if (k < 1) {
        src = document.createElement('canvas');
        src.width = Math.max(1, Math.round(canvas.width * k)); src.height = Math.max(1, Math.round(canvas.height * k));
        const g = src.getContext('2d'); g.imageSmoothingQuality = 'high'; g.drawImage(canvas, 0, 0, src.width, src.height);
      }
      const bytes = await toBytes(await jpeg(src, level.quality));
      if (bytes.length >= obj.contents.length * 0.9) continue;
      const nd = ctx.obj({ Type: 'XObject', Subtype: 'Image', Width: src.width, Height: src.height, ColorSpace: 'DeviceRGB', BitsPerComponent: 8, Filter: 'DCTDecode', Length: bytes.length });
      const smask = d.get(N('SMask'));
      if (smask) nd.set(N('SMask'), smask);
      ctx.assign(ref, PDFRawStream.of(nd, bytes));
      canvas.width = canvas.height = 0;
    } catch (err) {
      console.warn('Skipped an image', err);
    }
  }
  onProgress?.('Repacking the PDF…');
  return doc.save({ useObjectStreams: true });
}

async function flatten(input, level, onProgress) {
  const { loadPdf, renderPage } = await import('./pdfjs.js');
  const { PDFDocument } = await import('pdf-lib');
  const src = await loadPdf(input);
  const out = await PDFDocument.create();
  for (let p = 1; p <= src.numPages; p++) {
    onProgress?.(`Compressing page ${p} of ${src.numPages}…`);
    const page = await src.getPage(p);
    const vp = page.getViewport({ scale: 1 });
    const canvas = await renderPage(page, level.dpi / 72);
    const img = await out.embedJpg(await toBytes(await jpeg(canvas, level.quality)));
    const pg = out.addPage([vp.width, vp.height]);
    pg.drawImage(img, { x: 0, y: 0, width: vp.width, height: vp.height });
    canvas.width = canvas.height = 0;
    page.cleanup();
  }
  await src.destroy();
  return out.save({ useObjectStreams: true });
}

export const fmtSize = (n) => (n >= 1048576 ? `${(n / 1048576).toFixed(n >= 10485760 ? 0 : 1)} MB` : `${Math.max(1, Math.round(n / 1024))} KB`);
