// Canvas-based image operations shared by the image editor and the converter.

export function makeCanvas(w, h) {
  const c = document.createElement('canvas');
  c.width = Math.max(1, Math.round(w));
  c.height = Math.max(1, Math.round(h));
  return c;
}

export function cloneCanvas(src) {
  const c = makeCanvas(src.width, src.height);
  c.getContext('2d').drawImage(src, 0, 0);
  return c;
}

/** Decodes an image File/Blob into a canvas (first frame for animated images). */
export async function fileToCanvas(file) {
  let bmp;
  try {
    bmp = await createImageBitmap(file, { imageOrientation: 'from-image' });
  } catch {
    const url = URL.createObjectURL(file);
    try {
      bmp = await new Promise((resolve, reject) => { const i = new Image(); i.onload = () => resolve(i); i.onerror = () => reject(new Error('This image format is not supported by your browser')); i.src = url; });
    } finally { setTimeout(() => URL.revokeObjectURL(url), 1000); }
  }
  const c = makeCanvas(bmp.width || bmp.naturalWidth, bmp.height || bmp.naturalHeight);
  c.getContext('2d').drawImage(bmp, 0, 0);
  bmp.close?.();
  return c;
}

export const FORMAT_MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', webp: 'image/webp' };

/** Encodes a canvas. JPEG has no transparency, so it is flattened onto white. */
export function canvasToBlob(canvas, format = 'png', quality = 0.92) {
  let src = canvas;
  if (format === 'jpg' || format === 'jpeg') {
    src = makeCanvas(canvas.width, canvas.height);
    const ctx = src.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, src.width, src.height);
    ctx.drawImage(canvas, 0, 0);
  }
  return new Promise((resolve, reject) => src.toBlob((b) => (b ? resolve(b) : reject(new Error('Could not encode image'))), FORMAT_MIME[format] || 'image/png', quality));
}

/** High-quality resize (halves repeatedly for large reductions to avoid aliasing). */
export function resizeCanvas(src, w, h) {
  w = Math.max(1, Math.round(w)); h = Math.max(1, Math.round(h));
  let cur = src;
  while (cur.width / 2 >= w && cur.height / 2 >= h) {
    const half = makeCanvas(cur.width / 2, cur.height / 2);
    const ctx = half.getContext('2d');
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(cur, 0, 0, half.width, half.height);
    cur = half;
  }
  const out = makeCanvas(w, h);
  const ctx = out.getContext('2d');
  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(cur, 0, 0, w, h);
  return out;
}

/** Target size for a resize request: { mode: 'percent'|'max'|'exact', pct, w, h, keep }. */
export function targetSize(w, h, r) {
  if (!r || r.mode === 'none') return { w, h };
  if (r.mode === 'percent') return { w: w * (r.pct / 100), h: h * (r.pct / 100) };
  if (r.mode === 'max') { const k = Math.min(1, (r.w || Infinity) / w, (r.h || Infinity) / h); return { w: w * k, h: h * k }; }
  if (r.mode === 'exact') {
    if (r.keep !== false) {
      if (r.w && !r.h) return { w: r.w, h: h * (r.w / w) };
      if (r.h && !r.w) return { w: w * (r.h / h), h: r.h };
    }
    return { w: r.w || w, h: r.h || h };
  }
  return { w, h };
}

export function rotateCanvas(src, deg) {
  const turn = ((deg % 360) + 360) % 360;
  const out = turn % 180 ? makeCanvas(src.height, src.width) : makeCanvas(src.width, src.height);
  const ctx = out.getContext('2d');
  ctx.translate(out.width / 2, out.height / 2);
  ctx.rotate((turn * Math.PI) / 180);
  ctx.drawImage(src, -src.width / 2, -src.height / 2);
  return out;
}

export function flipCanvas(src, horizontal = true) {
  const out = makeCanvas(src.width, src.height);
  const ctx = out.getContext('2d');
  if (horizontal) { ctx.translate(out.width, 0); ctx.scale(-1, 1); } else { ctx.translate(0, out.height); ctx.scale(1, -1); }
  ctx.drawImage(src, 0, 0);
  return out;
}

export function cropCanvas(src, x, y, w, h) {
  x = Math.max(0, Math.round(x)); y = Math.max(0, Math.round(y));
  w = Math.min(src.width - x, Math.round(w)); h = Math.min(src.height - y, Math.round(h));
  const out = makeCanvas(w, h);
  out.getContext('2d').drawImage(src, x, y, w, h, 0, 0, w, h);
  return out;
}

// ---------- adjustments ----------

export const DEFAULT_ADJUST = { brightness: 100, contrast: 100, saturate: 100, hue: 0, blur: 0, grayscale: 0, sepia: 0, invert: 0 };

export function filterString(a) {
  const parts = [];
  if (a.brightness !== 100) parts.push(`brightness(${a.brightness}%)`);
  if (a.contrast !== 100) parts.push(`contrast(${a.contrast}%)`);
  if (a.saturate !== 100) parts.push(`saturate(${a.saturate}%)`);
  if (a.hue) parts.push(`hue-rotate(${a.hue}deg)`);
  if (a.grayscale) parts.push(`grayscale(${a.grayscale}%)`);
  if (a.sepia) parts.push(`sepia(${a.sepia}%)`);
  if (a.invert) parts.push(`invert(${a.invert}%)`);
  if (a.blur) parts.push(`blur(${a.blur}px)`);
  return parts.join(' ') || 'none';
}

const canvasFilterSupported = (() => {
  try { const c = document.createElement('canvas').getContext('2d'); c.filter = 'blur(2px)'; return c.filter === 'blur(2px)'; } catch { return false; }
})();

/** Bakes adjustments into pixels (uses canvas filters, with a pixel fallback for older Safari). */
export function applyAdjust(src, a) {
  const out = makeCanvas(src.width, src.height);
  const ctx = out.getContext('2d');
  if (canvasFilterSupported) {
    ctx.filter = filterString(a);
    ctx.drawImage(src, 0, 0);
    return out;
  }
  ctx.drawImage(src, 0, 0);
  const img = ctx.getImageData(0, 0, out.width, out.height);
  const d = img.data;
  const b = a.brightness / 100, c = a.contrast / 100, s = a.saturate / 100;
  for (let i = 0; i < d.length; i += 4) {
    let r = d[i] * b, g = d[i + 1] * b, bl = d[i + 2] * b;
    r = (r - 128) * c + 128; g = (g - 128) * c + 128; bl = (bl - 128) * c + 128;
    const l = 0.2126 * r + 0.7152 * g + 0.0722 * bl;
    r = l + (r - l) * s; g = l + (g - l) * s; bl = l + (bl - l) * s;
    if (a.grayscale) { const k = a.grayscale / 100; r += (l - r) * k; g += (l - g) * k; bl += (l - bl) * k; }
    if (a.sepia) {
      const k = a.sepia / 100;
      const sr = 0.393 * r + 0.769 * g + 0.189 * bl, sg = 0.349 * r + 0.686 * g + 0.168 * bl, sb = 0.272 * r + 0.534 * g + 0.131 * bl;
      r += (sr - r) * k; g += (sg - g) * k; bl += (sb - bl) * k;
    }
    if (a.invert) { const k = a.invert / 100; r += (255 - 2 * r) * k; g += (255 - 2 * g) * k; bl += (255 - 2 * bl) * k; }
    d[i] = r; d[i + 1] = g; d[i + 2] = bl;
  }
  ctx.putImageData(img, 0, 0);
  return out;
}

export const PRESETS = {
  Grayscale: { grayscale: 100 },
  Sepia: { sepia: 90 },
  Vintage: { sepia: 45, contrast: 110, saturate: 80, brightness: 105 },
  Warm: { sepia: 25, saturate: 125, brightness: 104 },
  Cool: { hue: 190, saturate: 90, sepia: 15 },
  Vivid: { saturate: 160, contrast: 115 },
  Invert: { invert: 100 },
};

// ---------- background ----------

/** Makes pixels similar to (x, y)'s colour transparent; contiguous = flood fill from the point. */
export function removeColor(src, x, y, tolerance = 32, contiguous = true) {
  const out = cloneCanvas(src);
  const ctx = out.getContext('2d');
  const W = out.width, H = out.height;
  const img = ctx.getImageData(0, 0, W, H);
  const d = img.data;
  x = Math.max(0, Math.min(W - 1, Math.round(x))); y = Math.max(0, Math.min(H - 1, Math.round(y)));
  const i0 = (y * W + x) * 4;
  const R = d[i0], G = d[i0 + 1], B = d[i0 + 2];
  const tol2 = tolerance * tolerance * 3;
  const dist = (i) => { const dr = d[i] - R, dg = d[i + 1] - G, db = d[i + 2] - B; return dr * dr + dg * dg + db * db; };
  const soft = (i) => { const k = Math.sqrt(dist(i) / tol2); d[i + 3] = Math.min(d[i + 3], Math.round(255 * Math.max(0, (k - 0.7) / 0.3))); };
  if (!contiguous) {
    for (let i = 0; i < d.length; i += 4) if (d[i + 3] && dist(i) <= tol2) soft(i);
  } else {
    const seen = new Uint8Array(W * H);
    const stack = [y * W + x];
    seen[y * W + x] = 1;
    while (stack.length) {
      const p = stack.pop();
      const i = p * 4;
      if (dist(i) > tol2) continue;
      soft(i);
      const px = p % W, py = (p / W) | 0;
      if (px > 0 && !seen[p - 1]) { seen[p - 1] = 1; stack.push(p - 1); }
      if (px < W - 1 && !seen[p + 1]) { seen[p + 1] = 1; stack.push(p + 1); }
      if (py > 0 && !seen[p - W]) { seen[p - W] = 1; stack.push(p - W); }
      if (py < H - 1 && !seen[p + W]) { seen[p + W] = 1; stack.push(p + W); }
    }
  }
  ctx.putImageData(img, 0, 0);
  return out;
}

/** Puts a solid colour (or another canvas) behind the image's transparent areas. */
export function fillBackground(src, color) {
  const out = makeCanvas(src.width, src.height);
  const ctx = out.getContext('2d');
  ctx.fillStyle = color;
  ctx.fillRect(0, 0, out.width, out.height);
  ctx.drawImage(src, 0, 0);
  return out;
}

export function hasTransparency(canvas) {
  const d = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height).data;
  for (let i = 3; i < d.length; i += 4 * 7) if (d[i] < 250) return true;
  return false;
}
