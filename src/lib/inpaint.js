// Fills a marked region (logo, watermark, object) from the surrounding pixels.
// Multi-scale "onion peel" fill: the region is filled at low resolution from its border
// inwards, then refined at each finer level, and finished with grain matched to the
// surroundings so the patch does not look flat. Works best on plain, gradient or
// softly textured backgrounds.

import { cloneCanvas } from './imageops.js';

/** mask: Uint8Array (w*h), 1 = fill. Returns a new canvas. */
export function inpaint(src, mask) {
  const W = src.width, H = src.height;
  // Bounding box of the mask (+ margin) — only this area is processed.
  let x0 = W, y0 = H, x1 = -1, y1 = -1;
  for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) if (mask[y * W + x]) { if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y; }
  if (x1 < 0) return cloneCanvas(src);
  const margin = Math.max(12, Math.round(Math.max(x1 - x0, y1 - y0) * 0.35));
  x0 = Math.max(0, x0 - margin); y0 = Math.max(0, y0 - margin);
  x1 = Math.min(W - 1, x1 + margin); y1 = Math.min(H - 1, y1 + margin);
  const bw = x1 - x0 + 1, bh = y1 - y0 + 1;

  const out = cloneCanvas(src);
  const ctx = out.getContext('2d');
  const img = ctx.getImageData(x0, y0, bw, bh);
  // Region as float RGB + mask (dilated by 2px to swallow anti-aliased logo edges).
  const n = bw * bh;
  const rgb = new Float32Array(n * 3);
  const m = new Uint8Array(n);
  for (let i = 0; i < n; i++) { rgb[i * 3] = img.data[i * 4]; rgb[i * 3 + 1] = img.data[i * 4 + 1]; rgb[i * 3 + 2] = img.data[i * 4 + 2]; }
  for (let y = 0; y < bh; y++) for (let x = 0; x < bw; x++) if (mask[(y + y0) * W + (x + x0)]) m[y * bw + x] = 1;
  dilate(m, bw, bh, 2);

  const filled = fillPyramid(rgb, m, bw, bh);
  addGrain(filled, m, bw, bh);
  for (let i = 0; i < n; i++) {
    if (!m[i]) continue;
    img.data[i * 4] = filled[i * 3]; img.data[i * 4 + 1] = filled[i * 3 + 1]; img.data[i * 4 + 2] = filled[i * 3 + 2];
    if (img.data[i * 4 + 3] < 255) img.data[i * 4 + 3] = 255;
  }
  ctx.putImageData(img, x0, y0);
  return out;
}

function dilate(m, w, h, r) {
  for (let k = 0; k < r; k++) {
    const copy = m.slice();
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
      if (copy[y * w + x]) continue;
      if ((x > 0 && copy[y * w + x - 1]) || (x < w - 1 && copy[y * w + x + 1]) || (y > 0 && copy[(y - 1) * w + x]) || (y < h - 1 && copy[(y + 1) * w + x])) m[y * w + x] = 1;
    }
  }
}

/** Fills masked pixels layer by layer from the border inward (weighted neighbour average). */
function onionPeel(rgb, m, w, h) {
  const known = new Uint8Array(w * h);
  let left = 0;
  for (let i = 0; i < w * h; i++) { known[i] = m[i] ? 0 : 1; if (m[i]) left++; }
  const N = [[-1, 0, 1], [1, 0, 1], [0, -1, 1], [0, 1, 1], [-1, -1, 0.7], [1, -1, 0.7], [-1, 1, 0.7], [1, 1, 0.7]];
  let guard = 0;
  while (left > 0 && guard++ < w + h) {
    const layer = [];
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
      const i = y * w + x;
      if (known[i]) continue;
      let r = 0, g = 0, b = 0, ws = 0;
      for (const [dx, dy, wt] of N) {
        const nx = x + dx, ny = y + dy;
        if (nx < 0 || ny < 0 || nx >= w || ny >= h) continue;
        const j = ny * w + nx;
        if (!known[j]) continue;
        r += rgb[j * 3] * wt; g += rgb[j * 3 + 1] * wt; b += rgb[j * 3 + 2] * wt; ws += wt;
      }
      if (ws) layer.push(i, r / ws, g / ws, b / ws);
    }
    if (!layer.length) break;
    for (let k = 0; k < layer.length; k += 4) { const i = layer[k]; rgb[i * 3] = layer[k + 1]; rgb[i * 3 + 1] = layer[k + 2]; rgb[i * 3 + 2] = layer[k + 3]; known[i] = 1; left--; }
  }
}

/** Jacobi smoothing of masked pixels toward their neighbours (keeps known pixels fixed). */
function relax(rgb, m, w, h, iters) {
  for (let it = 0; it < iters; it++) {
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
      const i = y * w + x;
      if (!m[i]) continue;
      let r = 0, g = 0, b = 0, c = 0;
      if (x > 0) { const j = i - 1; r += rgb[j * 3]; g += rgb[j * 3 + 1]; b += rgb[j * 3 + 2]; c++; }
      if (x < w - 1) { const j = i + 1; r += rgb[j * 3]; g += rgb[j * 3 + 1]; b += rgb[j * 3 + 2]; c++; }
      if (y > 0) { const j = i - w; r += rgb[j * 3]; g += rgb[j * 3 + 1]; b += rgb[j * 3 + 2]; c++; }
      if (y < h - 1) { const j = i + w; r += rgb[j * 3]; g += rgb[j * 3 + 1]; b += rgb[j * 3 + 2]; c++; }
      rgb[i * 3] = r / c; rgb[i * 3 + 1] = g / c; rgb[i * 3 + 2] = b / c;
    }
  }
}

function fillPyramid(rgb, m, w, h) {
  // Count masked pixels; fill directly when small, otherwise solve at half size first.
  let count = 0;
  for (let i = 0; i < w * h; i++) count += m[i];
  if (count < 1600 || w < 24 || h < 24) {
    const out = rgb.slice();
    onionPeel(out, m, w, h);
    relax(out, m, w, h, 30);
    return out;
  }
  const hw = Math.ceil(w / 2), hh = Math.ceil(h / 2);
  const small = new Float32Array(hw * hh * 3);
  const sm = new Uint8Array(hw * hh);
  for (let y = 0; y < hh; y++) for (let x = 0; x < hw; x++) {
    let r = 0, g = 0, b = 0, c = 0, masked = 0;
    for (let dy = 0; dy < 2; dy++) for (let dx = 0; dx < 2; dx++) {
      const sx = Math.min(w - 1, x * 2 + dx), sy = Math.min(h - 1, y * 2 + dy);
      const i = sy * w + sx;
      if (m[i]) { masked = 1; continue; }
      r += rgb[i * 3]; g += rgb[i * 3 + 1]; b += rgb[i * 3 + 2]; c++;
    }
    const j = y * hw + x;
    sm[j] = masked || !c ? 1 : 0;
    if (c) { small[j * 3] = r / c; small[j * 3 + 1] = g / c; small[j * 3 + 2] = b / c; }
  }
  const coarse = fillPyramid(small, sm, hw, hh);
  const out = rgb.slice();
  // Upsample the coarse fill as the starting guess (bilinear), then refine.
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
    const i = y * w + x;
    if (!m[i]) continue;
    const fx = Math.min(hw - 1, Math.max(0, (x - 0.5) / 2)), fy = Math.min(hh - 1, Math.max(0, (y - 0.5) / 2));
    const xa = Math.floor(fx), ya = Math.floor(fy), xb = Math.min(hw - 1, xa + 1), yb = Math.min(hh - 1, ya + 1);
    const tx = fx - xa, ty = fy - ya;
    for (let c = 0; c < 3; c++) {
      const a = coarse[(ya * hw + xa) * 3 + c] * (1 - tx) + coarse[(ya * hw + xb) * 3 + c] * tx;
      const bb = coarse[(yb * hw + xa) * 3 + c] * (1 - tx) + coarse[(yb * hw + xb) * 3 + c] * tx;
      out[i * 3 + c] = a * (1 - ty) + bb * ty;
    }
  }
  relax(out, m, w, h, 12);
  return out;
}

/** Adds noise matching the texture of the surrounding ring so fills don't look plastic. */
function addGrain(rgb, m, w, h) {
  // Estimate local noise from known pixels next to the mask (difference to neighbour average).
  let sum = 0, cnt = 0;
  for (let y = 1; y < h - 1; y++) for (let x = 1; x < w - 1; x++) {
    const i = y * w + x;
    if (m[i]) continue;
    if (!(m[i - 1] || m[i + 1] || m[i - w] || m[i + w] || m[i - 2] || m[i + 2])) continue;
    if (m[i - 1] || m[i + 1] || m[i - w] || m[i + w]) continue;
    for (let c = 0; c < 3; c++) {
      const d = rgb[i * 3 + c] - (rgb[(i - 1) * 3 + c] + rgb[(i + 1) * 3 + c] + rgb[(i - w) * 3 + c] + rgb[(i + w) * 3 + c]) / 4;
      sum += d * d; cnt++;
    }
  }
  const sd = cnt ? Math.min(18, Math.sqrt(sum / cnt)) : 0;
  if (sd < 0.6) return;
  let seed = 1234567;
  const rand = () => { seed = (seed * 1103515245 + 12345) & 0x7fffffff; return seed / 0x7fffffff; };
  for (let i = 0; i < w * h; i++) {
    if (!m[i]) continue;
    const g = (rand() + rand() + rand() - 1.5) * sd * 1.1;
    for (let c = 0; c < 3; c++) rgb[i * 3 + c] = Math.max(0, Math.min(255, rgb[i * 3 + c] + g));
  }
}
