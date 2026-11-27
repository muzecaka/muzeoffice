// AI background removal with U²-Net-p (Apache-2.0), run locally via ONNX Runtime Web.
// The model (~4.6 MB) and runtime (~15 MB) download on first use, then work offline.

import { makeCanvas, cloneCanvas } from './imageops.js';

const BASE = import.meta.env.BASE_URL;
const SIZE = 320;
let sessionP = null;
let ortMod = null;

async function session(onProgress) {
  if (!sessionP) {
    sessionP = (async () => {
      onProgress?.('Loading background remover (first time only)…');
      ortMod = await import('onnxruntime-web/wasm');
      const ort = ortMod.default || ortMod;
      ort.env.wasm.numThreads = Math.min(4, (self.crossOriginIsolated && navigator.hardwareConcurrency) || 1);
      const res = await fetch(`${BASE}models/u2netp.onnx`);
      if (!res.ok) throw new Error('Could not download the background remover. Check your connection and try again.');
      const model = new Uint8Array(await res.arrayBuffer());
      return ort.InferenceSession.create(model, { executionProviders: ['wasm'], graphOptimizationLevel: 'all' });
    })();
    sessionP.catch(() => { sessionP = null; });
  }
  return sessionP;
}

/** Returns an alpha mask (Uint8ClampedArray, width*height) for the main subject. */
export async function subjectMask(canvas, { onProgress } = {}) {
  const sess = await session(onProgress);
  const ort = ortMod.default || ortMod;
  onProgress?.('Finding the subject…');
  const small = makeCanvas(SIZE, SIZE);
  const sctx = small.getContext('2d');
  sctx.imageSmoothingQuality = 'high';
  sctx.drawImage(canvas, 0, 0, SIZE, SIZE);
  const px = sctx.getImageData(0, 0, SIZE, SIZE).data;
  const mean = [0.485, 0.456, 0.406], std = [0.229, 0.224, 0.225];
  const input = new Float32Array(3 * SIZE * SIZE);
  for (let i = 0; i < SIZE * SIZE; i++) {
    for (let c = 0; c < 3; c++) input[c * SIZE * SIZE + i] = (px[i * 4 + c] / 255 - mean[c]) / std[c];
  }
  const out = await sess.run({ [sess.inputNames[0]]: new ort.Tensor('float32', input, [1, 3, SIZE, SIZE]) });
  const pred = out[sess.outputNames[0]].data;
  let lo = Infinity, hi = -Infinity;
  for (const v of pred) { if (v < lo) lo = v; if (v > hi) hi = v; }
  const range = hi - lo || 1;
  // Low-res mask → canvas → upscale smoothly to the full image size.
  const m = makeCanvas(SIZE, SIZE);
  const mctx = m.getContext('2d');
  const mimg = mctx.createImageData(SIZE, SIZE);
  for (let i = 0; i < SIZE * SIZE; i++) {
    const v = (pred[i] - lo) / range;
    // Soft threshold: crisp subject, gentle edges.
    const a = Math.max(0, Math.min(1, (v - 0.15) / 0.6));
    mimg.data[i * 4 + 3] = Math.round(a * 255);
  }
  mctx.putImageData(mimg, 0, 0);
  const big = makeCanvas(canvas.width, canvas.height);
  const bctx = big.getContext('2d');
  bctx.imageSmoothingQuality = 'high';
  bctx.drawImage(m, 0, 0, big.width, big.height);
  const d = bctx.getImageData(0, 0, big.width, big.height).data;
  const alpha = new Uint8ClampedArray(big.width * big.height);
  for (let i = 0; i < alpha.length; i++) alpha[i] = d[i * 4 + 3];
  return alpha;
}

/**
 * Removes the background, returning a new canvas with transparency.
 * mode: 'auto'    – AI, then (for plain backgrounds) clear leftover background-coloured areas
 *       'photo'   – AI only
 *       'graphic' – no AI: remove the background colour everywhere (logos, icons, signatures)
 */
export async function removeBackground(canvas, { mode = 'auto', onProgress } = {}) {
  const out = cloneCanvas(canvas);
  const ctx = out.getContext('2d');
  const W = out.width, H = out.height;
  const img = ctx.getImageData(0, 0, W, H);
  const d = img.data;
  const bg = borderColor(d, W, H);

  if (mode === 'graphic') {
    if (!bg.uniform) throw new Error('This image has no plain background colour. Use Auto or Photo mode instead.');
    onProgress?.('Removing background colour…');
    const tol = 34;
    for (let i = 0; i < W * H; i++) { const a = softAlpha(dist(d, i * 4, bg), tol); if (a < d[i * 4 + 3]) d[i * 4 + 3] = a; }
    defringe(d, bg);
    ctx.putImageData(img, 0, 0);
    return out;
  }

  if (mode === 'auto' && bg.uniform) {
    // Plain background (most logos, product shots, scans): clear it from the edges inward by colour.
    // Text, thin lines and taglines stay intact (the photo AI tends to erase them).
    onProgress?.('Removing plain background…');
    const tol = 40;
    const flooded = floodFromBorder(d, W, H, bg, tol);
    // Background-coloured pockets enclosed by the subject: small ones (insides of letters) are cleared;
    // large ones are cleared only if the AI also sees them as background (e.g. keeps a white shirt).
    const pockets = enclosedPockets(d, W, H, bg, tol, flooded);
    const large = pockets.filter((p) => p.length > W * H * 0.015);
    let ai = null;
    if (large.length) ai = await subjectMask(canvas, { onProgress }).catch(() => null);
    for (const p of pockets) {
      if (p.length > W * H * 0.015) {
        if (!ai) continue;
        let s = 0; for (const i of p) s += ai[i];
        if (s / p.length >= 128) continue;
      }
      for (const i of p) d[i * 4 + 3] = Math.min(d[i * 4 + 3], softAlpha(dist(d, i * 4, bg), tol));
    }
    defringe(d, bg);
    ctx.putImageData(img, 0, 0);
    return out;
  }

  const ai = await subjectMask(canvas, { onProgress });
  for (let i = 0; i < ai.length; i++) d[i * 4 + 3] = Math.min(d[i * 4 + 3], ai[i]);
  ctx.putImageData(img, 0, 0);
  return out;
}

/** Clears background-coloured pixels reachable from the image border. Returns the visited mask. */
function floodFromBorder(d, W, H, bg, tol) {
  const N = W * H;
  const seen = new Uint8Array(N);
  const q = new Int32Array(N);
  let qh = 0, qt = 0;
  const seed = (p) => { if (!seen[p] && dist(d, p * 4, bg) <= tol) { seen[p] = 1; q[qt++] = p; } };
  for (let x = 0; x < W; x++) { seed(x); seed((H - 1) * W + x); }
  for (let y = 0; y < H; y++) { seed(y * W); seed(y * W + W - 1); }
  while (qh < qt) {
    const p = q[qh++];
    const a = softAlpha(dist(d, p * 4, bg), tol);
    if (a < d[p * 4 + 3]) d[p * 4 + 3] = a;
    const x = p % W, y = (p / W) | 0;
    if (x > 0) seed(p - 1);
    if (x < W - 1) seed(p + 1);
    if (y > 0) seed(p - W);
    if (y < H - 1) seed(p + W);
  }
  return seen;
}

/** Groups of background-coloured pixels not connected to the border (e.g. inside letters). */
function enclosedPockets(d, W, H, bg, tol, flooded) {
  const N = W * H;
  const mark = new Uint8Array(N);
  const q = new Int32Array(N);
  const out = [];
  for (let s = 0; s < N; s++) {
    if (flooded[s] || mark[s] || dist(d, s * 4, bg) > tol * 0.6) continue;
    const members = [];
    let qh = 0, qt = 0;
    mark[s] = 1; q[qt++] = s;
    while (qh < qt) {
      const p = q[qh++];
      members.push(p);
      const x = p % W, y = (p / W) | 0;
      for (const n of [x > 0 ? p - 1 : -1, x < W - 1 ? p + 1 : -1, y > 0 ? p - W : -1, y < H - 1 ? p + W : -1]) {
        if (n < 0 || mark[n] || flooded[n] || dist(d, n * 4, bg) > tol * 0.6) continue;
        mark[n] = 1; q[qt++] = n;
      }
    }
    out.push(members);
  }
  return out;
}

const dist = (d, i, c) => Math.sqrt(((d[i] - c.r) ** 2 + (d[i + 1] - c.g) ** 2 + (d[i + 2] - c.b) ** 2) / 3);
/** 0 (transparent) for colours within tol/2 of the background, fading to 255 at tol. */
const softAlpha = (dd, tol) => Math.round(255 * Math.max(0, Math.min(1, (dd - tol * 0.5) / (tol * 0.5))));

/** Average colour of the image border, and whether it is plain (low variation). */
function borderColor(d, W, H) {
  let r = 0, g = 0, b = 0, n = 0;
  const px = [];
  const step = Math.max(1, Math.floor((W + H) / 400));
  const take = (x, y) => { const i = (y * W + x) * 4; if (d[i + 3] < 200) return; px.push(i); r += d[i]; g += d[i + 1]; b += d[i + 2]; n++; };
  for (let x = 0; x < W; x += step) { take(x, 0); take(x, H - 1); }
  for (let y = 0; y < H; y += step) { take(0, y); take(W - 1, y); }
  if (!n) return { uniform: false };
  const c = { r: r / n, g: g / n, b: b / n };
  // Robust spread: share of border pixels close to the average colour.
  const close = px.filter((i) => dist(d, i, c) < 22).length / px.length;
  return { ...c, uniform: close > 0.85 };
}

/** Removes the background colour mixed into semi-transparent edge pixels (no white/black halo). */
function defringe(d, bg) {
  for (let i = 0; i < d.length; i += 4) {
    const a = d[i + 3] / 255;
    if (a <= 0.02 || a >= 0.98) continue;
    d[i] = Math.max(0, Math.min(255, (d[i] - bg.r * (1 - a)) / a));
    d[i + 1] = Math.max(0, Math.min(255, (d[i + 1] - bg.g * (1 - a)) / a));
    d[i + 2] = Math.max(0, Math.min(255, (d[i + 2] - bg.b * (1 - a)) / a));
  }
}
