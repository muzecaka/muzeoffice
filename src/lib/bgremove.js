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

/** Removes the background, returning a new canvas with transparency. */
export async function removeBackground(canvas, opts) {
  const alpha = await subjectMask(canvas, opts);
  const out = cloneCanvas(canvas);
  const ctx = out.getContext('2d');
  const img = ctx.getImageData(0, 0, out.width, out.height);
  for (let i = 0; i < alpha.length; i++) img.data[i * 4 + 3] = Math.min(img.data[i * 4 + 3], alpha[i]);
  ctx.putImageData(img, 0, 0);
  return out;
}
