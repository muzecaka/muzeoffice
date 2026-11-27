// Shared "Add signature" dialog: draw, type or upload a signature. Returns a trimmed PNG data URL.

import { h, modal, pickFiles, blobToDataURL, toast } from '../util.js';

const KEY = 'muze-signature';
const FONTS = [
  ["'Segoe Script', 'Brush Script MT', cursive", 'Script'],
  ["'Brush Script MT', 'Segoe Script', cursive", 'Brush'],
  ["'Lucida Handwriting', 'Segoe Script', cursive", 'Handwriting'],
  ["'Ink Free', 'Comic Sans MS', cursive", 'Casual'],
];

export const savedSignature = () => { try { return localStorage.getItem(KEY); } catch { return null; } };

/** Crops transparent margins (keeps a small border). Returns a PNG data URL or null if empty. */
export function trimCanvas(c) {
  const ctx = c.getContext('2d');
  const { data, width, height } = ctx.getImageData(0, 0, c.width, c.height);
  let x0 = width, y0 = height, x1 = -1, y1 = -1;
  for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) if (data[(y * width + x) * 4 + 3] > 10) { if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y; }
  if (x1 < x0 || y1 < y0) return null;
  const pad = 6;
  const out = document.createElement('canvas');
  out.width = x1 - x0 + 1 + pad * 2; out.height = y1 - y0 + 1 + pad * 2;
  out.getContext('2d').drawImage(c, x0, y0, x1 - x0 + 1, y1 - y0 + 1, pad, pad, x1 - x0 + 1, y1 - y0 + 1);
  return out.toDataURL('image/png');
}

/** Opens the dialog. Resolves with a PNG data URL, or null if cancelled. */
export async function getSignature() {
  const saved = savedSignature();
  let mode = 'draw';
  let ink = '#1e293b';
  let width = 4;
  let drawn = false;
  let uploaded = null;

  // --- draw ---
  const pad = h('canvas', { class: 'sig-pad', 'aria-label': 'Signature drawing area' });
  const clear = () => { pad.getContext('2d').clearRect(0, 0, pad.width, pad.height); drawn = false; };
  const inkBtn = (c, label) => h('button', { class: 'btn sig-ink', type: 'button', title: label, style: { color: c }, onclick: (e) => { ink = c; e.currentTarget.parentElement.querySelectorAll('.sig-ink').forEach((b) => b.classList.toggle('on', b === e.currentTarget)); } }, '●');
  const widthSel = h('select', { class: 'select', style: { width: '110px' } }, [['2', 'Thin'], ['4', 'Medium'], ['7', 'Bold']].map(([v, l]) => h('option', { value: v }, l)));
  widthSel.value = '4';
  widthSel.addEventListener('change', () => { width = +widthSel.value; });
  const drawPane = h('div', {}, pad, h('div', { class: 'row', style: { marginTop: '8px' } },
    inkBtn('#1e293b', 'Black ink'), inkBtn('#1d4ed8', 'Blue ink'), widthSel, h('span', { style: { flex: 1 } }), h('button', { class: 'btn', type: 'button', onclick: clear }, 'Clear')));
  drawPane.querySelector('.sig-ink').classList.add('on');

  // --- type ---
  const nameInput = h('input', { class: 'input', placeholder: 'Type your name', 'aria-label': 'Your name' });
  let font = FONTS[0][0];
  const preview = h('canvas', { class: 'sig-pad', style: { height: '120px' } });
  const fontRow = h('div', { class: 'row', style: { marginTop: '8px' } }, FONTS.map(([f, l]) => h('button', {
    class: `btn sig-font${f === font ? ' on' : ''}`, type: 'button', style: { fontFamily: f, fontSize: '18px' },
    onclick: (e) => { font = f; fontRow.querySelectorAll('.sig-font').forEach((b) => b.classList.toggle('on', b === e.currentTarget)); drawTyped(); },
  }, l)));
  function drawTyped() {
    const r = preview.getBoundingClientRect();
    preview.width = Math.max(300, r.width * 2); preview.height = Math.max(120, r.height * 2);
    const c = preview.getContext('2d');
    c.clearRect(0, 0, preview.width, preview.height);
    if (!nameInput.value.trim()) return;
    let size = preview.height * 0.55;
    c.fillStyle = ink;
    c.textBaseline = 'middle';
    do { c.font = `${size}px ${font}`; size -= 4; } while (c.measureText(nameInput.value).width > preview.width - 40 && size > 12);
    c.fillText(nameInput.value, 20, preview.height / 2);
  }
  nameInput.addEventListener('input', drawTyped);
  const typePane = h('div', { hidden: true }, nameInput, preview, fontRow);

  // --- upload ---
  const upPreview = h('img', { alt: '', style: { maxWidth: '100%', maxHeight: '160px', display: 'none', margin: '10px auto 0' } });
  const upPane = h('div', { hidden: true },
    h('p', {}, 'Use a photo or scan of your signature. A plain white background is removed automatically.'),
    h('button', { class: 'btn', type: 'button', onclick: async () => {
      const [f] = await pickFiles({ accept: 'image/*' });
      if (!f) return;
      uploaded = await whiteToTransparent(await blobToDataURL(f));
      upPreview.src = uploaded; upPreview.style.display = 'block';
    } }, 'Choose image…'), upPreview);

  const tabs = h('div', { class: 'sig-tabs', role: 'tablist' });
  const setMode = (m) => {
    mode = m;
    drawPane.hidden = m !== 'draw'; typePane.hidden = m !== 'type'; upPane.hidden = m !== 'upload';
    tabs.querySelectorAll('button').forEach((b) => b.classList.toggle('on', b.dataset.m === m));
    if (m === 'type') { setTimeout(() => { nameInput.focus(); drawTyped(); }); }
  };
  tabs.append(...[['draw', 'Draw'], ['type', 'Type'], ['upload', 'Upload']].map(([m, l]) => h('button', { class: `btn${m === mode ? ' on' : ''}`, type: 'button', dataset: { m }, onclick: () => setMode(m) }, l)));

  const body = h('div', {}, tabs, drawPane, typePane, upPane,
    saved ? h('div', { class: 'sig-saved' }, h('span', { class: 'muted' }, 'Saved signature:'), h('img', { src: saved, alt: 'Saved signature' }),
      h('button', { class: 'btn', type: 'button', onclick: (e) => { uploaded = saved; mode = 'saved'; e.currentTarget.closest('dialog').querySelector('.btn-primary').click(); } }, 'Use it')) : null);

  const res = await modal({
    title: 'Add signature',
    body,
    wide: true,
    actions: [{ label: 'Cancel', value: null }, { label: 'Use signature', primary: true, value: () => {
      if (mode === 'saved' || mode === 'upload') return uploaded || '';
      if (mode === 'type') { drawTyped(); return trimCanvas(preview) || ''; }
      return (drawn && trimCanvas(pad)) || '';
    } }],
    onOpen: () => {
      const r = pad.getBoundingClientRect();
      pad.width = r.width * 2; pad.height = r.height * 2;
      const c = pad.getContext('2d');
      c.lineCap = 'round'; c.lineJoin = 'round';
      let down = false, last = null;
      const pos = (e) => { const b = pad.getBoundingClientRect(); return [(e.clientX - b.left) * (pad.width / b.width), (e.clientY - b.top) * (pad.height / b.height)]; };
      pad.addEventListener('pointerdown', (e) => { down = true; pad.setPointerCapture(e.pointerId); last = pos(e); c.beginPath(); c.fillStyle = ink; c.arc(last[0], last[1], width / 1.5, 0, 7); c.fill(); drawn = true; });
      pad.addEventListener('pointermove', (e) => {
        if (!down) return;
        const p = pos(e);
        c.strokeStyle = ink; c.lineWidth = width * 2;
        c.beginPath(); c.moveTo(last[0], last[1]); c.lineTo(p[0], p[1]); c.stroke();
        last = p; drawn = true;
      });
      const up = () => { down = false; };
      pad.addEventListener('pointerup', up);
      pad.addEventListener('pointercancel', up);
    },
  });
  if (res === null) return null; // cancelled
  if (!res) { toast('Draw, type or upload a signature first', 'error'); return null; }
  try { localStorage.setItem(KEY, res); } catch { /* ignore */ }
  return res;
}

/** Makes near-white pixels transparent (for photographed/scanned signatures). */
async function whiteToTransparent(src) {
  const img = await new Promise((resolve, reject) => { const i = new Image(); i.onload = () => resolve(i); i.onerror = reject; i.src = src; });
  const k = Math.min(1, 1200 / Math.max(img.naturalWidth, img.naturalHeight));
  const c = document.createElement('canvas');
  c.width = Math.round(img.naturalWidth * k); c.height = Math.round(img.naturalHeight * k);
  const ctx = c.getContext('2d');
  ctx.drawImage(img, 0, 0, c.width, c.height);
  const d = ctx.getImageData(0, 0, c.width, c.height);
  for (let i = 0; i < d.data.length; i += 4) {
    const l = (d.data[i] + d.data[i + 1] + d.data[i + 2]) / 3;
    if (l > 200) d.data[i + 3] = Math.round(Math.max(0, (235 - l) / 35) * 255);
  }
  ctx.putImageData(d, 0, 0);
  return trimCanvas(c) || src;
}
