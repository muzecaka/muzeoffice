// Image editor: crop, rotate, flip, resize, adjustments & filters, draw/text,
// AI background removal, colour removal, touch-up brushes, export to PNG/JPG/WebP/PDF.

import { h, extOf, readAs, toast, busy, modal, sanitizeFileName, clamp } from '../util.js';
import { icon } from '../icons.js';
import { editorFrame, tbBtn, tbRow, tbField, tbColor, tbSelect } from './chrome.js';
import {
  fileToCanvas, canvasToBlob, cloneCanvas, makeCanvas, resizeCanvas, rotateCanvas, flipCanvas, cropCanvas,
  applyAdjust, filterString, DEFAULT_ADJUST, PRESETS, removeColor, fillBackground, FORMAT_MIME,
} from '../lib/imageops.js';

const FORMATS = { png: 'png', jpg: 'jpg', jpeg: 'jpg', webp: 'webp' };

export const create = () => { throw new Error('Open an image to edit it'); };

export async function importFile(file) {
  const canvas = await fileToCanvas(file); // validates the image
  const format = FORMATS[extOf(file.name)] || (file.type === 'image/jpeg' ? 'jpg' : file.type === 'image/webp' ? 'webp' : 'png');
  // Keep the original bytes until the first edit (no quality loss for untouched images).
  const keep = ['png', 'jpg', 'webp'].includes(extOf(file.name) === 'jpeg' ? 'jpg' : extOf(file.name));
  return { image: keep ? new Blob([await readAs(file)], { type: file.type || FORMAT_MIME[format] }) : await canvasToBlob(canvas, 'png'), format, w: canvas.width, h: canvas.height };
}

async function exportAs(blobOrCanvas, name, ext, quality = 0.92) {
  const canvas = blobOrCanvas instanceof HTMLCanvasElement ? blobOrCanvas : await fileToCanvas(blobOrCanvas);
  const base = sanitizeFileName(name);
  if (['png', 'jpg', 'webp'].includes(ext)) return { blob: await canvasToBlob(canvas, ext, quality), name: `${base}.${ext}` };
  const { convertFiles } = await import('../convert/index.js');
  const png = await canvasToBlob(canvas, 'png');
  const [res] = await convertFiles([new File([png], `${base}.png`, { type: 'image/png' })], ext);
  return { blob: res.blob, name: `${base}.${ext}` };
}

export async function download(record) {
  const fmt = record.data.format || 'png';
  // Untouched originals are returned as-is.
  if (!record.data.edited && record.data.image?.type === FORMAT_MIME[fmt]) return { blob: record.data.image, name: `${sanitizeFileName(record.name)}.${fmt}` };
  return exportAs(record.data.image, record.name, fmt);
}

export async function mount(root, record, app) {
  const data = record.data;
  let cur = await fileToCanvas(data.image);
  let restoreSource = null; // the image before background removal (for the Restore brush)
  const undoStack = [], redoStack = [];
  let zoom = 1, fitMode = true;
  let tool = 'pan';
  let adjust = { ...DEFAULT_ADJUST };
  let pendingSig = null;
  let color = '#e11d48', brush = 12, tolerance = 32, contiguous = true, quality = 0.9, markSize = 28;

  // ---- layout ----
  const holder = h('div', { class: 'img-holder' });
  const stage = h('div', { class: 'img-stage checker' }, holder);
  const statusBar = h('div', { class: 'img-status' });
  const frame = editorFrame(root, record, app, {
    nativeExt: () => data.format || 'png',
    getData: async () => ({ ...data, image: data.edited ? await canvasToBlob(cur, 'png') : data.image, w: cur.width, h: cur.height }),
    exports: [
      { label: 'PNG (keeps transparency)', ext: 'png', run: () => exportAs(cur, record.name, 'png') },
      { label: 'JPG', ext: 'jpg', run: () => exportAs(cur, record.name, 'jpg', quality) },
      { label: 'WebP', ext: 'webp', run: () => exportAs(cur, record.name, 'webp', quality) },
      '-',
      { label: 'PDF', ext: 'pdf', run: () => exportAs(cur, record.name, 'pdf') },
      { label: 'Word document', ext: 'docx', run: () => exportAs(cur, record.name, 'docx') },
      { label: 'PowerPoint', ext: 'pptx', run: () => exportAs(cur, record.name, 'pptx') },
    ],
  });
  frame.body.classList.add('img-body');
  frame.body.append(stage, statusBar);

  // ---- rendering ----
  let display = null;
  const overlay = h('div', { class: 'img-overlay' });
  // Retouch mask (areas marked for logo / object removal), shown in translucent red.
  let maskCanvas = makeCanvas(cur.width, cur.height);
  maskCanvas.className = 'img-mask';
  const resetMask = () => { maskCanvas = makeCanvas(cur.width, cur.height); maskCanvas.className = 'img-mask'; };
  const maskEmpty = () => { const d = maskCanvas.getContext('2d').getImageData(0, 0, maskCanvas.width, maskCanvas.height).data; for (let i = 3; i < d.length; i += 4) if (d[i]) return false; return true; };
  function render() {
    display = cur;
    display.classList.add('img-canvas');
    holder.replaceChildren(display, maskCanvas, overlay);
    applyZoom();
    previewAdjust();
    syncStatus();
  }
  function fitZoom() {
    const aw = stage.clientWidth - 48, ah = stage.clientHeight - 48;
    return clamp(Math.min(aw / cur.width, ah / cur.height, 1), 0.02, 1);
  }
  function applyZoom() {
    if (fitMode) zoom = fitZoom();
    const w = Math.round(cur.width * zoom), hh = Math.round(cur.height * zoom);
    holder.style.width = `${w}px`;
    holder.style.height = `${hh}px`;
    display.style.width = `${w}px`;
    display.style.height = `${hh}px`;
    maskCanvas.style.width = `${w}px`;
    maskCanvas.style.height = `${hh}px`;
    if (tool === 'crop') drawCrop();
    syncStatus();
  }
  function setZoom(z) { fitMode = z === 'fit'; if (!fitMode) zoom = clamp(z, 0.02, 8); applyZoom(); }
  const previewAdjust = () => { if (display) display.style.filter = tool === 'adjust' || JSON.stringify(adjust) !== JSON.stringify(DEFAULT_ADJUST) ? filterString(adjust) : 'none'; };

  // ---- history ----
  function commit(next, { keepRestore = false } = {}) {
    undoStack.push(cur);
    if (undoStack.length > 20) undoStack.shift();
    redoStack.length = 0;
    if (!keepRestore && restoreSource && (restoreSource.width !== next.width || restoreSource.height !== next.height)) restoreSource = null;
    if (next.width !== cur.width || next.height !== cur.height) { cur = next; resetMask(); } else cur = next;
    data.edited = true;
    render();
    frame.changed();
  }
  const undo = () => { if (!undoStack.length) return; redoStack.push(cur); cur = undoStack.pop(); data.edited = true; render(); frame.changed(); };
  const redo = () => { if (!redoStack.length) return; undoStack.push(cur); cur = redoStack.pop(); render(); frame.changed(); };

  // ---- coordinates ----
  const toImg = (e) => { const r = display.getBoundingClientRect(); return [(e.clientX - r.left) / zoom, (e.clientY - r.top) / zoom]; };

  // ---- tools ----
  const toolBtns = {};
  function setTool(t) {
    if (tool === 'crop' && t !== 'crop') overlay.replaceChildren();
    tool = t;
    stage.dataset.tool = t;
    for (const [k, list] of Object.entries(toolBtns)) for (const b of list) b.classList.toggle('on', k === t);
    if (t === 'crop') startCrop();
    if ((t === 'restore') && !restoreSource) toast('Restore brings back areas removed by "Remove background". Remove a background first.');
    syncStatus();
  }
  const toolBtn = (key, ic, title, opts) => { const b = tbBtn(ic, title, () => setTool(tool === key && key !== 'pan' ? 'pan' : key), opts); (toolBtns[key] ||= []).push(b); return b; };

  // Pan by dragging (default tool)
  stage.addEventListener('pointerdown', (e) => {
    if (tool !== 'pan' || e.button !== 0) return;
    const sx = e.clientX, sy = e.clientY, sl = stage.scrollLeft, st = stage.scrollTop;
    stage.classList.add('panning');
    const move = (ev) => { stage.scrollLeft = sl - (ev.clientX - sx); stage.scrollTop = st - (ev.clientY - sy); };
    const up = () => { stage.classList.remove('panning'); window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', up); };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', up);
  });

  // Brushes: pen, eraser (to transparent), restore (from before background removal)
  // Logo / object remover: mark with a brush or a box
  holder.addEventListener('pointerdown', (e) => {
    if (!['mark', 'markbox'].includes(tool) || e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    const mctx = maskCanvas.getContext('2d');
    mctx.fillStyle = mctx.strokeStyle = '#ef4444';
    const [sx, sy] = toImg(e);
    holder.setPointerCapture?.(e.pointerId);
    let move, before;
    if (tool === 'mark') {
      mctx.lineCap = mctx.lineJoin = 'round';
      mctx.lineWidth = markSize / zoom;
      let last = [sx, sy];
      const seg = ([x, y]) => { mctx.beginPath(); mctx.moveTo(last[0], last[1]); mctx.lineTo(x + 0.01, y); mctx.stroke(); last = [x, y]; };
      seg([sx, sy]);
      move = (ev) => seg(toImg(ev));
    } else {
      before = mctx.getImageData(0, 0, maskCanvas.width, maskCanvas.height);
      move = (ev) => {
        const [x, y] = toImg(ev);
        mctx.putImageData(before, 0, 0);
        mctx.fillRect(Math.min(sx, x), Math.min(sy, y), Math.abs(x - sx), Math.abs(y - sy));
      };
    }
    const up = () => { holder.removeEventListener('pointermove', move); holder.removeEventListener('pointerup', up); syncStatus(); };
    holder.addEventListener('pointermove', move);
    holder.addEventListener('pointerup', up);
  });

  async function removeMarked() {
    if (maskEmpty()) { toast('First paint over the logo (or drag a box around it), then press Remove'); if (!['mark', 'markbox'].includes(tool)) setTool('mark'); return; }
    const b = busy('Removing marked area…');
    try {
      await new Promise((r) => setTimeout(r, 30));
      const { inpaint } = await import('../lib/inpaint.js');
      const d = maskCanvas.getContext('2d').getImageData(0, 0, maskCanvas.width, maskCanvas.height).data;
      const mask = new Uint8Array(maskCanvas.width * maskCanvas.height);
      for (let i = 0; i < mask.length; i++) mask[i] = d[i * 4 + 3] > 20 ? 1 : 0;
      const out = inpaint(cur, mask);
      resetMask();
      commit(out, { keepRestore: true });
      toast('Removed. If traces remain, mark them and press Remove again.', 'success', 4000);
    } catch (err) {
      console.error(err);
      toast(`Could not remove: ${err.message}`, 'error');
    } finally { b.close(); }
  }
  const clearMarks = () => { resetMask(); render(); };

  holder.addEventListener('pointerdown', (e) => {
    if (!['pen', 'eraser', 'restore', 'text', 'pickcolor', 'sign'].includes(tool) || e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    const [x, y] = toImg(e);
    if (tool === 'text') { placeText(x, y); return; }
    if (tool === 'sign') {
      if (!pendingSig) return;
      const out = cloneCanvas(cur);
      const sw = Math.max(40, Math.round(cur.width * 0.28)), sh = Math.round(sw * (pendingSig.height / pendingSig.width));
      out.getContext('2d').drawImage(pendingSig, Math.round(x - sw / 2), Math.round(y - sh / 2), sw, sh);
      pendingSig = null;
      setTool('pan');
      commit(out, { keepRestore: true });
      toast('Signature added (Ctrl+Z to undo)', 'success');
      return;
    }
    if (tool === 'pickcolor') { commit(removeColor(cur, x, y, tolerance, contiguous), { keepRestore: true }); return; }
    if (tool === 'restore' && !restoreSource) return;
    const work = cloneCanvas(cur);
    const ctx = work.getContext('2d');
    const size = brush / zoom;
    ctx.lineCap = ctx.lineJoin = 'round';
    ctx.lineWidth = size;
    let last = [x, y];
    const stroke = ([px, py]) => {
      if (tool === 'restore') {
        ctx.save();
        ctx.beginPath();
        const steps = Math.max(1, Math.ceil(Math.hypot(px - last[0], py - last[1]) / (size / 4)));
        for (let i = 0; i <= steps; i++) { const t = i / steps; ctx.moveTo(last[0] + (px - last[0]) * t + size / 2, last[1] + (py - last[1]) * t); ctx.arc(last[0] + (px - last[0]) * t, last[1] + (py - last[1]) * t, size / 2, 0, Math.PI * 2); }
        ctx.clip();
        ctx.clearRect(0, 0, work.width, work.height);
        ctx.drawImage(restoreSource, 0, 0);
        ctx.restore();
      } else {
        ctx.globalCompositeOperation = tool === 'eraser' ? 'destination-out' : 'source-over';
        ctx.strokeStyle = color;
        ctx.beginPath();
        ctx.moveTo(last[0], last[1]);
        ctx.lineTo(px + 0.01, py);
        ctx.stroke();
      }
      last = [px, py];
      // live preview
      const dctx = display.getContext('2d');
      dctx.clearRect(0, 0, display.width, display.height);
      dctx.drawImage(work, 0, 0);
    };
    // Draw on a temporary copy shown in place of the image until the stroke ends.
    display = makeCanvas(cur.width, cur.height);
    display.classList.add('img-canvas');
    display.getContext('2d').drawImage(cur, 0, 0);
    holder.replaceChildren(display, maskCanvas, overlay);
    applyZoom();
    stroke([x, y]);
    holder.setPointerCapture?.(e.pointerId);
    const move = (ev) => stroke(toImg(ev));
    const up = () => {
      holder.removeEventListener('pointermove', move);
      holder.removeEventListener('pointerup', up);
      commit(work, { keepRestore: true });
    };
    holder.addEventListener('pointermove', move);
    holder.addEventListener('pointerup', up);
  });

  async function placeText(x, y) {
    const text = h('textarea', { class: 'input', style: { height: '90px', padding: '8px' } });
    const size = h('input', { class: 'input', type: 'number', value: String(Math.round(Math.max(16, cur.width / 20))), min: '6', max: '1000' });
    const bold = h('input', { type: 'checkbox', checked: true });
    const ok = await modal({
      title: 'Add text',
      body: h('div', {}, h('label', { class: 'field' }, h('span', {}, 'Text'), text), h('div', { class: 'row' }, h('label', { class: 'field', style: { flex: 1 } }, h('span', {}, 'Size (px)'), size), h('label', { class: 'row' }, bold, 'Bold'))),
      actions: [{ label: 'Cancel', value: false }, { label: 'Add', primary: true, value: true }],
      onOpen: () => text.focus(),
    });
    if (!ok || !text.value.trim()) return;
    const out = cloneCanvas(cur);
    const ctx = out.getContext('2d');
    const px = Math.max(6, +size.value || 32);
    ctx.font = `${bold.checked ? '700 ' : ''}${px}px 'Segoe UI', Arial, sans-serif`;
    ctx.fillStyle = color;
    ctx.textBaseline = 'top';
    text.value.split('\n').forEach((line, i) => ctx.fillText(line, x, y + i * px * 1.25));
    commit(out, { keepRestore: true });
  }

  // ---- crop ----
  let crop = null; // { x, y, w, h } in image px
  let cropAspect = 0; // 0 = free
  function startCrop() {
    const m = 0.08;
    crop = { x: cur.width * m, y: cur.height * m, w: cur.width * (1 - 2 * m), h: cur.height * (1 - 2 * m) };
    if (cropAspect) fitAspect();
    drawCrop();
    toast('Drag the box or its corners, then press Apply crop (or Enter)', 'info', 3500);
  }
  function fitAspect() {
    if (!cropAspect) return;
    let { x, y, w, h: hh } = crop;
    if (w / hh > cropAspect) { const nw = hh * cropAspect; x += (w - nw) / 2; w = nw; } else { const nh = w / cropAspect; y += (hh - nh) / 2; hh = nh; }
    crop = { x, y, w, h: hh };
  }
  function drawCrop() {
    if (!crop) return;
    const z = zoom;
    const box = h('div', { class: 'crop-box', style: { left: `${crop.x * z}px`, top: `${crop.y * z}px`, width: `${crop.w * z}px`, height: `${crop.h * z}px` } },
      ...['nw', 'ne', 'sw', 'se'].map((p) => h('div', { class: `handle ${p}`, dataset: { pos: p } })),
      h('div', { class: 'crop-size' }, `${Math.round(crop.w)} × ${Math.round(crop.h)}`));
    overlay.replaceChildren(box);
    box.addEventListener('pointerdown', (e) => {
      e.preventDefault(); e.stopPropagation();
      const pos = e.target.dataset.pos;
      const [sx, sy] = toImg(e);
      const start = { ...crop };
      const move = (ev) => {
        const [mx, my] = toImg(ev);
        const dx = mx - sx, dy = my - sy;
        let { x, y, w, h: hh } = start;
        if (!pos) { x = clamp(x + dx, 0, cur.width - w); y = clamp(y + dy, 0, cur.height - hh); }
        else {
          if (pos.includes('e')) w = clamp(start.w + dx, 10, cur.width - x);
          if (pos.includes('s')) hh = clamp(start.h + dy, 10, cur.height - y);
          if (pos.includes('w')) { const nx = clamp(start.x + dx, 0, start.x + start.w - 10); w = start.w + (start.x - nx); x = nx; }
          if (pos.includes('n')) { const ny = clamp(start.y + dy, 0, start.y + start.h - 10); hh = start.h + (start.y - ny); y = ny; }
          if (cropAspect) { if (pos.includes('n') || pos.includes('s')) w = hh * cropAspect; else hh = w / cropAspect; if (x + w > cur.width) { w = cur.width - x; hh = w / cropAspect; } if (y + hh > cur.height) { hh = cur.height - y; w = hh * cropAspect; } }
        }
        crop = { x, y, w, h: hh };
        drawCrop();
      };
      const up = () => { window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', up); };
      window.addEventListener('pointermove', move);
      window.addEventListener('pointerup', up);
    });
  }
  function applyCrop() {
    if (tool !== 'crop' || !crop) { setTool('crop'); return; }
    commit(cropCanvas(cur, crop.x, crop.y, crop.w, crop.h));
    crop = null;
    setTool('pan');
  }

  // ---- resize ----
  async function resizeDialog() {
    const w = h('input', { class: 'input', type: 'number', value: String(cur.width), min: '1', max: '20000' });
    const hh = h('input', { class: 'input', type: 'number', value: String(cur.height), min: '1', max: '20000' });
    const keep = h('input', { type: 'checkbox', checked: true });
    const ratio = cur.width / cur.height;
    w.addEventListener('input', () => { if (keep.checked) hh.value = String(Math.max(1, Math.round(+w.value / ratio))); });
    hh.addEventListener('input', () => { if (keep.checked) w.value = String(Math.max(1, Math.round(+hh.value * ratio))); });
    const pct = (p) => h('button', { class: 'btn', type: 'button', onclick: () => { w.value = String(Math.round(cur.width * p / 100)); hh.value = String(Math.round(cur.height * p / 100)); } }, `${p}%`);
    const ok = await modal({
      title: 'Resize image',
      body: h('div', {}, h('p', {}, `Current size: ${cur.width} × ${cur.height} px`),
        h('div', { class: 'row' }, h('label', { class: 'field', style: { flex: 1 } }, h('span', {}, 'Width (px)'), w), h('label', { class: 'field', style: { flex: 1 } }, h('span', {}, 'Height (px)'), hh)),
        h('label', { class: 'row', style: { marginBottom: '10px' } }, keep, 'Keep proportions'),
        h('div', { class: 'row' }, pct(25), pct(50), pct(75), pct(150), pct(200))),
      actions: [{ label: 'Cancel', value: false }, { label: 'Resize', primary: true, value: true }],
    });
    if (!ok) return;
    const nw = clamp(+w.value || cur.width, 1, 20000), nh = clamp(+hh.value || cur.height, 1, 20000);
    if (nw * nh > 100e6) { toast('That size is too large', 'error'); return; }
    commit(resizeCanvas(cur, nw, nh));
  }

  // ---- background ----
  async function aiRemove() {
    const b = busy('Removing background…');
    try {
      const { removeBackground } = await import('../lib/bgremove.js');
      const before = cur;
      const out = await removeBackground(cur, { mode: bgMode, onProgress: b.update });
      commit(out);
      restoreSource = before;
      toast('Background removed. Use Erase or Restore brushes to touch up the edges.', 'success', 5000);
      if (data.format === 'jpg') { data.format = 'png'; syncStatus(); toast('Will save as PNG to keep transparency', 'info', 3000); }
    } catch (err) {
      console.error(err);
      toast(err.message || 'Background removal failed', 'error', 6000);
    } finally { b.close(); }
  }

  // ---- adjustments ----
  const sliders = {};
  function slider(key, label, min, max, step = 1) {
    const input = h('input', { type: 'range', min: String(min), max: String(max), step: String(step), value: String(adjust[key]), class: 'img-range', 'aria-label': label });
    input.addEventListener('input', () => { adjust[key] = +input.value; previewAdjust(); });
    sliders[key] = input;
    return tbField(label, input);
  }
  function resetAdjust() { adjust = { ...DEFAULT_ADJUST }; for (const [k, s] of Object.entries(sliders)) s.value = String(adjust[k]); previewAdjust(); }
  function applyAdjustments() {
    if (JSON.stringify(adjust) === JSON.stringify(DEFAULT_ADJUST)) { toast('Move a slider first'); return; }
    const out = applyAdjust(cur, adjust);
    resetAdjust();
    commit(out, { keepRestore: false });
  }
  const presetBtn = (name) => tbBtn(null, `${name} filter`, () => commit(applyAdjust(cur, { ...DEFAULT_ADJUST, ...PRESETS[name] })), { text: name });

  // ---- download helpers ----
  const quick = (ext) => () => frame.runExport({ label: ext.toUpperCase(), ext, run: () => exportAs(cur, record.name, ext, quality) });
  const qualitySel = tbSelect(['100', '95', '90', '80', '70', '60', '50'].map((v) => ({ value: v, label: `${v}%` })), 'Quality (JPG/WebP)', (v) => { quality = +v / 100; }, '90');

  // ---- ribbon ----
  const colorPick = tbColor('A', 'Color', color, (v) => { color = v; });
  const brushSel = tbSelect(['4', '8', '12', '20', '32', '48', '80'].map((v) => ({ value: v, label: `${v}px` })), 'Brush size', (v) => { brush = +v; }, '12');
  const brushSel2 = tbSelect(['8', '12', '20', '32', '48', '80', '120'].map((v) => ({ value: v, label: `${v}px` })), 'Brush size', (v) => { brush = +v; }, '20');
  const tolSel = tbSelect(['10', '20', '32', '45', '60', '80'].map((v) => ({ value: v, label: v })), 'Tolerance', (v) => { tolerance = +v; }, '32');
  const contChk = h('input', { type: 'checkbox', checked: true, 'aria-label': 'Only connected area' });
  contChk.addEventListener('change', () => { contiguous = contChk.checked; });
  const aspectSel = tbSelect([{ value: '0', label: 'Free' }, { value: '1', label: '1:1 Square' }, { value: '1.3333', label: '4:3' }, { value: '1.7778', label: '16:9' }, { value: '1.5', label: '3:2' }, { value: '0.8', label: '4:5' }, { value: '0.5625', label: '9:16 Story' }], 'Crop ratio', (v) => { cropAspect = +v; if (tool === 'crop' && crop) { fitAspect(); drawCrop(); } }, '0');
  const markSel = tbSelect(['10', '18', '28', '40', '60', '90', '140'].map((v) => ({ value: v, label: `${v}px` })), 'Mark brush size', (v) => { markSize = +v; }, '28');
  let bgMode = (() => { try { return localStorage.getItem('muze-bg-mode') || 'auto'; } catch { return 'auto'; } })();
  const modeSel = tbSelect([{ value: 'auto', label: 'Auto (recommended)' }, { value: 'graphic', label: 'Logo / graphic' }, { value: 'photo', label: 'Photo (AI only)' }], 'Background removal mode', (v) => { bgMode = v; try { localStorage.setItem('muze-bg-mode', v); } catch { /* ignore */ } }, bgMode);
  const bgColor = tbColor(icon('palette', 16), 'Background color', '#ffffff', () => {});

  const ribbonApi = frame.ribbon([
    { name: 'Home', groups: [
      [tbBtn('undo', 'Undo (Ctrl+Z)', undo), tbBtn('redo', 'Redo (Ctrl+Y)', redo)],
      [toolBtn('pan', 'hand', 'Pan: drag to move around'), tbBtn('fit', 'Fit to window', () => setZoom('fit'))],
      [toolBtn('crop', 'scissors', 'Crop', { big: true }), tbField('Ratio', aspectSel)],
      [tbBtn('check', 'Apply crop (Enter)', applyCrop), tbBtn('x', 'Cancel crop (Esc)', () => setTool('pan'))],
      [tbBtn('rotateL', 'Rotate left', () => commit(rotateCanvas(cur, -90))), tbBtn('rotate', 'Rotate right', () => commit(rotateCanvas(cur, 90)))],
      [tbBtn('alignC', 'Flip horizontal', () => commit(flipCanvas(cur, true), { keepRestore: false })), tbBtn('alignJ', 'Flip vertical', () => commit(flipCanvas(cur, false)))],
      [tbBtn('fit', 'Resize image', resizeDialog, { big: true, text: 'Resize' })],
      [tbBtn('sparkle', 'Remove background (AI)', aiRemove, { big: true, text: 'Remove BG' }), tbBtn('eraser', 'Remove logo or object', () => { retouchTab(); setTool('mark'); toast('Paint over the logo (or use Box), then press Remove', 'info', 4000); }, { big: true, text: 'Remove Logo' })],
    ] },
    { name: 'Adjust', groups: [
      [slider('brightness', 'Brightness', 0, 200), slider('contrast', 'Contrast', 0, 200)],
      [slider('saturate', 'Saturation', 0, 300), slider('hue', 'Hue', -180, 180)],
      [slider('blur', 'Blur', 0, 20, 0.5), tbRow(tbBtn('check', 'Apply adjustments', applyAdjustments, { text: 'Apply' }), tbBtn('x', 'Reset sliders', resetAdjust, { text: 'Reset' }))],
      [presetBtn('Grayscale'), presetBtn('Sepia')],
      [presetBtn('Vintage'), presetBtn('Warm')],
      [presetBtn('Cool'), presetBtn('Vivid')],
      [presetBtn('Invert')],
    ] },
    { name: 'Retouch', groups: [
      [toolBtn('mark', 'pen', 'Mark with brush: paint over the logo or object', { big: true, text: 'Mark (Brush)' }), toolBtn('markbox', 'square', 'Mark with box: drag around the logo', { big: true, text: 'Mark (Box)' })],
      [tbField('Brush', markSel)],
      [tbBtn('sparkle', 'Remove marked area', removeMarked, { big: true, text: 'Remove' }), tbBtn('x', 'Clear marks', clearMarks, { big: true, text: 'Clear Marks' })],
    ] },
    { name: 'Draw', groups: [
      [toolBtn('pen', 'pen', 'Pen'), toolBtn('eraser', 'eraser', 'Eraser: makes pixels transparent')],
      [tbRow(colorPick), tbField('Size', brushSel)],
      [toolBtn('text', 'text', 'Text: click where it should go', { big: true, text: 'Add Text' })],
      [tbBtn('sign', 'Signature: draw, type or upload, then click to place', async () => {
        const { getSignature } = await import('../lib/signature.js');
        const sig = await getSignature();
        if (!sig) return;
        pendingSig = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = sig; });
        setTool('sign');
        toast('Click on the image where the signature should go', 'info', 4000);
      }, { big: true, text: 'Signature' })],
    ] },
    { name: 'Background', groups: [
      [tbBtn('sparkle', 'Remove background (AI)', aiRemove, { big: true, text: 'Remove Background' })],
      [tbField('Mode', modeSel)],
      [toolBtn('pickcolor', 'cursor', 'Remove color: click a plain background', { big: true, text: 'Remove Color' })],
      [tbField('Tolerance', tolSel), h('label', { class: 'tb-field' }, contChk, h('span', { class: 'tb-caption' }, 'Connected area only'))],
      [toolBtn('eraser', 'eraser', 'Erase brush: remove leftover background'), toolBtn('restore', 'refresh', 'Restore brush: bring back removed parts')],
      [tbField('Brush', brushSel2)],
      [tbRow(bgColor, tbBtn('check', 'Fill transparent areas with the color', () => commit(fillBackground(cur, bgColor.querySelector('input').value), { keepRestore: true }), { text: 'Fill background' }))],
    ] },
    { name: 'Export', groups: [
      [tbBtn('image', 'Download PNG (transparent)', quick('png'), { big: true, text: 'PNG' }), tbBtn('image', 'Download JPG', quick('jpg'), { big: true, text: 'JPG' }), tbBtn('image', 'Download WebP', quick('webp'), { big: true, text: 'WebP' })],
      [tbField('Quality', qualitySel)],
      [tbBtn('pdf', 'Save as PDF', quick('pdf'), { big: true, text: 'PDF' }), tbBtn('doc', 'Word document', quick('docx'), { big: true, text: 'Word' }), tbBtn('slides', 'PowerPoint', quick('pptx'), { big: true, text: 'PowerPoint' })],
    ] },
    { name: 'View', groups: [
      [tbBtn('zoomIn', 'Zoom in', () => setZoom(zoom * 1.25)), tbBtn('zoomOut', 'Zoom out', () => setZoom(zoom / 1.25))],
      [tbBtn('fit', 'Fit to window', () => setZoom('fit'), { big: true, text: 'Fit' }), tbBtn('pageSingle', 'Actual size', () => setZoom(1), { big: true, text: '100%' })],
      [tbBtn('table', 'Transparency checkerboard', () => { stage.classList.toggle('checker'); }, { big: true, text: 'Checkerboard' })],
    ] },
  ]);

  function retouchTab() { ribbonApi.show('Retouch'); }

  // ---- status bar ----
  const sbb = (ic, title, fn) => { const b = h('button', { class: 'sb-btn', title, 'aria-label': title, html: icon(ic, 16) }); b.addEventListener('click', fn); return b; };
  const info = h('span', { class: 'ds-stats' });
  const zoomSlider = h('input', { type: 'range', min: '5', max: '400', step: '5', value: '100', class: 'sb-zoom', 'aria-label': 'Zoom' });
  const zoomPct = h('button', { class: 'sb-pct', title: 'Fit to window' }, '100%');
  zoomSlider.addEventListener('input', () => setZoom(+zoomSlider.value / 100));
  zoomPct.addEventListener('click', () => setZoom('fit'));
  const sbFit = sbb('fit', 'Fit to window', () => setZoom('fit'));
  statusBar.append(info, h('span', { class: 'sb-spacer' }), sbb('hand', 'Pan', () => setTool('pan')), h('span', { class: 'sb-sep' }), sbFit, sbb('zoomOut', 'Zoom out', () => setZoom(zoom / 1.25)), zoomSlider, sbb('zoomIn', 'Zoom in', () => setZoom(zoom * 1.25)), zoomPct);
  const HINT = { pan: '', crop: 'Crop: drag the box, Enter to apply', pen: 'Pen: draw on the image', eraser: 'Eraser: drag to make areas transparent', restore: 'Restore: drag to bring back removed areas', text: 'Text: click where it should go', pickcolor: 'Remove color: click the background', sign: 'Click where the signature should go', mark: 'Paint over the logo, then press Remove', markbox: 'Drag a box around the logo, then press Remove' };
  function syncStatus() {
    info.textContent = `${cur.width} × ${cur.height} px · ${(data.format || 'png').toUpperCase()}${HINT[tool] ? ` · ${HINT[tool]}` : ''}`;
    zoomSlider.value = String(Math.round(zoom * 100));
    zoomPct.textContent = fitMode ? `Fit ${Math.round(zoom * 100)}%` : `${Math.round(zoom * 100)}%`;
    sbFit.classList.toggle('on', fitMode);
  }

  // ---- keyboard ----
  const onKey = (e) => {
    if (!root.isConnected || root.hidden || document.querySelector('dialog[open]')) return;
    if (e.target.closest?.('input, textarea, select, [contenteditable="true"]')) return;
    const mod = e.ctrlKey || e.metaKey;
    if (mod && e.key.toLowerCase() === 'z') { e.preventDefault(); e.shiftKey ? redo() : undo(); }
    else if (mod && e.key.toLowerCase() === 'y') { e.preventDefault(); redo(); }
    else if (mod && e.key.toLowerCase() === 's') { e.preventDefault(); frame.save(); }
    else if (e.key === 'Enter' && tool === 'crop') { e.preventDefault(); applyCrop(); }
    else if (e.key === 'Escape') setTool('pan');
  };
  document.addEventListener('keydown', onKey);
  stage.addEventListener('wheel', (e) => { if (!(e.ctrlKey || e.metaKey)) return; e.preventDefault(); setZoom(zoom * (e.deltaY < 0 ? 1.1 : 1 / 1.1)); }, { passive: false });
  const ro = new ResizeObserver(() => { if (fitMode && !root.hidden) applyZoom(); });
  ro.observe(stage);

  setTool('pan');
  render();
  requestAnimationFrame(() => setZoom('fit'));
  if (data.autoRemoveBg) { delete data.autoRemoveBg; setTimeout(aiRemove, 300); }
  if (data.startRetouch) { delete data.startRetouch; retouchTab(); setTool('mark'); toast('Paint over the logo (or use Mark (Box)), then press Remove', 'info', 5000); }

  return {
    flush: frame.flush,
    destroy() { ro.disconnect(); document.removeEventListener('keydown', onKey); frame.destroy(); },
  };
}
