// PDF editor: view, annotate (text, highlight, white-out, shapes, ink), edit existing text,
// sign, add images, fill forms, rotate / delete / reorder / insert pages, merge, extract, convert.

import { h, uid, readAs, pickFiles, blobToDataURL, loadImage, dataURLToBytes, dropdown, modal, toast, busy, sanitizeFileName, clamp, debounce, promptText, downloadBlob, confirmBox } from '../util.js';
import { icon } from '../icons.js';
import { editorFrame, tbBtn, tbSep, tbSelect, tbColor, tbRow, tbField, nightModeBtn } from './chrome.js';

export const create = () => { throw new Error('Open a PDF to edit it'); };

export async function importFile(file) {
  const bytes = new Uint8Array(await readAs(file));
  if (String.fromCharCode(...bytes.slice(0, 5)) !== '%PDF-' && !new TextDecoder().decode(bytes.slice(0, 1024)).includes('%PDF-')) throw new Error('This file is not a valid PDF');
  return { bytes, pages: null };
}

// ---------- geometry ----------
const dispSize = (p) => (p.rotTotal % 180 === 0 ? { w: p.w0, h: p.h0 } : { w: p.h0, h: p.w0 });

/** Maps a displayed point (top-left origin, points) to unrotated PDF user space. */
function mapPoint(X, Y, R, W0, H0, ox = 0, oy = 0) {
  let x, y;
  switch (R) {
    case 90: x = Y; y = X; break;
    case 180: x = W0 - X; y = Y; break;
    case 270: x = W0 - Y; y = H0 - X; break;
    default: x = X; y = H0 - Y;
  }
  return { x: x + ox, y: y + oy };
}

/** Rotates annotation coordinates when a page is rotated by `delta` (90 = clockwise). */
function rotateAnnots(annots, delta, dw, dh) {
  const steps = ((delta % 360) + 360) % 360 / 90;
  for (let s = 0; s < steps; s++) {
    for (const a of annots) {
      if (a.type === 'ink') a.points = a.points.map(([x, y]) => [dh - y, x]);
      else if (a.type === 'text') { const nx = dh - a.y - a.size * 1.2; a.y = a.x; a.x = Math.max(0, nx); }
      else { const nx = dh - (a.y + a.h); const ny = a.x; a.x = nx; a.y = ny; [a.w, a.h] = [a.h, a.w]; }
    }
    [dw, dh] = [dh, dw];
  }
}

const WIN_ANSI = /[^\x20-\x7e\xa0-\xff€‚ƒ„…†‡ˆ‰Š‹ŒŽ‘’“”•–—˜™š›œžŸ]/g;
const pdfSafe = (s) => String(s).replace(/[‐-‒]/g, '-').replace(WIN_ANSI, '?');

function hexRgb(hex, rgb) {
  const n = parseInt((hex || '#000000').slice(1), 16);
  return rgb(((n >> 16) & 255) / 255, ((n >> 8) & 255) / 255, (n & 255) / 255);
}

/** Builds the final PDF bytes from the base document + page model + annotations. */
export async function buildPdf(data) {
  const { PDFDocument, StandardFonts, rgb, degrees } = await import('pdf-lib');
  const src = await PDFDocument.load(data.bytes, { ignoreEncryption: true });
  const pages = data.pages || src.getPages().map((_, i) => ({ src: i, rot: 0, annots: [] }));
  const srcPages = src.getPages();
  const hasRedact = (p) => (p.annots || []).some((a) => a.redact);
  const identity = pages.length === srcPages.length && pages.every((p, i) => p.src === i) && !pages.some(hasRedact);
  // Pages with redactions are flattened to an image so the covered content is truly removed.
  const raster = new Map();
  if (pages.some(hasRedact)) {
    const { loadPdf, renderPage } = await import('../lib/pdfjs.js');
    const doc = await loadPdf(data.bytes);
    for (const p of pages.filter(hasRedact)) {
      let canvas;
      const baseRot = p.src >= 0 ? srcPages[p.src].getRotation().angle : 0;
      const R = (((baseRot + (p.rot || 0)) % 360) + 360) % 360;
      const crop = p.src >= 0 ? srcPages[p.src].getCropBox() : { width: p.w0, height: p.h0 };
      const dw = R % 180 ? crop.height : crop.width, dh = R % 180 ? crop.width : crop.height;
      if (p.src >= 0) canvas = await renderPage(await doc.getPage(p.src + 1), 2, p.rot || 0);
      else { canvas = document.createElement('canvas'); canvas.width = dw * 2; canvas.height = dh * 2; const c = canvas.getContext('2d'); c.fillStyle = '#fff'; c.fillRect(0, 0, canvas.width, canvas.height); }
      const k = canvas.width / dw;
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = '#000';
      for (const a of p.annots) if (a.redact) ctx.fillRect(a.x * k, a.y * k, a.w * k, a.h * k);
      raster.set(p, { jpg: canvas.toDataURL('image/jpeg', 0.92), dw, dh });
      canvas.width = canvas.height = 0;
    }
    await doc.destroy();
  }
  let out, outPages;
  if (identity) {
    out = src;
    outPages = srcPages;
  } else {
    try { const form = src.getForm(); if (form.getFields().length) form.flatten(); } catch { /* no form */ }
    out = await PDFDocument.create();
    const realIdx = pages.filter((p) => p.src >= 0 && !raster.has(p)).map((p) => p.src);
    const copied = realIdx.length ? await out.copyPages(src, realIdx) : [];
    let k = 0;
    outPages = pages.map((p) => (raster.has(p) ? out.addPage([raster.get(p).dw, raster.get(p).dh]) : p.src >= 0 ? out.addPage(copied[k++]) : out.addPage([p.w0, p.h0])));
  }
  const fonts = {};
  const font = async (name) => (fonts[name] ||= await out.embedFont(name));
  const imgCache = new Map();
  for (let i = 0; i < pages.length; i++) {
    const p = pages[i];
    const page = outPages[i];
    const flat = raster.get(p);
    const baseRot = p.src >= 0 && !flat ? srcPages[p.src].getRotation().angle : 0;
    const R = flat ? 0 : (((baseRot + (p.rot || 0)) % 360) + 360) % 360;
    if (p.rot && !flat) page.setRotation(degrees(R));
    if (flat) page.drawImage(await out.embedJpg(dataURLToBytes(flat.jpg)), { x: 0, y: 0, width: flat.dw, height: flat.dh });
    const box = page.getCropBox();
    const W0 = box.width, H0 = box.height;
    const M = (X, Y) => mapPoint(X, Y, R, W0, H0, box.x, box.y);
    for (const a of p.annots || []) {
      if (a.type === 'rect') {
        const o = M(a.x, a.y + a.h);
        page.drawRectangle({
          x: o.x, y: o.y, width: a.w, height: a.h, rotate: degrees(R),
          color: a.fill ? hexRgb(a.fill, rgb) : undefined, opacity: a.opacity ?? 1,
          borderColor: a.stroke ? hexRgb(a.stroke, rgb) : undefined, borderWidth: a.stroke ? a.width || 2 : 0, borderOpacity: 1,
        });
      } else if (a.type === 'text') {
        const fname = a.font === 'Times' ? (a.bold ? StandardFonts.TimesRomanBold : StandardFonts.TimesRoman) : a.font === 'Courier' ? (a.bold ? StandardFonts.CourierBold : StandardFonts.Courier) : (a.bold ? StandardFonts.HelveticaBold : StandardFonts.Helvetica);
        const f = await font(fname);
        const lines = pdfSafe(a.text).split('\n');
        lines.forEach((line, li) => {
          const o = M(a.x, a.y + a.size * (0.94 + li * 1.2));
          page.drawText(line, { x: o.x, y: o.y, size: a.size, font: f, color: hexRgb(a.color, rgb), rotate: degrees(R) });
        });
      } else if (a.type === 'ink') {
        const pts = a.points.map(([x, y]) => M(x, y));
        for (let j = 1; j < pts.length; j++) page.drawLine({ start: pts[j - 1], end: pts[j], thickness: a.width || 2, color: hexRgb(a.color, rgb), opacity: a.opacity ?? 1, lineCap: 1 });
        if (pts.length === 1) page.drawCircle({ x: pts[0].x, y: pts[0].y, size: (a.width || 2) / 2, color: hexRgb(a.color, rgb) });
      } else if (a.type === 'image') {
        let img = imgCache.get(a.src);
        if (!img) {
          const bytes = dataURLToBytes(a.src);
          img = /^data:image\/png/i.test(a.src) ? await out.embedPng(bytes) : await out.embedJpg(bytes);
          imgCache.set(a.src, img);
        }
        const o = M(a.x, a.y + a.h);
        page.drawImage(img, { x: o.x, y: o.y, width: a.w, height: a.h, rotate: degrees(R) });
      }
    }
  }
  return out.save();
}

export async function download(record) {
  return { blob: new Blob([await buildPdf(record.data)], { type: 'application/pdf' }), name: `${sanitizeFileName(record.name)}.pdf` };
}

// ---------- editor ----------

export async function mount(root, record, app) {
  const data = record.data;
  const { loadPdf, renderPage } = await import('../lib/pdfjs.js');
  let pdf;
  let password;
  async function openPdf() {
    try {
      pdf = await loadPdf(data.bytes, password);
    } catch (err) {
      if (err?.name === 'PasswordException') {
        password = await promptText('Password required', 'This PDF is protected. Enter its password', '');
        if (password == null) throw new Error('A password is needed to open this PDF');
        return openPdf();
      }
      throw err;
    }
  }
  await openPdf();

  async function pageInfo(p) {
    if (p.src < 0) return { w0: p.w0, h0: p.h0, base: 0 };
    const pg = await pdf.getPage(p.src + 1);
    const vp = pg.getViewport({ scale: 1, rotation: 0 });
    const [x0, y0, x1, y1] = pg.view;
    return { w0: Math.abs(x1 - x0) || vp.width, h0: Math.abs(y1 - y0) || vp.height, base: pg.rotate || 0 };
  }
  if (!data.pages) data.pages = Array.from({ length: pdf.numPages }, (_, i) => ({ id: uid(), src: i, rot: 0, annots: [] }));
  for (const p of data.pages) {
    p.id ||= uid();
    const inf = await pageInfo(p);
    p.w0 = inf.w0; p.h0 = inf.h0; p.base = inf.base;
  }
  const rotTotal = (p) => (((p.base || 0) + (p.rot || 0)) % 360 + 360) % 360;
  const dims = (p) => dispSize({ ...p, rotTotal: rotTotal(p) });

  let zoom = 1;
  let tool = 'select';
  let color = '#dc2626';
  let textSize = 14;
  let strokeW = 2;
  let selected = null; // { pageId, annId }
  let pendingImage = null;
  let current = 0;

  const thumbs = h('div', { class: 'pdf-thumbs' });
  const pagesBox = h('div', { class: 'pdf-pages' });
  const wrap = h('div', { class: 'pdf-wrap' }, thumbs, pagesBox);
  const statusBar = h('div', { class: 'pdf-status' });
  const readPref = (k, d) => { try { return localStorage.getItem(k) || d; } catch { return d; } };
  const writePref = (k, v) => { try { localStorage.setItem(k, v); } catch { /* ignore */ } };
  let layout = readPref('muze-pdf-layout', 'single'); // single | double | book
  let zoomMode = 'width'; // width | page | custom
  let spacePan = false;
  const boxClass = (t = tool) => { pagesBox.className = `pdf-pages pdf-tool-${t} layout-${layout}${spacePan ? ' space-pan' : ''}`; };
  const zoomLabel = h('span', { class: 'tb-label', style: { minWidth: '44px', textAlign: 'center' } }, '100%');

  const convertExport = (ext, label) => ({
    label, ext: ext === 'png' ? 'zip' : ext,
    run: async (progress) => {
      const bytes = await buildPdf(data);
      const { convertFiles } = await import('../convert/index.js');
      const [res] = await convertFiles([new File([bytes], `${record.name}.pdf`, { type: 'application/pdf' })], ext, { onProgress: progress });
      return res;
    },
  });
  const frame = editorFrame(root, record, app, {
    getData: () => data,
    exports: [
      { label: 'PDF (with your changes)', ext: 'pdf', run: () => download(record) },
      '-',
      convertExport('docx', 'Word document'),
      convertExport('pptx', 'PowerPoint'),
      convertExport('xlsx', 'Excel (tables)'),
      convertExport('png', 'Images (PNG)'),
      convertExport('txt', 'Plain text'),
      convertExport('html', 'Web page'),
    ],
  });
  frame.body.classList.add('pdf-body');
  frame.body.append(wrap, statusBar);

  // ---------- history ----------
  const undoStack = [], redoStack = [];
  const snap = () => ({ pages: JSON.stringify(data.pages.map(({ id, src, rot, annots, w0, h0, base }) => ({ id, src, rot, annots, w0, h0, base }))), bytes: data.bytes });
  let last = snap();
  function changed(structural = false) {
    undoStack.push(last);
    if (undoStack.length > 60) undoStack.shift();
    redoStack.length = 0;
    last = snap();
    frame.changed();
    if (structural) { buildPages(); buildThumbs(); syncStatus(); }
  }
  async function restore(s) {
    const bytesChanged = s.bytes !== data.bytes;
    data.pages = JSON.parse(s.pages);
    data.bytes = s.bytes;
    last = s;
    if (bytesChanged) { await pdf.destroy(); await openPdf(); }
    selected = null;
    buildPages();
    buildThumbs();
    frame.changed();
  }
  const undo = () => { const s = undoStack.pop(); if (s) { redoStack.push(snap()); restore(s); } };
  const redo = () => { const s = redoStack.pop(); if (s) { undoStack.push(snap()); restore(s); } };

  // ---------- rendering ----------
  const pageEls = new Map(); // id → { el, canvas, layer, rendered }
  let io;

  const cols = () => (layout === 'single' ? 1 : 2);
  function fitWidth() {
    const avail = (pagesBox.clientWidth - 40 - (cols() - 1) * 20) / cols();
    const maxW = Math.max(...data.pages.map((p) => dims(p).w), 1);
    return clamp(avail / maxW, 0.15, 4);
  }
  function fitPage() {
    const maxW = Math.max(...data.pages.map((p) => dims(p).w), 1);
    const maxH = Math.max(...data.pages.map((p) => dims(p).h), 1);
    const availW = (pagesBox.clientWidth - 40 - (cols() - 1) * 20) / cols();
    return clamp(Math.min(availW / maxW, (pagesBox.clientHeight - 48) / maxH), 0.15, 4);
  }

  function buildPages() {
    io?.disconnect();
    io = new IntersectionObserver((entries) => {
      for (const e of entries) {
        if (!e.isIntersecting) continue;
        const id = e.target.dataset.id;
        const rec = pageEls.get(id);
        if (rec && !rec.rendered) renderPageCanvas(id);
        const idx = data.pages.findIndex((p) => p.id === id);
        if (idx >= 0 && e.intersectionRatio > 0.3) setCurrent(idx);
      }
    }, { root: pagesBox, rootMargin: '600px 0px', threshold: [0, 0.3] });
    pageEls.clear();
    pagesBox.replaceChildren();
    if (!data.pages.length) { pagesBox.append(h('div', { class: 'pdf-empty muted' }, 'No pages. Insert a page or merge a PDF.')); return; }
    data.pages.forEach((p, i) => {
      const { w, h: hh } = dims(p);
      const canvas = h('canvas', { class: 'render' });
      const layer = h('div', { class: 'ann-layer' });
      const el = h('div', { class: 'pdf-page', dataset: { id: p.id }, style: { width: `${w * zoom}px`, height: `${hh * zoom}px` } }, canvas, layer, h('div', { class: 'page-label' }, `${i + 1} / ${data.pages.length}`));
      pagesBox.append(el);
      pageEls.set(p.id, { el, canvas, layer, rendered: false });
      wireLayer(p, layer);
      renderAnnots(p);
      io.observe(el);
    });
    boxClass();
  }

  const renderTokens = new Map();
  async function renderPageCanvas(id) {
    const rec = pageEls.get(id);
    const p = data.pages.find((x) => x.id === id);
    if (!rec || !p) return;
    rec.rendered = true;
    const token = Symbol('r');
    renderTokens.set(id, token);
    const dpr = Math.min(window.devicePixelRatio || 1, 2);
    if (p.src < 0) {
      const { w, h: hh } = dims(p);
      rec.canvas.width = Math.round(w * zoom * dpr);
      rec.canvas.height = Math.round(hh * zoom * dpr);
      const ctx = rec.canvas.getContext('2d');
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, rec.canvas.width, rec.canvas.height);
      return;
    }
    try {
      const page = await pdf.getPage(p.src + 1);
      const c = await renderPage(page, zoom * dpr, p.rot || 0);
      if (renderTokens.get(id) !== token) return;
      rec.canvas.width = c.width;
      rec.canvas.height = c.height;
      rec.canvas.getContext('2d').drawImage(c, 0, 0);
      c.width = c.height = 0;
    } catch (err) { console.warn('render failed', err); }
  }

  function setZoom(z, mode = 'custom') {
    zoomMode = mode;
    zoom = clamp(z, 0.15, 4);
    syncStatus?.();
    zoomLabel.textContent = `${Math.round(zoom * 100)}%`;
    for (const l of zoomLabels || []) l.textContent = zoomLabel.textContent;
    const keep = current;
    buildPages();
    requestAnimationFrame(() => pageEls.get(data.pages[keep]?.id)?.el.scrollIntoView({ block: 'start' }));
  }

  // ---------- annotations ----------
  function renderAnnots(p) {
    const rec = pageEls.get(p.id);
    if (!rec) return;
    const { layer } = rec;
    layer.replaceChildren();
    const { w, h: hh } = dims(p);
    const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    svg.setAttribute('width', w * zoom);
    svg.setAttribute('height', hh * zoom);
    svg.style.cssText = 'position:absolute;inset:0;pointer-events:none;overflow:visible';
    for (const a of p.annots) {
      const isSel = selected?.annId === a.id;
      if (a.type === 'ink') {
        const pl = document.createElementNS('http://www.w3.org/2000/svg', 'polyline');
        pl.setAttribute('points', a.points.map(([x, y]) => `${x * zoom},${y * zoom}`).join(' '));
        pl.setAttribute('fill', 'none');
        pl.setAttribute('stroke', a.color);
        pl.setAttribute('stroke-width', (a.width || 2) * zoom);
        pl.setAttribute('stroke-linecap', 'round');
        pl.setAttribute('stroke-linejoin', 'round');
        if (a.opacity) pl.setAttribute('opacity', a.opacity);
        pl.style.pointerEvents = 'stroke';
        pl.dataset.ann = a.id;
        if (isSel) pl.setAttribute('stroke-dasharray', `${4 * zoom} ${2 * zoom}`);
        svg.append(pl);
        continue;
      }
      let node;
      if (a.type === 'text') {
        node = h('div', { class: 'ann ann-text', dataset: { ann: a.id }, style: { left: `${a.x * zoom}px`, top: `${a.y * zoom}px`, fontSize: `${a.size * zoom}px`, color: a.color, fontWeight: a.bold ? '700' : '400', fontFamily: a.font === 'Times' ? 'Times New Roman, serif' : a.font === 'Courier' ? 'Courier New, monospace' : 'Helvetica, Arial, sans-serif' } }, a.text);
        node.addEventListener('dblclick', () => editText(p, a, node));
      } else if (a.type === 'rect') {
        node = h('div', { class: 'ann ann-rect', dataset: { ann: a.id }, style: { left: `${a.x * zoom}px`, top: `${a.y * zoom}px`, width: `${a.w * zoom}px`, height: `${a.h * zoom}px`, background: a.fill || 'transparent', opacity: a.opacity ?? 1, border: a.stroke ? `${(a.width || 2) * zoom}px solid ${a.stroke}` : '0', mixBlendMode: a.blend ? 'multiply' : undefined } });
      } else if (a.type === 'image') {
        node = h('div', { class: 'ann', dataset: { ann: a.id }, style: { left: `${a.x * zoom}px`, top: `${a.y * zoom}px`, width: `${a.w * zoom}px`, height: `${a.h * zoom}px` } }, h('img', { src: a.src, draggable: false, style: { width: '100%', height: '100%', display: 'block', pointerEvents: 'none' } }));
      }
      if (!node) continue;
      if (isSel) {
        node.classList.add('selected');
        if (a.type === 'rect' || a.type === 'image') node.append(h('div', { class: 'handle se', dataset: { resize: '1' }, style: { right: '-7px', bottom: '-7px', left: 'auto', top: 'auto' } }));
      }
      layer.append(node);
    }
    layer.prepend(svg);
  }

  function editText(p, a, node) {
    node.contentEditable = 'true';
    node.focus();
    const r = document.createRange();
    r.selectNodeContents(node);
    getSelection().removeAllRanges();
    getSelection().addRange(r);
    const done = () => {
      node.contentEditable = 'false';
      node.removeEventListener('blur', done);
      const txt = node.innerText.replace(/\n$/, '');
      if (!txt.trim()) p.annots = p.annots.filter((x) => x !== a);
      else a.text = txt;
      renderAnnots(p);
      changed();
    };
    node.addEventListener('blur', done);
    node.addEventListener('keydown', (e) => { if (e.key === 'Escape') node.blur(); e.stopPropagation(); });
  }

  function findAnn(p, id) { return p.annots.find((a) => a.id === id); }

  function wireLayer(p, layer) {
    layer.addEventListener('pointerdown', async (e) => {
      if (tool === 'pan' || spacePan) return; // handled by the page area (drag to scroll)
      if (e.target.isContentEditable) return;
      const rect = layer.getBoundingClientRect();
      const pt = (ev) => [(ev.clientX - rect.left) / zoom, (ev.clientY - rect.top) / zoom];
      const [x, y] = pt(e);
      const annNode = e.target.closest('[data-ann]');
      setCurrent(data.pages.indexOf(p));

      if (tool === 'select' || (annNode && tool !== 'draw' && tool !== 'edittext' && !pendingImage)) {
        if (!annNode) { if (selected) { selected = null; renderAnnots(p); } return; }
        const a = findAnn(p, annNode.dataset.ann);
        if (!a) return;
        const prevSel = selected;
        selected = { pageId: p.id, annId: a.id };
        if (prevSel?.pageId && prevSel.pageId !== p.id) { const pp = data.pages.find((q) => q.id === prevSel.pageId); if (pp) renderAnnots(pp); }
        renderAnnots(p);
        if (a.type === 'text' && e.detail === 2) return;
        e.preventDefault();
        const resizing = !!e.target.dataset.resize;
        const start = structuredClone(a);
        let moved = false;
        const move = (ev) => {
          const [mx, my] = pt(ev);
          const dx = mx - x, dy = my - y;
          if (Math.abs(dx) + Math.abs(dy) > 0.5) moved = true;
          if (resizing) {
            a.w = Math.max(6, start.w + dx);
            a.h = a.type === 'image' ? a.w * (start.h / start.w) : Math.max(4, start.h + dy);
          } else if (a.type === 'ink') a.points = start.points.map(([px, py]) => [px + dx, py + dy]);
          else { a.x = start.x + dx; a.y = start.y + dy; }
          renderAnnots(p);
        };
        const up = () => { window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', up); if (moved) changed(); };
        window.addEventListener('pointermove', move);
        window.addEventListener('pointerup', up);
        return;
      }

      if (pendingImage) {
        const img = pendingImage;
        pendingImage = null;
        const a = { id: uid(), type: 'image', src: img.src, w: img.w, h: img.h, x: x - img.w / 2, y: y - img.h / 2 };
        p.annots.push(a);
        selected = { pageId: p.id, annId: a.id };
        setTool('select');
        renderAnnots(p);
        changed();
        return;
      }

      if (tool === 'text') {
        e.preventDefault();
        const a = { id: uid(), type: 'text', x, y: y - textSize * 0.6, text: '', size: textSize, color, font: 'Helvetica' };
        p.annots.push(a);
        renderAnnots(p);
        const node = layer.querySelector(`[data-ann="${a.id}"]`);
        setTimeout(() => editText(p, a, node), 0);
        return;
      }

      if (tool === 'edittext') {
        e.preventDefault();
        await editExistingText(p, x, y);
        return;
      }

      if (tool === 'draw') {
        e.preventDefault();
        layer.setPointerCapture?.(e.pointerId);
        const a = { id: uid(), type: 'ink', points: [[x, y]], color, width: strokeW };
        p.annots.push(a);
        const move = (ev) => { a.points.push(pt(ev)); renderAnnots(p); };
        const up = () => {
          layer.removeEventListener('pointermove', move);
          layer.removeEventListener('pointerup', up);
          // Thin out points to keep files small.
          a.points = a.points.filter((q, i, arr) => i === 0 || i === arr.length - 1 || Math.hypot(q[0] - arr[i - 1][0], q[1] - arr[i - 1][1]) > 0.8);
          renderAnnots(p);
          changed();
        };
        layer.addEventListener('pointermove', move);
        layer.addEventListener('pointerup', up);
        return;
      }

      if (tool === 'highlight' || tool === 'whiteout' || tool === 'rect' || tool === 'redact') {
        e.preventDefault();
        const style = tool === 'highlight' ? { fill: '#facc15', opacity: 0.4, blend: true } : tool === 'whiteout' ? { fill: '#ffffff', opacity: 1 } : tool === 'redact' ? { fill: '#000000', opacity: 1, redact: true } : { stroke: color, width: strokeW };
        const a = { id: uid(), type: 'rect', x, y, w: 1, h: 1, ...style };
        p.annots.push(a);
        const move = (ev) => {
          const [mx, my] = pt(ev);
          a.x = Math.min(x, mx); a.y = Math.min(y, my); a.w = Math.abs(mx - x); a.h = Math.abs(my - y);
          renderAnnots(p);
        };
        const up = () => {
          window.removeEventListener('pointermove', move);
          window.removeEventListener('pointerup', up);
          if (a.w < 3 || a.h < 3) {
            if (tool === 'highlight') { a.w = 120; a.h = textSize * 1.3; a.y = y - a.h / 2; }
            else p.annots = p.annots.filter((q) => q !== a);
          }
          renderAnnots(p);
          changed();
        };
        window.addEventListener('pointermove', move);
        window.addEventListener('pointerup', up);
      }
    });
  }

  /** "Edit text": covers an existing line with white and puts editable text on top. */
  async function editExistingText(p, x, y) {
    if (p.src < 0) return;
    const page = await pdf.getPage(p.src + 1);
    const vp = page.getViewport({ scale: 1, rotation: (page.rotate + (p.rot || 0)) % 360 });
    const tc = await page.getTextContent();
    let best = null;
    for (const it of tc.items) {
      if (!it.str?.trim()) continue;
      const [a, b, c, d, e, f] = it.transform;
      const size = Math.hypot(c, d) || 10;
      const p1 = vp.convertToViewportPoint(e, f);
      const p2 = vp.convertToViewportPoint(e + it.width * (a / (Math.hypot(a, b) || 1)), f + it.width * (b / (Math.hypot(a, b) || 1)));
      const left = Math.min(p1[0], p2[0]), right = Math.max(p1[0], p2[0]);
      const base = Math.max(p1[1], p2[1]);
      const top = base - size * 0.95, bottom = base + size * 0.25;
      if (x >= left - 2 && x <= right + 2 && y >= top - 2 && y <= bottom + 2) { best = { left, right, top, bottom, size, str: it.str, font: tc.styles?.[it.fontName]?.fontFamily || '' }; break; }
    }
    if (!best) { toast('Click directly on a line of text to edit it'); return; }
    const cover = { id: uid(), type: 'rect', x: best.left - 1, y: best.top - 1, w: best.right - best.left + 2, h: best.bottom - best.top + 2, fill: '#ffffff', opacity: 1 };
    const txt = { id: uid(), type: 'text', x: best.left, y: best.top + best.size * 0.02 - best.size * 0.0, text: best.str, size: Math.round(best.size * 10) / 10, color: '#000000', font: /serif/i.test(best.font) && !/sans/i.test(best.font) ? 'Times' : /mono/i.test(best.font) ? 'Courier' : 'Helvetica' };
    p.annots.push(cover, txt);
    renderAnnots(p);
    const node = pageEls.get(p.id).layer.querySelector(`[data-ann="${txt.id}"]`);
    editText(p, txt, node);
  }

  // ---------- thumbnails ----------
  function buildThumbs() {
    thumbs.replaceChildren();
    data.pages.forEach((p, i) => {
      const canvas = h('canvas');
      const node = h('div', { class: `pdf-thumb${i === current ? ' active' : ''}`, draggable: true, dataset: { i } },
        canvas,
        h('div', { class: 'thumb-actions' },
          h('button', { title: 'Rotate', 'aria-label': 'Rotate page', html: icon('rotate', 14), onclick: (e) => { e.stopPropagation(); rotatePage(i, 90); } }),
          h('button', { title: 'Delete', 'aria-label': 'Delete page', html: icon('trash', 14), onclick: (e) => { e.stopPropagation(); deletePages([i]); } })),
        h('div', {}, String(i + 1)));
      node.addEventListener('click', () => { pageEls.get(p.id)?.el.scrollIntoView({ behavior: 'smooth', block: 'start' }); setCurrent(i); });
      node.addEventListener('contextmenu', (e) => { e.preventDefault(); pageMenu(node, i); });
      node.addEventListener('dragstart', (e) => e.dataTransfer.setData('text/page', String(i)));
      node.addEventListener('dragover', (e) => e.preventDefault());
      node.addEventListener('drop', (e) => {
        e.preventDefault();
        const from = +e.dataTransfer.getData('text/page');
        if (Number.isNaN(from) || from === i) return;
        const [pg] = data.pages.splice(from, 1);
        data.pages.splice(i, 0, pg);
        changed(true);
      });
      thumbs.append(node);
      // Render thumbnail lazily.
      (async () => {
        const { w, h: hh } = dims(p);
        const sc = 130 / w;
        if (p.src < 0) { canvas.width = 130; canvas.height = hh * sc; const ctx = canvas.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, canvas.width, canvas.height); return; }
        try {
          const c = await renderPage(await pdf.getPage(p.src + 1), sc * 1.5, p.rot || 0);
          canvas.width = c.width; canvas.height = c.height;
          canvas.getContext('2d').drawImage(c, 0, 0);
        } catch { /* ignore */ }
      })();
    });
  }
  function setCurrent(i) {
    if (i === current) return;
    current = i;
    if (pageInput && document.activeElement !== pageInput) pageInput.value = String(i + 1);
    thumbs.querySelectorAll('.pdf-thumb').forEach((t, j) => t.classList.toggle('active', j === i));
  }

  function pageMenu(anchor, i) {
    dropdown(anchor, [
      { label: 'Rotate right', icon: icon('rotate', 16), action: () => rotatePage(i, 90) },
      { label: 'Rotate left', icon: icon('rotateL', 16), action: () => rotatePage(i, -90) },
      { label: 'Duplicate page', icon: icon('copy', 16), action: () => { const c = structuredClone(data.pages[i]); c.id = uid(); c.annots.forEach((a) => { a.id = uid(); }); data.pages.splice(i + 1, 0, c); changed(true); } },
      { label: 'Insert blank page after', icon: icon('plus', 16), action: () => insertBlank(i + 1) },
      { label: 'Move up', icon: icon('up', 16), disabled: i === 0, action: () => { const [pg] = data.pages.splice(i, 1); data.pages.splice(i - 1, 0, pg); changed(true); } },
      { label: 'Move down', icon: icon('down', 16), disabled: i === data.pages.length - 1, action: () => { const [pg] = data.pages.splice(i, 1); data.pages.splice(i + 1, 0, pg); changed(true); } },
      { label: 'Extract this page', icon: icon('download', 16), action: () => extractPages([i]) },
      '-',
      { label: 'Delete page', icon: icon('trash', 16), action: () => deletePages([i]) },
    ]);
  }

  // ---------- page operations ----------
  function rotatePage(i, delta) {
    const p = data.pages[i];
    const { w, h: hh } = dims(p);
    rotateAnnots(p.annots, delta, w, hh);
    p.rot = (((p.rot || 0) + delta) % 360 + 360) % 360;
    changed(true);
  }
  function rotateAll(delta) {
    data.pages.forEach((p) => { const { w, h: hh } = dims(p); rotateAnnots(p.annots, delta, w, hh); p.rot = (((p.rot || 0) + delta) % 360 + 360) % 360; });
    changed(true);
  }
  function deletePages(idx) {
    if (data.pages.length - idx.length < 1) { toast('A PDF needs at least one page'); return; }
    data.pages = data.pages.filter((_, j) => !idx.includes(j));
    current = Math.min(current, data.pages.length - 1);
    changed(true);
  }
  function insertBlank(at) {
    const ref = data.pages[Math.max(0, at - 1)] || { w0: 595.28, h0: 841.89 };
    const { w, h: hh } = ref.src !== undefined ? dims(ref) : { w: 595.28, h: 841.89 };
    data.pages.splice(at, 0, { id: uid(), src: -1, rot: 0, base: 0, w0: w, h0: hh, annots: [] });
    changed(true);
  }
  function parseRanges(text, max) {
    const out = new Set();
    for (const part of text.split(/[,;\s]+/).filter(Boolean)) {
      const m = part.match(/^(\d+)(?:-(\d+))?$/);
      if (!m) return null;
      const a = +m[1], b = m[2] ? +m[2] : a;
      for (let k = Math.min(a, b); k <= Math.max(a, b); k++) if (k >= 1 && k <= max) out.add(k - 1);
    }
    return [...out].sort((x, y) => x - y);
  }
  async function extractPages(idx) {
    const b = busy('Extracting pages…');
    try {
      const sub = { ...data, pages: idx.map((i) => data.pages[i]) };
      const bytes = await buildPdf(sub);
      await downloadBlob(new Blob([bytes], { type: 'application/pdf' }), `${record.name} (pages ${idx.map((i) => i + 1).join(',')}).pdf`.slice(0, 120));
    } catch (err) { toast(`Failed: ${err.message}`, 'error'); } finally { b.close(); }
  }
  async function extractDialog() {
    const r = await promptText('Extract pages', `Pages to extract (e.g. 1-3, 5) — this PDF has ${data.pages.length} pages`, `1-${data.pages.length}`);
    if (!r) return;
    const idx = parseRanges(r, data.pages.length);
    if (!idx?.length) { toast('Enter page numbers like 1-3, 5', 'error'); return; }
    extractPages(idx);
  }
  async function splitAll() {
    const ok = await confirmBox('Split PDF', `Save each of the ${data.pages.length} pages as its own PDF (in a .zip)?`, 'Split');
    if (!ok) return;
    const b = busy('Splitting…');
    try {
      const JSZip = (await import('jszip')).default;
      const zip = new JSZip();
      for (let i = 0; i < data.pages.length; i++) {
        b.update(`Page ${i + 1} of ${data.pages.length}…`);
        zip.file(`${sanitizeFileName(record.name)}-page-${String(i + 1).padStart(String(data.pages.length).length, '0')}.pdf`, await buildPdf({ ...data, pages: [data.pages[i]] }));
      }
      await downloadBlob(await zip.generateAsync({ type: 'blob' }), `${record.name}-pages.zip`);
    } catch (err) { toast(`Failed: ${err.message}`, 'error'); } finally { b.close(); }
  }
  async function deleteDialog() {
    const r = await promptText('Delete pages', 'Pages to delete (e.g. 2, 4-6)', String(current + 1));
    if (!r) return;
    const idx = parseRanges(r, data.pages.length);
    if (!idx?.length) { toast('Enter page numbers like 2, 4-6', 'error'); return; }
    deletePages(idx);
  }

  async function mergeFiles() {
    const files = await pickFiles({ accept: '.pdf,image/*', multiple: true });
    if (!files.length) return;
    const b = busy('Adding pages…');
    try {
      const { PDFDocument } = await import('pdf-lib');
      const base = await PDFDocument.load(data.bytes, { ignoreEncryption: true });
      const startCount = base.getPageCount();
      const added = [];
      for (const f of files) {
        if (f.type.startsWith('image/') || /\.(png|jpe?g|gif|webp|bmp)$/i.test(f.name)) {
          // Images become pages sized to the image (max A4-ish).
          const { normalizeImage } = await import('../convert/ir.js');
          const src = (await normalizeImage(await blobToDataURL(f), 2400, true)).src;
          const img = await loadImage(src);
          const k = Math.min(1, 595 / img.naturalWidth, 842 / img.naturalHeight);
          const w = img.naturalWidth * k, hh = img.naturalHeight * k;
          added.push({ id: uid(), src: -1, rot: 0, base: 0, w0: w, h0: hh, annots: [{ id: uid(), type: 'image', src, x: 0, y: 0, w, h: hh }] });
          continue;
        }
        const other = await PDFDocument.load(await f.arrayBuffer(), { ignoreEncryption: true });
        const copied = await base.copyPages(other, other.getPageIndices());
        for (const pg of copied) {
          base.addPage(pg);
          const idx = base.getPageCount() - 1;
          added.push({ id: uid(), src: idx, rot: 0, annots: [] });
        }
      }
      if (base.getPageCount() !== startCount) {
        data.bytes = await base.save();
        await pdf.destroy();
        await openPdf();
      }
      for (const p of added) if (p.src >= 0) { const inf = await pageInfo(p); Object.assign(p, { w0: inf.w0, h0: inf.h0, base: inf.base }); }
      data.pages.push(...added);
      changed(true);
      toast(`Added ${added.length} page(s)`, 'success');
    } catch (err) {
      console.error(err);
      toast(`Could not add: ${err.message}`, 'error', 6000);
    } finally { b.close(); }
  }

  // ---------- forms ----------
  let formFields = [];
  (async () => {
    try {
      const { PDFDocument } = await import('pdf-lib');
      const doc = await PDFDocument.load(data.bytes, { ignoreEncryption: true });
      formFields = doc.getForm().getFields();
      if (formFields.length) { formBtn.classList.add('on'); toast(`This PDF has ${formFields.length} form field(s). Use "Fill form" to complete them.`); }
    } catch { /* not a form */ }
  })();
  async function fillForm() {
    if (!formFields.length) { toast('This PDF has no fillable form fields. Use Add Text to type on it instead.'); return; }
    const { PDFDocument, PDFTextField, PDFCheckBox, PDFDropdown, PDFRadioGroup, PDFOptionList } = await import('pdf-lib');
    const doc = await PDFDocument.load(data.bytes, { ignoreEncryption: true });
    const form = doc.getForm();
    const fields = form.getFields();
    const inputs = [];
    const body = h('div', {}, fields.map((f) => {
      const name = f.getName();
      let input;
      if (f instanceof PDFTextField) input = h('input', { class: 'input', value: f.getText() || '' });
      else if (f instanceof PDFCheckBox) input = h('input', { type: 'checkbox', checked: f.isChecked() });
      else if (f instanceof PDFDropdown || f instanceof PDFOptionList) { input = h('select', { class: 'select' }, h('option', { value: '' }, '—'), f.getOptions().map((o) => h('option', { value: o }, o))); input.value = f.getSelected()[0] || ''; }
      else if (f instanceof PDFRadioGroup) { input = h('select', { class: 'select' }, h('option', { value: '' }, '—'), f.getOptions().map((o) => h('option', { value: o }, o))); input.value = f.getSelected() || ''; }
      else return null;
      inputs.push({ f, input });
      return h('label', { class: f instanceof PDFCheckBox ? 'row' : 'field', style: f instanceof PDFCheckBox ? { marginBottom: '12px' } : undefined }, f instanceof PDFCheckBox ? [input, h('span', {}, name)] : [h('span', {}, name), input]);
    }));
    const ok = await modal({ title: 'Fill form', body, wide: true, actions: [{ label: 'Cancel', value: false }, { label: 'Apply', primary: true, value: true }] });
    if (!ok) return;
    for (const { f, input } of inputs) {
      try {
        if (f instanceof PDFTextField) f.setText(input.value);
        else if (f instanceof PDFCheckBox) (input.checked ? f.check() : f.uncheck());
        else if (input.value) f.select(input.value);
      } catch (err) { console.warn(err); }
    }
    try { form.updateFieldAppearances(); } catch { /* ignore */ }
    data.bytes = await doc.save();
    await pdf.destroy();
    await openPdf();
    changed(true);
    toast('Form updated', 'success');
  }

  // ---------- signature ----------
  async function signatureDialog() {
    let saved = null;
    try { saved = localStorage.getItem('muze-signature'); } catch { /* ignore */ }
    const pad = h('canvas', { class: 'sig-pad' });
    let drawn = false;
    const body = h('div', {},
      h('p', {}, 'Draw your signature below with a mouse, finger or stylus.'),
      pad,
      h('div', { class: 'row', style: { marginTop: '8px' } },
        h('button', { class: 'btn', onclick: () => { const c = pad.getContext('2d'); c.clearRect(0, 0, pad.width, pad.height); drawn = false; } }, 'Clear'),
        saved ? h('button', { class: 'btn', onclick: () => { place(saved); pad.closest('dialog').querySelector('.modal-head .icon-btn').click(); } }, 'Use saved signature') : null,
        h('button', { class: 'btn', onclick: async () => { const [f] = await pickFiles({ accept: 'image/*' }); if (f) { place(await blobToDataURL(f)); pad.closest('dialog').querySelector('.modal-head .icon-btn').click(); } } }, 'Upload image')));
    const res = await modal({
      title: 'Add signature', body,
      actions: [{ label: 'Cancel', value: null }, { label: 'Place signature', primary: true, value: () => (drawn ? trimCanvas(pad) : null) }],
      onOpen: () => {
        const r = pad.getBoundingClientRect();
        pad.width = r.width * 2; pad.height = r.height * 2;
        const c = pad.getContext('2d');
        c.lineWidth = 4; c.lineCap = 'round'; c.lineJoin = 'round'; c.strokeStyle = '#1e293b';
        let down = false;
        const pos = (e) => { const b = pad.getBoundingClientRect(); return [(e.clientX - b.left) * 2, (e.clientY - b.top) * 2]; };
        pad.addEventListener('pointerdown', (e) => { down = true; pad.setPointerCapture(e.pointerId); c.beginPath(); c.moveTo(...pos(e)); });
        pad.addEventListener('pointermove', (e) => { if (!down) return; c.lineTo(...pos(e)); c.stroke(); drawn = true; });
        pad.addEventListener('pointerup', () => { down = false; });
      },
    });
    if (res) { try { localStorage.setItem('muze-signature', res); } catch { /* ignore */ } place(res); }
  }
  async function place(src) {
    const img = await loadImage(src);
    const w = 160, hh = (img.naturalHeight / img.naturalWidth) * w;
    pendingImage = { src, w, h: hh };
    toast('Click on the page where the image should go');
    boxClass('text');
  }
  async function insertImage() {
    const [f] = await pickFiles({ accept: 'image/png,image/jpeg,image/*' });
    if (!f) return;
    const { normalizeImage } = await import('../convert/ir.js');
    const src = (await normalizeImage(await blobToDataURL(f), 2400, true)).src;
    const img = await loadImage(src);
    const w = Math.min(240, img.naturalWidth);
    pendingImage = { src, w, h: (img.naturalHeight / img.naturalWidth) * w };
    toast('Click on the page where the image should go');
    boxClass('text');
  }

  // ---------- compress ----------
  async function compressDialog() {
    const { LEVELS, compressPdf, fmtSize } = await import('../lib/pdfcompress.js');
    let level = 'recommended';
    const ok = await modal({
      title: 'Compress PDF',
      body: h('div', {}, h('p', {}, 'Makes the file smaller by shrinking pictures inside it. Your edits are included.'),
        ...Object.entries(LEVELS).map(([k, l]) => h('label', { class: 'opt' }, h('input', { type: 'radio', name: 'cl', checked: k === level, onchange: () => { level = k; } }), h('div', {}, h('strong', {}, l.label), h('small', {}, l.desc))))),
      actions: [{ label: 'Cancel', value: false }, { label: 'Compress', primary: true, value: true }],
      wide: true,
    });
    if (!ok) return;
    const b = busy('Compressing…');
    let res;
    try {
      const bytes = await buildPdf(data);
      res = await compressPdf(bytes, level, b.update);
    } catch (err) { console.error(err); toast(`Could not compress: ${err.message}`, 'error'); return; } finally { b.close(); }
    const pct = Math.round(100 - (res.after / res.before) * 100);
    const name = `${record.name} (compressed)`;
    const choice = await modal({
      title: res.changed ? 'PDF compressed' : 'Already optimised',
      body: res.changed ? `${fmtSize(res.before)} → ${fmtSize(res.after)} — ${pct}% smaller.` : `This PDF (${fmtSize(res.before)}) can't be made smaller at this level. Try a stronger level, or "Maximum" for scanned documents.`,
      actions: res.changed ? [{ label: 'Close', value: null }, { label: 'Open as new file', value: 'open' }, { label: 'Download', primary: true, value: 'dl' }] : [{ label: 'OK', value: null }],
    });
    if (choice === 'dl') await downloadBlob(new Blob([res.bytes], { type: 'application/pdf' }), `${name}.pdf`);
    else if (choice === 'open') app.openFile(new File([res.bytes], `${name}.pdf`, { type: 'application/pdf' }));
  }

  // ---------- toolbar ----------
  const toolBtns = {};
  const toolBtn = (key, ic, title, opts) => { const b = tbBtn(ic, title, () => setTool(key), opts); (toolBtns[key] ||= []).push(b); return b; };
  let redactTipShown = false;
  function setTool(t) {
    if (t === 'redact' && !redactTipShown) { redactTipShown = true; toast('Drag over sensitive content. When you download, redacted pages are flattened so the content is permanently removed.', 'info', 6000); }
    tool = t;
    pendingImage = null;
    for (const [k, list] of Object.entries(toolBtns)) for (const b of list) b.classList.toggle('on', k === t);
    syncStatus?.();
    boxClass(t);
  }
  const pagesBtn = tbBtn('file', 'Page tools', () => dropdown(pagesBtn, [
    { label: 'Rotate all pages right', icon: icon('rotate', 16), action: () => rotateAll(90) },
    { label: 'Rotate all pages left', icon: icon('rotateL', 16), action: () => rotateAll(-90) },
    { label: 'Insert blank page', icon: icon('plus', 16), action: () => insertBlank(current + 1) },
    { label: 'Delete pages…', icon: icon('trash', 16), action: deleteDialog },
    '-',
    { label: 'Merge: add PDFs or images…', icon: icon('merge', 16), action: mergeFiles },
    { label: 'Extract pages…', icon: icon('download', 16), action: extractDialog },
    { label: 'Split into single pages', icon: icon('scissors', 16), action: splitAll },
  ]), { text: 'Pages' });
  const formBtn = tbBtn('form', 'Fill form fields', fillForm, { text: 'Fill Form' });
  const colorPick = tbColor('A', 'Text color', color, (v) => { color = v; const a = getSelectedAnn(); if (a) { if (a.type === 'text' || a.type === 'ink') a.color = v; else if (a.stroke) a.stroke = v; renderAnnots(getSelectedPage()); changed(); } });
  const sizeSel = tbSelect([8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 40, 48, 64].map(String), 'Text size', (v) => { textSize = +v; const a = getSelectedAnn(); if (a?.type === 'text') { a.size = textSize; renderAnnots(getSelectedPage()); changed(); } }, String(textSize));
  const widthSel = tbSelect([1, 2, 3, 4, 6, 8, 12].map((n) => ({ value: String(n), label: `${n}px` })), 'Line width', (v) => { strokeW = +v; const a = getSelectedAnn(); if (a && (a.type === 'ink' || a.stroke)) { a.width = strokeW; renderAnnots(getSelectedPage()); changed(); } }, String(strokeW));

  const T = {
    pan: ['hand', 'Pan: drag to move around the page (or hold Space)'],
    select: ['cursor', 'Select: click to select and move added items'],
    edittext: ['text', 'Edit Text: click a line in the PDF to change it'],
    text: ['plus', 'Add Text: click where the text should go'],
    highlight: ['highlight', 'Highlight: drag over text'],
    whiteout: ['eraser', 'White-out: hides content visually (the original stays in the file; use Redact for sensitive info)'],
    redact: ['shield', 'Redact: permanently removes content (the page is flattened when you download)'],
    rect: ['square', 'Rectangle'],
    draw: ['pen', 'Draw: freehand pen'],
  };
  const tl = (key, opts) => toolBtn(key, T[key][0], T[key][1], opts);
  const convertTo = (ext, label) => () => frame.runExport(convertExport(ext, label));
  const movePage = (d) => { const i = current; const j = i + d; if (j < 0 || j >= data.pages.length) return; const [pg] = data.pages.splice(i, 1); data.pages.splice(j, 0, pg); current = j; changed(true); };
  // ---------- view options (like WPS) ----------
  const layoutBtns = [];
  function layoutBtn(key, ic, title) { const b = tbBtn(ic, title, () => setLayout(key)); b.dataset.layout = key; layoutBtns.push(b); return b; }
  function setLayout(l) {
    layout = l;
    writePref('muze-pdf-layout', l);
    boxClass();
    if (zoomMode === 'width') setZoom(fitWidth(), 'width');
    else if (zoomMode === 'page') setZoom(fitPage(), 'page');
    else syncStatus();
  }
  function toggleThumbs() { wrap.classList.toggle('no-thumbs'); syncStatus(); if (zoomMode !== 'custom') setTimeout(() => setZoom(zoomMode === 'page' ? fitPage() : fitWidth(), zoomMode), 50); }
  function toggleRead() { root.classList.toggle('reading'); syncStatus(); setTimeout(() => { if (zoomMode !== 'custom') setZoom(zoomMode === 'page' ? fitPage() : fitWidth(), zoomMode); }, 60); }
  async function toggleFullscreen() {
    try { if (document.fullscreenElement) await document.exitFullscreen(); else await root.requestFullscreen(); } catch { toast('Full screen is not available here'); }
  }
  function goToPage(i) {
    i = clamp(i, 0, data.pages.length - 1);
    pageEls.get(data.pages[i]?.id)?.el.scrollIntoView({ block: 'start' });
    current = -1;
    setCurrent(i);
  }
  const sb = (ic, title, fn) => { const b = h('button', { class: 'sb-btn', title, 'aria-label': title, html: icon(ic, 16) }); b.addEventListener('click', fn); return b; };
  const pageInput = h('input', { 'aria-label': 'Page number', value: '1', inputmode: 'numeric' });
  const pageTotal = h('span', {}, `/ ${data.pages.length}`);
  pageInput.addEventListener('keydown', (e) => { if (e.key === 'Enter') { goToPage((parseInt(pageInput.value, 10) || 1) - 1); pageInput.blur(); } e.stopPropagation(); });
  pageInput.addEventListener('blur', () => { pageInput.value = String(current + 1); });
  const sbTool = { pan: sb('hand', 'Pan (hold Space)', () => setTool('pan')), select: sb('cursor', 'Select', () => setTool('select')) };
  const sbLayout = { single: sb('pageSingle', 'Single page', () => setLayout('single')), double: sb('pageDouble', 'Two pages', () => setLayout('double')), book: sb('book', 'Book view', () => setLayout('book')) };
  const sbThumbs = sb('sidebar', 'Thumbnails panel', toggleThumbs);
  const sbWidth = sb('fit', 'Fit width', () => setZoom(fitWidth(), 'width'));
  const sbPage = sb('fitPage', 'Fit page', () => setZoom(fitPage(), 'page'));
  const sbRead = sb('doc', 'Read mode', toggleRead);
  const zoomSlider = h('input', { type: 'range', min: '15', max: '400', step: '5', value: '100', class: 'sb-zoom', 'aria-label': 'Zoom' });
  const zoomPct = h('button', { class: 'sb-pct', title: 'Actual size (100%)', onclick: () => setZoom(1) }, '100%');
  zoomSlider.addEventListener('input', () => { zoomPct.textContent = `${zoomSlider.value}%`; });
  zoomSlider.addEventListener('change', () => setZoom(+zoomSlider.value / 100));
  statusBar.append(sbThumbs, h('span', { class: 'sb-sep' }),
    sb('first', 'First page', () => goToPage(0)), sb('left', 'Previous page', () => goToPage(current - 1)),
    h('span', { class: 'sb-page' }, pageInput, pageTotal),
    sb('right', 'Next page', () => goToPage(current + 1)), sb('last', 'Last page', () => goToPage(data.pages.length - 1)),
    h('span', { class: 'sb-spacer' }),
    sbTool.pan, sbTool.select, h('span', { class: 'sb-sep' }),
    sbLayout.single, sbLayout.double, sbLayout.book, h('span', { class: 'sb-sep' }),
    sbWidth, sbPage, sb('zoomOut', 'Zoom out', () => setZoom(zoom / 1.2)), zoomSlider, sb('zoomIn', 'Zoom in', () => setZoom(zoom * 1.2)), zoomPct,
    h('span', { class: 'sb-sep' }), sbRead, sb('fullscreen', 'Full screen', toggleFullscreen));
  function syncStatus() {
    const pct = Math.round(zoom * 100);
    zoomSlider.value = String(clamp(pct, 15, 400));
    zoomPct.textContent = `${pct}%`;
    pageTotal.textContent = `/ ${data.pages.length}`;
    for (const [k, b] of Object.entries(sbTool)) b.classList.toggle('on', k === tool);
    for (const [k, b] of Object.entries(sbLayout)) b.classList.toggle('on', k === layout);
    for (const b of layoutBtns) b.classList.toggle('on', b.dataset.layout === layout);
    sbThumbs.classList.toggle('on', !wrap.classList.contains('no-thumbs'));
    sbWidth.classList.toggle('on', zoomMode === 'width');
    sbPage.classList.toggle('on', zoomMode === 'page');
    sbRead.classList.toggle('on', root.classList.contains('reading'));
  }

  // Drag to pan (Pan tool or holding Space)
  pagesBox.addEventListener('pointerdown', (e) => {
    if (!(tool === 'pan' || spacePan) || e.button !== 0) return;
    e.preventDefault();
    const sx = e.clientX, sy = e.clientY, sl = pagesBox.scrollLeft, st = pagesBox.scrollTop;
    pagesBox.classList.add('panning');
    pagesBox.setPointerCapture?.(e.pointerId);
    const move = (ev) => { pagesBox.scrollLeft = sl - (ev.clientX - sx); pagesBox.scrollTop = st - (ev.clientY - sy); };
    const up = () => { pagesBox.classList.remove('panning'); pagesBox.removeEventListener('pointermove', move); pagesBox.removeEventListener('pointerup', up); pagesBox.removeEventListener('pointercancel', up); };
    pagesBox.addEventListener('pointermove', move);
    pagesBox.addEventListener('pointerup', up);
    pagesBox.addEventListener('pointercancel', up);
  });
  // Ctrl + mouse wheel zoom
  let wheelZoom = null, wheelT;
  pagesBox.addEventListener('wheel', (e) => {
    if (!(e.ctrlKey || e.metaKey)) return;
    e.preventDefault();
    wheelZoom = clamp((wheelZoom ?? zoom) * (e.deltaY < 0 ? 1.1 : 1 / 1.1), 0.15, 4);
    zoomPct.textContent = `${Math.round(wheelZoom * 100)}%`;
    clearTimeout(wheelT);
    wheelT = setTimeout(() => { setZoom(wheelZoom); wheelZoom = null; }, 180);
  }, { passive: false });

  const zoomLabels = [];
  const zoomGroup = () => {
    const lbl = zoomLabel.cloneNode(true);
    zoomLabels.push(lbl);
    return [tbRow(tbBtn('zoomOut', 'Zoom out', () => setZoom(zoom / 1.2), { noLabel: true }), lbl, tbBtn('zoomIn', 'Zoom in', () => setZoom(zoom * 1.2), { noLabel: true })), tbBtn('fit', 'Fit width', () => setZoom(fitWidth(), 'width'))];
  };

  frame.ribbon([
    { name: 'Home', groups: [
      [tbBtn('undo', 'Undo (Ctrl+Z)', undo), tbBtn('redo', 'Redo (Ctrl+Y)', redo)],
      [tl('pan'), tl('select')],
      [tl('edittext', { big: true })],
      [tl('text'), tbBtn('image', 'Add Picture', insertImage)],
      [tl('highlight'), tl('whiteout')],
      [tbBtn('sign', 'Sign', signatureDialog, { big: true })],
      [tbBtn('doc', 'PDF to Word', convertTo('docx', 'Word document'), { big: true, text: 'To Word' }), tbBtn('download', 'Compress PDF: make the file smaller', compressDialog, { big: true, text: 'Compress' })],
      zoomGroup(),
    ] },
    { name: 'Edit', groups: [
      [tl('edittext', { big: true })],
      [tl('text'), tbBtn('image', 'Add Picture', insertImage)],
      [tl('whiteout'), tl('rect')],
      [tbRow(tbField('Size', sizeSel), colorPick), tbBtn('trash', 'Delete selected (Del)', () => deleteSelected())],
    ] },
    { name: 'Page', groups: [
      [tbBtn('rotate', 'Rotate page right', () => rotatePage(current, 90)), tbBtn('rotateL', 'Rotate page left', () => rotatePage(current, -90))],
      [tbBtn('rotate', 'Rotate all pages', () => rotateAll(90)), tbBtn('plus', 'Insert blank page', () => insertBlank(current + 1))],
      [tbBtn('up', 'Move page up', () => movePage(-1)), tbBtn('down', 'Move page down', () => movePage(1))],
      [tbBtn('trash', 'Delete pages', deleteDialog), tbBtn('copy', 'Extract pages', extractDialog)],
      [tbBtn('merge', 'Merge: add PDFs or images', mergeFiles, { big: true, text: 'Merge' }), tbBtn('scissors', 'Split into single pages', splitAll, { big: true, text: 'Split' })],
    ] },
    { name: 'Comment', groups: [
      [tl('highlight', { big: true })],
      [tl('rect'), tl('draw')],
      [tl('text'), tbBtn('trash', 'Delete selected (Del)', () => deleteSelected())],
      [tbRow(tbField('Line', widthSel), tbColor('A', 'Pen color', color, (v) => { color = v; colorPick.set(v); }))],
    ] },
    { name: 'Fill & Sign', groups: [
      [tbBtn('sign', 'Sign', signatureDialog, { big: true }), formBtn],
      [tl('text'), tbBtn('image', 'Add Picture', insertImage)],
      [tbBtn('check', 'Add tick mark', () => { textSize = 16; setTool('text'); toast('Click where the tick should go, then type ✓ or X'); }, { text: 'Tick / Cross' })],
    ] },
    { name: 'Protect', groups: [
      [tl('redact', { big: true })],
      [tl('whiteout')],
    ] },
    { name: 'Convert', groups: [
      [tbBtn('download', 'Compress PDF: make the file smaller', compressDialog, { big: true, text: 'Compress PDF' })],
      [tbBtn('doc', 'PDF to Word', convertTo('docx', 'Word document'), { big: true, text: 'To Word' }),
        tbBtn('slides', 'PDF to PowerPoint', convertTo('pptx', 'PowerPoint'), { big: true, text: 'To PowerPoint' }),
        tbBtn('sheet', 'PDF to Excel', convertTo('xlsx', 'Excel'), { big: true, text: 'To Excel' }),
        tbBtn('image', 'PDF to images', convertTo('png', 'Images (PNG)'), { big: true, text: 'To Images' }),
        tbBtn('text', 'PDF to text', convertTo('txt', 'Plain text'), { big: true, text: 'To Text' })],
    ] },
    { name: 'View', groups: [
      [tl('pan'), tl('select')],
      [layoutBtn('single', 'pageSingle', 'Single page'), layoutBtn('double', 'pageDouble', 'Two pages')],
      [layoutBtn('book', 'book', 'Book view (cover alone)'), tbBtn('sidebar', 'Thumbnails panel', () => toggleThumbs())],
      [tbBtn('fit', 'Fit width', () => setZoom(fitWidth(), 'width')), tbBtn('fitPage', 'Fit page', () => setZoom(fitPage(), 'page'))],
      [tbBtn('pageSingle', 'Actual size', () => setZoom(1), { big: true, text: '100%' })],
      zoomGroup(),
      [tbBtn('fit', 'Read mode', () => toggleRead(), { big: true, text: 'Read Mode' }), tbBtn('fullscreen', 'Full screen', () => toggleFullscreen(), { big: true, text: 'Full Screen' })],
      [nightModeBtn()],
    ] },
  ]);
  formBtn.classList.add('tb-big');
  setTool('select');

  function getSelectedPage() { return selected && data.pages.find((p) => p.id === selected.pageId); }
  function getSelectedAnn() { const p = getSelectedPage(); return p && findAnn(p, selected.annId); }
  function deleteSelected() {
    const p = getSelectedPage();
    if (!p) return;
    p.annots = p.annots.filter((a) => a.id !== selected.annId);
    selected = null;
    renderAnnots(p);
    changed();
  }

  const onKey = (e) => {
    if (!root.isConnected || root.hidden || document.querySelector('dialog[open]')) return;
    if (e.target.closest?.('input, textarea, select, [contenteditable="true"]')) return;
    const mod = e.ctrlKey || e.metaKey;
    if (mod && e.key.toLowerCase() === 'z') { e.preventDefault(); e.shiftKey ? redo() : undo(); }
    else if (mod && e.key.toLowerCase() === 'y') { e.preventDefault(); redo(); }
    else if (mod && e.key.toLowerCase() === 's') { e.preventDefault(); frame.save(); }
    else if ((e.key === 'Delete' || e.key === 'Backspace') && selected) { e.preventDefault(); deleteSelected(); }
    else if (e.key === ' ' && !spacePan) { e.preventDefault(); spacePan = true; boxClass(); }
    else if (e.key === 'Home' && !mod) { e.preventDefault(); goToPage(0); }
    else if (e.key === 'End' && !mod) { e.preventDefault(); goToPage(data.pages.length - 1); }
    else if (e.key === 'Escape') { setTool('select'); if (selected) { const p = getSelectedPage(); selected = null; if (p) renderAnnots(p); } }
  };
  document.addEventListener('keydown', onKey);
  const onKeyUp = (e) => { if (e.key === ' ' && spacePan) { spacePan = false; boxClass(); } };
  document.addEventListener('keyup', onKeyUp);

  // ---------- go ----------
  buildThumbs();
  requestAnimationFrame(() => { setZoom(fitWidth(), 'width'); });
  let lastW = 0, lastH = 0;
  const ro = new ResizeObserver(debounce(() => {
    if (root.hidden || !pagesBox.clientWidth) return;
    if (Math.abs(pagesBox.clientWidth - lastW) < 8 && Math.abs(pagesBox.clientHeight - lastH) < 8) return;
    lastW = pagesBox.clientWidth; lastH = pagesBox.clientHeight;
    if (zoomMode === 'width') setZoom(fitWidth(), 'width');
    else if (zoomMode === 'page') setZoom(fitPage(), 'page');
  }, 250));
  ro.observe(pagesBox);

  return {
    flush: frame.flush,
    destroy() {
      io?.disconnect();
      ro.disconnect();
      document.removeEventListener('keydown', onKey);
      document.removeEventListener('keyup', onKeyUp);
      frame.destroy();
      pdf?.destroy();
    },
  };
}

function trimCanvas(c) {
  const ctx = c.getContext('2d');
  const { data, width, height } = ctx.getImageData(0, 0, c.width, c.height);
  let x0 = width, y0 = height, x1 = 0, y1 = 0;
  for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) if (data[(y * width + x) * 4 + 3] > 10) { if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y; }
  if (x1 <= x0 || y1 <= y0) return null;
  const out = document.createElement('canvas');
  out.width = x1 - x0 + 8; out.height = y1 - y0 + 8;
  out.getContext('2d').drawImage(c, x0 - 4, y0 - 4, out.width, out.height, 0, 0, out.width, out.height);
  return out.toDataURL('image/png');
}
