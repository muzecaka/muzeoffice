// Presentation editor (PowerPoint-like): slides with text boxes, images, shapes, tables, themes and present mode.

import { h, uid, readAs, pickFiles, blobToDataURL, loadImage, dropdown, modal, toast, sanitizeFileName, clamp, debounce } from '../util.js';
import { icon } from '../icons.js';
import { editorFrame, tbBtn, tbSep, tbSelect, tbColor, tbRow, tbField } from './chrome.js';
import { THEMES, newDeck, newSlide, renderSlide, elementNode, deckToPptx, deckToPdf, slidesToCanvases, irToDeck, deckToIR, isEmptyBox } from './slides-render.js';
import { sanitizeHtml } from './word.js';

export const create = () => newDeck('clean');

export async function importFile(file) {
  const { readPptx } = await import('../convert/readers.js');
  const deck = irToDeck(await readPptx(await readAs(file)));
  for (const s of deck.slides) for (const e of s.elements) if (e.html) e.html = sanitizeHtml(e.html);
  return deck;
}

async function exportAs(deck, name, ext, onProgress) {
  const fname = `${sanitizeFileName(name)}.${ext}`;
  if (ext === 'pptx') return { blob: await deckToPptx(deck, name), name: fname };
  if (ext === 'pdf') return { blob: await deckToPdf(deck, { onProgress }), name: fname };
  if (ext === 'zip') {
    const JSZip = (await import('jszip')).default;
    const zip = new JSZip();
    const canvases = await slidesToCanvases(deck, { onProgress });
    for (let i = 0; i < canvases.length; i++) zip.file(`${sanitizeFileName(name)}-slide-${String(i + 1).padStart(2, '0')}.png`, await new Promise((r) => canvases[i].toBlob(r, 'image/png')));
    return { blob: await zip.generateAsync({ type: 'blob' }), name: `${sanitizeFileName(name)}-slides.zip` };
  }
  const W = await import('../convert/writers.js');
  const ir = await deckToIR(deck, name);
  const fn = { docx: W.writeDocx, xlsx: (x) => W.writeSpreadsheet(x, 'xlsx'), txt: W.writeTxt, html: W.writeHtml, md: W.writeMd }[ext];
  return { blob: await fn(ir), name: fname };
}

export const download = (record) => exportAs(record.data, record.name, 'pptx');

export async function mount(root, record, app) {
  const deck = record.data;
  deck.size ||= { width: 960, height: 540 };
  deck.slides ||= [];
  if (!deck.slides.length) deck.slides.push(newSlide(THEMES[deck.theme] || THEMES.clean));
  const W = deck.size.width, H = deck.size.height;
  let cur = 0;
  let selected = null; // element id
  let typing = null; // element id being text-edited
  let scale = 1;

  const thumbs = h('div', { class: 'thumbs', role: 'listbox', 'aria-label': 'Slides' });
  const holder = h('div', { class: 'stage-holder' });
  const stageWrap = h('div', { class: 'stage-wrap' }, holder);
  const notes = h('textarea', { class: 'notes', placeholder: 'Speaker notes…', 'aria-label': 'Speaker notes', style: { width: '100%', height: '70px', resize: 'vertical', border: '0', borderTop: '1px solid var(--border)', padding: '8px 12px', background: 'var(--surface)', fontSize: '13px' } });
  const center = h('div', { style: { display: 'grid', gridTemplateRows: '1fr auto', minHeight: '0', minWidth: '0' } }, stageWrap, notes);
  const sorter = h('div', { class: 'sorter', hidden: true, role: 'listbox', 'aria-label': 'Slide sorter' });
  center.append(sorter);
  const wrap = h('div', { class: 'slides-wrap' }, thumbs, center);
  const statusBar = h('div', { class: 'slide-status' });
  let view = 'normal'; // normal | sorter
  let zoomMode = 'fit'; // 'fit' or a number (1 = 100%)

  const presentBtn = h('button', { class: 'btn', onclick: () => present(cur) }, h('span', { html: icon('play', 16) }), h('span', { class: 'btn-text' }, 'Present'));
  const frame = editorFrame(root, record, app, {
    getData: () => deck,
    exports: [
      { label: 'PowerPoint', ext: 'pptx', run: () => exportAs(deck, record.name, 'pptx') },
      { label: 'PDF', ext: 'pdf', run: (p) => exportAs(deck, record.name, 'pdf', p) },
      { label: 'Images (PNG, zipped)', ext: 'zip', run: (p) => exportAs(deck, record.name, 'zip', p) },
      '-',
      { label: 'Word document (outline)', ext: 'docx', run: () => exportAs(deck, record.name, 'docx') },
      { label: 'Excel (slide text & tables)', ext: 'xlsx', run: () => exportAs(deck, record.name, 'xlsx') },
      { label: 'Web page', ext: 'html', run: () => exportAs(deck, record.name, 'html') },
      { label: 'Plain text', ext: 'txt', run: () => exportAs(deck, record.name, 'txt') },
    ],
    actions: [presentBtn],
  });
  frame.body.classList.add('slides-body');
  frame.body.append(wrap, statusBar);

  // ---------- history ----------
  const undoStack = [], redoStack = [];
  let lastSnap = JSON.stringify(deck);
  const commit = debounce(() => {
    const snap = JSON.stringify(deck);
    if (snap !== lastSnap) { undoStack.push(lastSnap); if (undoStack.length > 60) undoStack.shift(); redoStack.length = 0; lastSnap = snap; }
  }, 400);
  const changed = () => { commit(); frame.changed(); refreshThumb(); };
  const restore = (snap) => {
    const d = JSON.parse(snap);
    deck.slides = d.slides; deck.theme = d.theme; deck.size = d.size;
    lastSnap = snap;
    cur = clamp(cur, 0, deck.slides.length - 1);
    selected = null; typing = null;
    renderAll();
    frame.changed();
  };
  const undo = () => { commit.flush(); const s = undoStack.pop(); if (s) { redoStack.push(JSON.stringify(deck)); restore(s); } };
  const redo = () => { const s = redoStack.pop(); if (s) { undoStack.push(JSON.stringify(deck)); restore(s); } };

  const slide = () => deck.slides[cur];
  const elOf = (id) => slide().elements.find((e) => e.id === id);
  const theme = () => THEMES[deck.theme] || THEMES.clean;

  // ---------- thumbnails ----------
  function thumbNode(i) {
    const s = deck.slides[i];
    const fr = h('div', { class: 'frame' });
    const sl = renderSlide(s, deck);
    fr.append(sl);
    const node = h('div', { class: `thumb${i === cur ? ' active' : ''}`, draggable: true, role: 'option', 'aria-selected': String(i === cur), dataset: { i } }, h('div', { class: 'num' }, i + 1), fr);
    node.addEventListener('click', () => {
      if (view !== 'sorter') { go(i); return; }
      // In the sorter, only move the highlight (re-rendering would break double-click).
      cur = i;
      sorter.querySelectorAll('.thumb').forEach((t, j) => t.classList.toggle('active', j === i));
      syncStatus();
    });
    node.addEventListener('contextmenu', (e) => { e.preventDefault(); slideMenu(node, i); });
    node.addEventListener('dragstart', (e) => { e.dataTransfer.setData('text/slide', String(i)); e.dataTransfer.effectAllowed = 'move'; });
    node.addEventListener('dragover', (e) => { e.preventDefault(); node.classList.add('drag-over'); });
    node.addEventListener('dragleave', () => node.classList.remove('drag-over'));
    node.addEventListener('drop', (e) => {
      e.preventDefault();
      node.classList.remove('drag-over');
      const from = +e.dataTransfer.getData('text/slide');
      if (Number.isNaN(from) || from === i) return;
      const [s2] = deck.slides.splice(from, 1);
      deck.slides.splice(i, 0, s2);
      cur = i;
      renderAll();
      changed();
    });
    requestAnimationFrame(() => { const w = fr.clientWidth || 150; sl.style.transform = `scale(${w / W})`; });
    return node;
  }
  function renderThumbs() {
    thumbs.replaceChildren(...deck.slides.map((_, i) => thumbNode(i)),
      h('button', { class: 'btn', style: { margin: '4px 0 0 22px' }, onclick: () => addSlide('title-content') }, h('span', { html: icon('plus', 16) }), 'New slide'));
  }
  const refreshThumb = debounce(() => {
    const old = thumbs.querySelector(`.thumb[data-i="${cur}"]`);
    if (old) old.replaceWith(thumbNode(cur));
  }, 250);

  // ---------- stage ----------
  let slideEl = null;
  function fit() {
    const pad = 40;
    const aw = Math.max(200, stageWrap.clientWidth - pad), ah = Math.max(120, stageWrap.clientHeight - pad);
    scale = zoomMode === 'fit' ? Math.min(aw / W, ah / H, 2) : zoomMode;
    syncStatus?.();
    holder.style.width = `${W * scale}px`;
    holder.style.height = `${H * scale}px`;
    if (slideEl) slideEl.style.transform = `scale(${scale})`;
  }
  function renderStage() {
    slideEl = renderSlide(slide(), deck);
    slideEl.classList.add('editing');
    slideEl.style.transform = `scale(${scale})`;
    holder.replaceChildren(slideEl);
    notes.value = slide().notes || '';
    if (selected && !elOf(selected)) selected = null;
    paintSelection();
  }
  function renderAll() {
    renderThumbs();
    if (view === 'sorter') renderSorter();
    else { renderStage(); fit(); }
    updateToolbar();
    syncStatus?.();
  }
  function renderSorter() {
    sorter.replaceChildren(...deck.slides.map((_, i) => thumbNode(i)));
    sorter.querySelector('.thumb.active')?.scrollIntoView({ block: 'nearest' });
  }
  function setView(v) {
    endTyping();
    view = v;
    stageWrap.hidden = v === 'sorter';
    notes.hidden = v === 'sorter' || !showNotes;
    sorter.hidden = v !== 'sorter';
    wrap.classList.toggle('sorter-view', v === 'sorter');
    renderAll();
  }
  sorter.addEventListener('dblclick', (e) => { const t = e.target.closest('.thumb'); if (t) { cur = +t.dataset.i; setView('normal'); } });
  let showNotes = true;
  function toggleNotes() { showNotes = !showNotes; notes.hidden = view === 'sorter' || !showNotes; syncStatus(); requestAnimationFrame(fit); }
  function toggleThumbs() { wrap.classList.toggle('no-thumbs'); syncStatus(); requestAnimationFrame(fit); }
  function setZoom(z) { zoomMode = z === 'fit' ? 'fit' : Math.min(3, Math.max(0.25, Math.round(z * 100) / 100)); if (view === 'sorter') setView('normal'); fit(); }

  // ---- status bar (like WPS) ----
  const sbb = (ic, title, fn) => { const b = h('button', { class: 'sb-btn', title, 'aria-label': title, html: icon(ic, 16) }); b.addEventListener('click', fn); return b; };
  const slideInfo = h('span', { class: 'ds-stats' });
  const sbNotes = sbb('text', 'Notes', toggleNotes);
  const sbThumbs = sbb('sidebar', 'Slides panel', toggleThumbs);
  const sbNormal = sbb('slides', 'Normal view', () => setView('normal'));
  const sbSorter = sbb('pageDouble', 'Slide sorter', () => setView('sorter'));
  const sbFit = sbb('fit', 'Fit slide to window', () => setZoom('fit'));
  const zoomSlider = h('input', { type: 'range', min: '25', max: '300', step: '5', value: '100', class: 'sb-zoom', 'aria-label': 'Zoom' });
  const zoomPct = h('button', { class: 'sb-pct', title: 'Fit slide to window' }, 'Fit');
  zoomSlider.addEventListener('input', () => setZoom(+zoomSlider.value / 100));
  zoomPct.addEventListener('click', () => setZoom('fit'));
  statusBar.append(sbThumbs, h('span', { class: 'sb-sep' }), slideInfo, h('span', { class: 'sb-spacer' }),
    sbNotes, sbNormal, sbSorter, sbb('play', 'Present from current slide', () => present(cur)), h('span', { class: 'sb-sep' }),
    sbFit, sbb('zoomOut', 'Zoom out', () => setZoom(scale - 0.1)), zoomSlider, sbb('zoomIn', 'Zoom in', () => setZoom(scale + 0.1)), zoomPct);
  function syncStatus() {
    slideInfo.textContent = `Slide ${cur + 1} of ${deck.slides.length}`;
    sbNotes.classList.toggle('on', showNotes && view !== 'sorter');
    sbThumbs.classList.toggle('on', !wrap.classList.contains('no-thumbs'));
    sbNormal.classList.toggle('on', view === 'normal');
    sbSorter.classList.toggle('on', view === 'sorter');
    sbFit.classList.toggle('on', zoomMode === 'fit');
    zoomSlider.value = String(Math.round(scale * 100));
    zoomPct.textContent = zoomMode === 'fit' ? `Fit ${Math.round(scale * 100)}%` : `${Math.round(scale * 100)}%`;
    for (const [k, b] of Object.entries(viewBtns)) b.classList.toggle('on', k === view);
  }
  const viewBtns = {};
  function go(i) {
    endTyping();
    cur = clamp(i, 0, deck.slides.length - 1);
    selected = null;
    renderAll();
    thumbs.querySelector('.thumb.active')?.scrollIntoView({ block: 'nearest' });
  }

  function nodeOf(id) { return slideEl?.querySelector(`.el[data-id="${id}"]`); }
  function paintSelection() {
    slideEl?.querySelectorAll('.handle').forEach((x) => x.remove());
    slideEl?.querySelectorAll('.el.selected').forEach((x) => x.classList.remove('selected'));
    if (!selected) { updateToolbar(); return; }
    const n = nodeOf(selected);
    if (!n) return;
    n.classList.add('selected');
    if (typing !== selected) for (const pos of ['nw', 'ne', 'sw', 'se']) {
      const hd = h('div', { class: `handle ${pos}`, dataset: { pos } });
      hd.style.transform = `scale(${1 / scale})`;
      n.append(hd);
    }
    updateToolbar();
  }
  function syncNode(el) {
    const n = nodeOf(el.id);
    if (!n) return;
    const fresh = elementNode(el);
    if (typing === el.id) return;
    n.replaceWith(fresh);
    paintSelection();
  }

  // ---------- pointer: select / move / resize ----------
  holder.addEventListener('pointerdown', (e) => {
    const handle = e.target.closest('.handle');
    const node = e.target.closest('.el');
    if (typing && node?.dataset.id === typing) return; // let the caret move
    endTyping();
    if (!node) { selected = null; paintSelection(); return; }
    const el = elOf(node.dataset.id);
    if (!el) return;
    selected = el.id;
    paintSelection();
    e.preventDefault();
    const sx = e.clientX, sy = e.clientY;
    const start = { x: el.x, y: el.y, w: el.w, h: el.h };
    const pos = handle?.dataset.pos;
    let moved = false;
    const move = (ev) => {
      const dx = (ev.clientX - sx) / scale, dy = (ev.clientY - sy) / scale;
      if (Math.abs(dx) + Math.abs(dy) > 1) moved = true;
      if (!pos) { el.x = Math.round(start.x + dx); el.y = Math.round(start.y + dy); }
      else {
        const keep = ev.shiftKey && el.type === 'image';
        let nx = start.x, ny = start.y, nw = start.w, nh = start.h;
        if (pos.includes('e')) nw = start.w + dx;
        if (pos.includes('w')) { nw = start.w - dx; nx = start.x + dx; }
        if (pos.includes('s')) nh = start.h + dy;
        if (pos.includes('n')) { nh = start.h - dy; ny = start.y + dy; }
        if (keep || el.type === 'image') { const k = nw / start.w; nh = start.h * k; if (pos.includes('n')) ny = start.y + start.h - nh; }
        if (nw >= 20) { el.w = Math.round(nw); el.x = Math.round(nx); }
        if (nh >= 16) { el.h = Math.round(nh); el.y = Math.round(ny); }
      }
      const n = nodeOf(el.id);
      Object.assign(n.style, { left: `${el.x}px`, top: `${el.y}px`, width: `${el.w}px`, height: `${el.h}px` });
    };
    const up = () => {
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', up);
      if (moved) changed();
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', up);
  });

  holder.addEventListener('dblclick', (e) => {
    const node = e.target.closest('.el');
    if (!node) return;
    const el = elOf(node.dataset.id);
    if (el && (el.type === 'text' || el.type === 'shape')) startTyping(el, true);
    if (el?.type === 'table') editTable(el);
  });

  function startTyping(el, placeCaret = false) {
    typing = el.id;
    selected = el.id;
    const n = nodeOf(el.id);
    const tx = n.querySelector('.tx');
    n.classList.add('typing');
    tx.contentEditable = 'true';
    paintSelection();
    tx.focus();
    if (placeCaret || true) {
      const r = document.createRange();
      r.selectNodeContents(tx);
      r.collapse(false);
      getSelection().removeAllRanges();
      getSelection().addRange(r);
    }
    tx.addEventListener('input', () => { el.html = tx.innerHTML; if (el.placeholder) tx.classList.toggle('is-empty', isEmptyBox(tx)); changed(); });
  }
  function endTyping() {
    if (!typing) return;
    const el = elOf(typing);
    const n = nodeOf(typing);
    const tx = n?.querySelector('.tx');
    typing = null;
    if (el && tx) {
      el.html = tx.innerHTML;
      tx.contentEditable = 'false';
      n.classList.remove('typing');
      changed();
    }
    paintSelection();
  }

  // ---------- operations ----------
  function addElement(el) {
    endTyping();
    el.id = uid();
    slide().elements.push(el);
    selected = el.id;
    renderStage();
    changed();
    return el;
  }
  function addSlide(layout) {
    endTyping();
    deck.slides.splice(cur + 1, 0, newSlide(theme(), layout, deck.size));
    cur++;
    selected = null;
    renderAll();
    changed();
  }
  function duplicateSlide(i = cur) {
    const c = structuredClone(deck.slides[i]);
    c.id = uid();
    c.elements.forEach((e) => { e.id = uid(); });
    deck.slides.splice(i + 1, 0, c);
    cur = i + 1;
    renderAll();
    changed();
  }
  function deleteSlide(i = cur) {
    if (deck.slides.length === 1) { toast('A presentation needs at least one slide'); return; }
    deck.slides.splice(i, 1);
    cur = clamp(cur > i ? cur - 1 : cur, 0, deck.slides.length - 1);
    selected = null;
    renderAll();
    changed();
  }
  function slideMenu(anchor, i) {
    dropdown(anchor, [
      { label: 'Duplicate slide', icon: icon('copy', 16), action: () => duplicateSlide(i) },
      { label: 'Move up', icon: icon('up', 16), disabled: i === 0, action: () => { const [s] = deck.slides.splice(i, 1); deck.slides.splice(i - 1, 0, s); cur = i - 1; renderAll(); changed(); } },
      { label: 'Move down', icon: icon('down', 16), disabled: i === deck.slides.length - 1, action: () => { const [s] = deck.slides.splice(i, 1); deck.slides.splice(i + 1, 0, s); cur = i + 1; renderAll(); changed(); } },
      '-',
      { label: 'Delete slide', icon: icon('trash', 16), action: () => deleteSlide(i) },
    ]);
  }
  function deleteSelected() {
    if (!selected) return;
    slide().elements = slide().elements.filter((e) => e.id !== selected);
    selected = null;
    renderStage();
    changed();
  }
  function patchSelected(patch) {
    const el = selected && elOf(selected);
    if (!el) { toast('Select a box on the slide first'); return; }
    Object.assign(el, patch);
    syncNode(el);
    changed();
  }

  // Formatting applies to the selected text while typing, or to the whole box otherwise.
  function format(cmd, val, boxPatch) {
    if (typing) {
      document.execCommand('styleWithCSS', false, cmd === 'foreColor');
      document.execCommand(cmd, false, val);
      document.execCommand('styleWithCSS', false, false);
      const el = elOf(typing);
      el.html = nodeOf(typing).querySelector('.tx').innerHTML;
      changed();
    } else if (boxPatch) {
      const el = selected && elOf(selected);
      if (!el) { toast('Select a box on the slide first'); return; }
      if (el.type === 'text' || el.type === 'shape' || el.type === 'table') {
        const p = typeof boxPatch === 'function' ? boxPatch(el) : boxPatch;
        if (p.html !== undefined || cmd === 'bold' || cmd === 'italic' || cmd === 'underline' || cmd === 'foreColor') {
          // Strip inline overrides so the box-level style shows.
          if (cmd === 'foreColor') el.html = (el.html || '').replace(/color:[^;"]+;?/g, '');
        }
        Object.assign(el, p);
        syncNode(el);
        changed();
      }
    }
  }

  async function insertImage() {
    const [f] = await pickFiles({ accept: 'image/*' });
    if (!f) return;
    const src = await blobToDataURL(f);
    const img = await loadImage(src);
    const k = Math.min(1, (W * 0.6) / img.naturalWidth, (H * 0.6) / img.naturalHeight);
    const w = img.naturalWidth * k, hh = img.naturalHeight * k;
    addElement({ type: 'image', src, x: Math.round((W - w) / 2), y: Math.round((H - hh) / 2), w: Math.round(w), h: Math.round(hh) });
  }

  async function editTable(el) {
    const ta = h('textarea', { class: 'input', style: { height: '200px', fontFamily: 'Consolas, monospace', padding: '8px' } }, (el?.rows || [['Header 1', 'Header 2', 'Header 3'], ['', '', ''], ['', '', '']]).map((r) => r.join(' | ')).join('\n'));
    const res = await modal({
      title: el ? 'Edit table' : 'Insert table',
      body: h('div', {}, h('p', {}, 'One row per line. Separate cells with a vertical bar ( | ). The first row is the header.'), ta),
      actions: [{ label: 'Cancel', value: null }, { label: el ? 'Update' : 'Insert', primary: true, value: () => ta.value }],
    });
    if (res == null) return;
    const rows = res.split('\n').filter((l) => l.trim()).map((l) => l.split('|').map((c) => c.trim()));
    const cols = Math.max(1, ...rows.map((r) => r.length));
    rows.forEach((r) => { while (r.length < cols) r.push(''); });
    if (el) { el.rows = rows; syncNode(el); changed(); }
    else addElement({ type: 'table', rows, x: 80, y: 140, w: W - 160, h: Math.min(H - 180, rows.length * 34 + 10), fontSize: 16, color: theme().text });
  }

  function applyTheme(key) {
    const old = theme();
    const t = THEMES[key];
    deck.theme = key;
    for (const s of deck.slides) {
      if (!s.bg || s.bg === old.bg) s.bg = t.bg;
      for (const e of s.elements) {
        if (e.type !== 'text' && e.type !== 'table') continue;
        if (e.color === old.title) e.color = t.title;
        else if (e.color === old.text || !e.color) e.color = t.text;
        else if (e.color === old.accent) e.color = t.accent;
        if (!e.font || e.font === old.font) e.font = t.font;
      }
    }
    renderAll();
    changed();
  }

  // ---------- toolbar ----------
  const newBtn = tbBtn('plus', 'New slide', () => dropdown(newBtn, [
    { label: 'Title slide', action: () => addSlide('title') },
    { label: 'Title and content', action: () => addSlide('title-content') },
    { label: 'Two columns', action: () => addSlide('two-col') },
    { label: 'Section header', action: () => addSlide('section') },
    { label: 'Blank', action: () => addSlide('blank') },
  ]), { text: 'New Slide' });
  const shapeBtn = tbBtn('square', 'Shapes', () => dropdown(shapeBtn, [
    { label: 'Rectangle', icon: icon('square', 16), action: () => addElement({ type: 'shape', shape: 'rect', x: 380, y: 200, w: 200, h: 120, fill: theme().accent, color: '#ffffff', html: '', fontSize: 20, align: 'center', valign: 'middle' }) },
    { label: 'Rounded rectangle', icon: icon('square', 16), action: () => addElement({ type: 'shape', shape: 'round', x: 380, y: 200, w: 200, h: 120, fill: theme().accent, color: '#ffffff', html: '', fontSize: 20, align: 'center', valign: 'middle' }) },
    { label: 'Ellipse', icon: icon('circle', 16), action: () => addElement({ type: 'shape', shape: 'ellipse', x: 400, y: 190, w: 160, h: 160, fill: theme().accent, color: '#ffffff', html: '', fontSize: 20, align: 'center', valign: 'middle' }) },
    { label: 'Line', icon: icon('line', 16), action: () => addElement({ type: 'shape', shape: 'rect', x: 280, y: 270, w: 400, h: 4, fill: theme().text, html: '' }) },
  ]));
  const sizeSel = tbSelect([12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 48, 60, 72, 96].map(String), 'Font size', (v) => {
    if (typing) {
      document.execCommand('fontSize', false, '7');
      const tx = nodeOf(typing).querySelector('.tx');
      tx.querySelectorAll('font[size="7"]').forEach((f) => { const sp = h('span', { style: { fontSize: `${v}px` } }); sp.append(...f.childNodes); f.replaceWith(sp); });
      elOf(typing).html = tx.innerHTML;
      changed();
    } else patchSelected({ fontSize: +v, html: (elOf(selected)?.html || '').replace(/font-size:[^;"]+;?/g, '') });
  }, '24');
  const themeSel = tbSelect(Object.entries(THEMES).map(([value, t]) => ({ value, label: `Theme: ${t.name}` })), 'Theme', applyTheme, deck.theme || 'clean');
  const textColor = tbColor('A', 'Font color', '#1f2328', (v) => format('foreColor', v, { color: v }));
  const fillColor = tbColor(icon('palette', 16), 'Shape fill', '#4f46e5', (v) => patchSelected({ fill: v }));
  const bgColor = tbColor(icon('image', 16), 'Background', '#ffffff', (v) => { slide().bg = v; renderStage(); changed(); });
  const valignBtn = tbBtn('alignJ', 'Vertical align', () => dropdown(valignBtn, [
    { label: 'Top', action: () => patchSelected({ valign: 'top' }) },
    { label: 'Middle', action: () => patchSelected({ valign: 'middle' }) },
    { label: 'Bottom', action: () => patchSelected({ valign: 'bottom' }) },
  ]));
  const bBtn = h('button', { class: 'tb', title: 'Bold', 'aria-label': 'Bold', style: { fontWeight: 800 } }, 'B');
  const iBtn = h('button', { class: 'tb', title: 'Italic', 'aria-label': 'Italic', style: { fontStyle: 'italic', fontFamily: 'Georgia,serif' } }, 'I');
  const uBtn = h('button', { class: 'tb', title: 'Underline', 'aria-label': 'Underline', style: { textDecoration: 'underline' } }, 'U');
  for (const [b, cmd] of [[bBtn, 'bold'], [iBtn, 'italic'], [uBtn, 'underline']]) {
    b.addEventListener('mousedown', (e) => e.preventDefault());
    b.addEventListener('click', () => {
      if (typing) format(cmd);
      else if (cmd === 'bold') format('bold', null, (el) => ({ bold: !el.bold }));
      else {
        const el = selected && elOf(selected);
        if (!el?.html) return;
        const tag = cmd === 'italic' ? 'i' : 'u';
        const re = new RegExp(`^<${tag}>([\\s\\S]*)</${tag}>$`);
        el.html = re.test(el.html) ? el.html.replace(re, '$1') : `<${tag}>${el.html}</${tag}>`;
        syncNode(el); changed();
      }
    });
  }

  const addTextBox = () => { const el = addElement({ type: 'text', x: 280, y: 220, w: 400, h: 80, html: '<div>Text</div>', fontSize: 24, color: theme().text, font: theme().font, valign: 'top' }); startTyping(el); document.execCommand('selectAll'); };
  const bulletsToggle = () => {
    if (typing) format('insertUnorderedList');
    else { const el = selected && elOf(selected); if (!el?.html) return; const isList = /^<ul>/.test(el.html); el.html = isList ? el.html.replace(/<\/?ul>/g, '').replace(/<li[^>]*>/g, '<div>').replace(/<\/li>/g, '</div>') : `<ul>${el.html.replace(/<div[^>]*>/g, '<li>').replace(/<\/div>/g, '</li>')}</ul>`; if (!/<li>/.test(el.html)) el.html = `<ul><li>${el.html.replace(/<\/?ul>/g, '')}</li></ul>`; syncNode(el); changed(); }
  };
  const bringFront = () => { const el = selected && elOf(selected); if (!el) { toast('Select a box on the slide first'); return; } slide().elements = [...slide().elements.filter((e) => e !== el), el]; renderStage(); changed(); };
  const sendBack = () => { const el = selected && elOf(selected); if (!el) { toast('Select a box on the slide first'); return; } slide().elements = [el, ...slide().elements.filter((e) => e !== el)]; renderStage(); changed(); };
  const centerOn = (axis) => { const el = selected && elOf(selected); if (!el) { toast('Select a box on the slide first'); return; } if (axis === 'x') el.x = Math.round((W - el.w) / 2); else el.y = Math.round((H - el.h) / 2); syncNode(el); changed(); };
  const duplicateBox = () => { const el = selected && elOf(selected); if (!el) { toast('Select a box on the slide first'); return; } const c = structuredClone(el); c.x += 20; c.y += 20; addElement(c); };
  const bgAll = () => { const bg = slide().bg; deck.slides.forEach((s) => { s.bg = bg; }); renderAll(); changed(); toast('Background applied to all slides'); };
  newBtn.classList.add('tb-big');
  shapeBtn.classList.add('tb-big');
  const themeBtn = (key, t) => {
    const b = tbBtn(null, `Theme: ${t.name}`, () => applyTheme(key), { text: t.name });
    b.prepend(h('span', { style: { width: '18px', height: '18px', borderRadius: '4px', background: t.bg, border: `3px solid ${t.accent}`, flex: 'none' } }));
    return b;
  };
  const themeKeys = Object.entries(THEMES);

  frame.ribbon([
    { name: 'Home', groups: [
      [tbBtn('undo', 'Undo (Ctrl+Z)', undo), tbBtn('redo', 'Redo (Ctrl+Y)', redo)],
      [newBtn, tbBtn('copy', 'Duplicate slide', () => duplicateSlide()), tbBtn('trash', 'Delete slide', () => deleteSlide())],
      [tbRow(tbField('Size', sizeSel)), tbRow(bBtn, iBtn, uBtn, textColor)],
      [tbRow(tbBtn('alignL', 'Align left', () => format('justifyLeft', null, { align: 'left' }), { noLabel: true }),
        tbBtn('alignC', 'Center', () => format('justifyCenter', null, { align: 'center' }), { noLabel: true }),
        tbBtn('alignR', 'Align right', () => format('justifyRight', null, { align: 'right' }), { noLabel: true })),
      tbRow(tbBtn('list', 'Bullets', bulletsToggle), valignBtn)],
      [fillColor, tbBtn('trash', 'Delete selected box (Del)', deleteSelected, { text: 'Delete box' })],
    ] },
    { name: 'Insert', groups: [
      [tbBtn('plus', 'New slide (title and content)', () => addSlide('title-content'), { big: true, text: 'New Slide' })],
      [tbBtn('text', 'Text box', addTextBox, { big: true, text: 'Text Box' }), tbBtn('image', 'Picture', insertImage, { big: true }), shapeBtn, tbBtn('table', 'Table', () => editTable(null), { big: true })],
      [tbBtn('sign', 'Signature: draw, type or upload your signature', async () => {
        const { getSignature } = await import('../lib/signature.js');
        const sig = await getSignature();
        if (!sig) return;
        const img = await loadImage(sig);
        const w = 240, hh = Math.round((img.naturalHeight / img.naturalWidth) * w);
        addElement({ type: 'image', src: sig, x: W - w - 60, y: H - hh - 50, w, h: hh });
        toast('Signature added. Drag to move; drag a corner to resize.', 'success');
      }, { big: true, text: 'Signature' })],
    ] },
    { name: 'Design', groups: [
      [...themeKeys.slice(0, 2).map(([k, t]) => themeBtn(k, t))],
      [...themeKeys.slice(2, 4).map(([k, t]) => themeBtn(k, t))],
      [...themeKeys.slice(4, 6).map(([k, t]) => themeBtn(k, t))],
      [bgColor, tbBtn('image', 'Apply background to all slides', bgAll, { text: 'Apply to all' })],
    ] },
    { name: 'Arrange', groups: [
      [tbBtn('bringFront', 'Bring to front', bringFront), tbBtn('sendBack', 'Send to back', sendBack)],
      [tbBtn('alignC', 'Center horizontally on slide', () => centerOn('x'), { text: 'Center across' }), tbBtn('alignJ', 'Center vertically on slide', () => centerOn('y'), { text: 'Center down' })],
      [tbBtn('copy', 'Duplicate box (Ctrl+D)', duplicateBox), tbBtn('trash', 'Delete box (Del)', deleteSelected)],
    ] },
    { name: 'View', groups: [
      [(viewBtns.normal = tbBtn('slides', 'Normal view', () => setView('normal'), { big: true, text: 'Normal' })), (viewBtns.sorter = tbBtn('pageDouble', 'Slide sorter', () => setView('sorter'), { big: true, text: 'Slide Sorter' }))],
      [tbBtn('text', 'Notes', toggleNotes), tbBtn('sidebar', 'Slides panel', toggleThumbs)],
      [tbBtn('fit', 'Fit slide to window', () => setZoom('fit'), { big: true, text: 'Fit Slide' })],
      [tbBtn('zoomIn', 'Zoom in', () => setZoom(scale + 0.1)), tbBtn('zoomOut', 'Zoom out', () => setZoom(scale - 0.1))],
      [tbBtn('pageSingle', 'Actual size', () => setZoom(1), { big: true, text: '100%' })],
    ] },
    { name: 'Slide Show', groups: [
      [tbBtn('play', 'From beginning (F5)', () => present(0), { big: true, text: 'From Beginning' }), tbBtn('play', 'From current slide (Shift+F5)', () => present(cur), { big: true, text: 'From Current' })],
    ] },
  ]);

  function updateToolbar() {
    const el = selected && elOf(selected);
    if (el?.fontSize) {
      const v = String(Math.round(el.fontSize));
      if (![...sizeSel.options].some((o) => o.value === v)) sizeSel.append(h('option', { value: v }, v));
      sizeSel.value = v;
    }
    if (el?.color) textColor.set(el.color);
    if (el?.fill) fillColor.set(el.fill);
    bgColor.set(slide()?.bg || '#ffffff');
    bBtn.classList.toggle('on', !!el?.bold);
  }

  notes.addEventListener('input', () => { slide().notes = notes.value; frame.changed(); commit(); });

  // ---------- keyboard ----------
  const onKey = (e) => {
    if (!root.isConnected || root.hidden || document.querySelector('dialog[open]') || document.querySelector('.present')) return;
    const inField = e.target.closest?.('input, textarea, select, [contenteditable="true"]');
    const mod = e.ctrlKey || e.metaKey;
    if (mod && e.key.toLowerCase() === 's') { e.preventDefault(); frame.save(); return; }
    if (e.key === 'Escape' && typing) { endTyping(); return; }
    if (inField) return;
    if (mod && e.key.toLowerCase() === 'z') { e.preventDefault(); e.shiftKey ? redo() : undo(); }
    else if (mod && e.key.toLowerCase() === 'y') { e.preventDefault(); redo(); }
    else if (mod && e.key.toLowerCase() === 'd' && selected) { e.preventDefault(); const c = structuredClone(elOf(selected)); c.x += 20; c.y += 20; addElement(c); }
    else if ((e.key === 'Delete' || e.key === 'Backspace') && selected) { e.preventDefault(); deleteSelected(); }
    else if (e.key === 'Enter' && selected) { const el = elOf(selected); if (el.type === 'text' || el.type === 'shape') { e.preventDefault(); startTyping(el); } }
    else if (e.key.startsWith('Arrow') && selected) {
      e.preventDefault();
      const el = elOf(selected);
      const d = e.shiftKey ? 10 : 1;
      if (e.key === 'ArrowLeft') el.x -= d; if (e.key === 'ArrowRight') el.x += d;
      if (e.key === 'ArrowUp') el.y -= d; if (e.key === 'ArrowDown') el.y += d;
      syncNode(el); changed();
    } else if ((e.key === 'PageDown' || e.key === 'ArrowDown') && !selected) { e.preventDefault(); go(cur + 1); }
    else if ((e.key === 'PageUp' || e.key === 'ArrowUp') && !selected) { e.preventDefault(); go(cur - 1); }
    else if (e.key === 'F5') { e.preventDefault(); present(e.shiftKey ? cur : 0); }
  };
  document.addEventListener('keydown', onKey);

  // Paste images directly onto the slide.
  const onPaste = async (e) => {
    if (!root.isConnected || root.hidden || typing || e.target.closest?.('input, textarea, [contenteditable="true"]')) return;
    const f = [...(e.clipboardData?.files || [])].find((x) => x.type.startsWith('image/'));
    if (!f) return;
    e.preventDefault();
    const src = await blobToDataURL(f);
    const img = await loadImage(src);
    const k = Math.min(1, (W * 0.6) / img.naturalWidth, (H * 0.6) / img.naturalHeight);
    addElement({ type: 'image', src, x: Math.round((W - img.naturalWidth * k) / 2), y: Math.round((H - img.naturalHeight * k) / 2), w: Math.round(img.naturalWidth * k), h: Math.round(img.naturalHeight * k) });
  };
  document.addEventListener('paste', onPaste);

  // ---------- present mode ----------
  function present(start = 0) {
    endTyping();
    let i = start;
    const box = h('div', { class: 'present', tabindex: 0 });
    const hint = h('div', { class: 'present-hint' }, '← → to navigate · Esc to exit');
    const show = () => {
      const s = renderSlide(deck.slides[i], deck);
      const k = Math.min(window.innerWidth / W, window.innerHeight / H);
      s.style.transform = `scale(${k})`;
      s.style.flex = 'none';
      const holderP = h('div', { style: { width: `${W * k}px`, height: `${H * k}px`, overflow: 'hidden', position: 'relative' } }, s);
      s.style.position = 'absolute'; s.style.left = '0'; s.style.top = '0'; s.style.transformOrigin = '0 0';
      box.replaceChildren(holderP);
    };
    const next = () => { if (i < deck.slides.length - 1) { i++; show(); } else close(); };
    const prev = () => { if (i > 0) { i--; show(); } };
    const key = (e) => {
      if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter'].includes(e.key)) { e.preventDefault(); next(); }
      else if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace'].includes(e.key)) { e.preventDefault(); prev(); }
      else if (e.key === 'Escape') close();
      else if (e.key === 'Home') { i = 0; show(); }
      else if (e.key === 'End') { i = deck.slides.length - 1; show(); }
    };
    const close = () => {
      document.removeEventListener('keydown', key, true);
      window.removeEventListener('resize', show);
      if (document.fullscreenElement) document.exitFullscreen().catch(() => {});
      box.remove(); hint.remove();
    };
    let tx0 = null;
    box.addEventListener('click', (e) => { if (e.clientX < window.innerWidth / 3) prev(); else next(); });
    box.addEventListener('touchstart', (e) => { tx0 = e.touches[0].clientX; }, { passive: true });
    box.addEventListener('touchend', (e) => { if (tx0 == null) return; const dx = e.changedTouches[0].clientX - tx0; if (Math.abs(dx) > 40) { dx < 0 ? next() : prev(); e.preventDefault(); } tx0 = null; });
    document.addEventListener('keydown', key, true);
    window.addEventListener('resize', show);
    document.addEventListener('fullscreenchange', function fs() { if (!document.fullscreenElement && box.isConnected) { document.removeEventListener('fullscreenchange', fs); close(); } });
    document.body.append(box, hint);
    box.requestFullscreen?.().catch(() => {});
    show();
    box.focus();
  }

  // ---------- go ----------
  renderAll();
  const ro = new ResizeObserver(() => fit());
  ro.observe(stageWrap);

  return {
    flush: () => { endTyping(); commit.flush(); return frame.flush(); },
    destroy() {
      endTyping();
      ro.disconnect();
      document.removeEventListener('keydown', onKey);
      document.removeEventListener('paste', onPaste);
      frame.destroy();
    },
  };
}
