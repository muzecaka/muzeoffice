// Small shared helpers: DOM building, dialogs, toasts, file I/O.

const PROPS = new Set(['value', 'checked', 'disabled', 'selected', 'multiple', 'contentEditable', 'spellcheck', 'title', 'type']);

export function h(tag, attrs = {}, ...children) {
  const el = tag.includes(':')
    ? document.createElementNS('http://www.w3.org/2000/svg', tag.split(':')[1])
    : document.createElement(tag);
  for (const [k, v] of Object.entries(attrs || {})) {
    if (v == null || v === false) continue;
    if (k === 'class') el.setAttribute('class', v);
    else if (k === 'style' && typeof v === 'object') { for (const [sk, sv] of Object.entries(v)) if (sv != null && sv !== false) el.style[sk] = sv; }
    else if (k === 'html') el.innerHTML = v;
    else if (k.startsWith('on') && typeof v === 'function') el.addEventListener(k.slice(2).toLowerCase(), v);
    else if (k === 'dataset') Object.assign(el.dataset, v);
    else if (PROPS.has(k)) el[k] = v;
    else el.setAttribute(k, v === true ? '' : v);
  }
  append(el, children);
  return el;
}

function append(el, children) {
  for (const c of children.flat(Infinity)) {
    if (c == null || c === false) continue;
    el.append(c instanceof Node ? c : String(c));
  }
}

export const $ = (sel, root = document) => root.querySelector(sel);
export const $$ = (sel, root = document) => [...root.querySelectorAll(sel)];

export const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);

export function debounce(fn, ms) {
  let t;
  const d = (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); };
  d.flush = (...a) => { clearTimeout(t); fn(...a); };
  d.cancel = () => clearTimeout(t);
  return d;
}

export function escapeHtml(s) {
  return String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

// ---------- files ----------

export const extOf = (name = '') => (name.match(/\.([^.\/\\]+)$/)?.[1] || '').toLowerCase();
export const baseName = (name = '') => name.replace(/\.[^.\/\\]+$/, '') || 'Untitled';

const KIND_BY_EXT = {
  docx: 'doc', html: 'doc', htm: 'doc', txt: 'doc', md: 'doc', markdown: 'doc', rtf: 'doc',
  xlsx: 'sheet', xls: 'sheet', xlsm: 'sheet', csv: 'sheet', tsv: 'sheet', ods: 'sheet',
  pptx: 'slides',
  pdf: 'pdf',
  png: 'image', jpg: 'image', jpeg: 'image', gif: 'image', webp: 'image', bmp: 'image',
  mp4: 'video', m4v: 'video', mov: 'video', webm: 'video', mkv: 'video',
  mp3: 'audio', wav: 'audio', ogg: 'audio', oga: 'audio', opus: 'audio', m4a: 'audio', aac: 'audio', flac: 'audio',
};
export const fileKind = (name) => KIND_BY_EXT[extOf(name)] || null;

export const ACCEPT = {
  doc: '.docx,.html,.htm,.txt,.md',
  sheet: '.xlsx,.xls,.xlsm,.csv,.tsv,.ods',
  slides: '.pptx',
  pdf: '.pdf',
  image: 'image/*',
  video: 'video/*,.mp4,.mov,.webm,.mkv,.m4v',
  audio: 'audio/*,.mp3,.wav,.ogg,.oga,.opus,.m4a,.aac,.flac',
  any: '.docx,.html,.htm,.txt,.md,.xlsx,.xls,.xlsm,.csv,.tsv,.ods,.pptx,.pdf,image/*,video/*,audio/*,.mkv,.m4a,.flac',
};

/**
 * Opens the file picker. On desktop Chrome/Edge it uses the File System Access API so the
 * returned files carry a `handle`, letting "Save" write changes back to the original file.
 */
export async function pickFiles({ accept = ACCEPT.any, multiple = false } = {}) {
  const mobile = /Android|iPhone|iPad|Mobile/i.test(navigator.userAgent);
  if (window.showOpenFilePicker && !mobile && window.top === window.self) {
    try {
      const exts = [], mimes = {};
      for (const a of accept.split(',').map((x) => x.trim()).filter(Boolean)) {
        if (a.startsWith('.')) exts.push(a);
        else mimes[a] = [];
      }
      const types = [{ description: 'Supported files', accept: { ...(exts.length ? { 'application/octet-stream': exts } : {}), ...mimes } }];
      const handles = await window.showOpenFilePicker({ multiple, types, excludeAcceptAllOption: false });
      const files = [];
      for (const hd of handles) { const f = await hd.getFile(); try { Object.defineProperty(f, 'handle', { value: hd }); } catch { /* ignore */ } files.push(f); }
      return files;
    } catch (err) {
      if (err?.name === 'AbortError') return [];
      // Fall back to the classic picker below.
    }
  }
  return new Promise((resolve) => {
    const input = h('input', { type: 'file', accept, multiple, style: { display: 'none' } });
    input.addEventListener('change', () => { resolve([...input.files]); input.remove(); });
    input.addEventListener('cancel', () => { resolve([]); input.remove(); });
    document.body.append(input);
    input.click();
  });
}

export function readAs(file, how = 'arrayBuffer') {
  if (how === 'arrayBuffer' && file.arrayBuffer) return file.arrayBuffer();
  if (how === 'text' && file.text) return file.text();
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result);
    r.onerror = () => reject(r.error);
    if (how === 'dataURL') r.readAsDataURL(file);
    else if (how === 'text') r.readAsText(file);
    else r.readAsArrayBuffer(file);
  });
}

export function blobToDataURL(blob) { return readAs(blob, 'dataURL'); }

export function dataURLToBytes(dataUrl) {
  const b64 = dataUrl.split(',')[1] || '';
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

export function loadImage(src) {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('Could not load image'));
    img.src = src;
  });
}

export function sanitizeFileName(name) {
  return (name || 'Untitled').replace(/[\\/:*?"<>|]+/g, '_').trim() || 'Untitled';
}

export async function downloadBlob(blob, filename) {
  filename = sanitizeFileName(filename);
  const url = URL.createObjectURL(blob);
  const a = h('a', { href: url, download: filename, style: { display: 'none' } });
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
  toast(`Saved ${filename}`, 'success');
}

export const MIME = {
  pdf: 'application/pdf',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  ods: 'application/vnd.oasis.opendocument.spreadsheet',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  csv: 'text/csv',
  txt: 'text/plain',
  md: 'text/markdown',
  html: 'text/html',
  zip: 'application/zip',
  png: 'image/png',
  jpg: 'image/jpeg',
  webp: 'image/webp',
  mp4: 'video/mp4',
  webm: 'video/webm',
  mov: 'video/quicktime',
  mkv: 'video/x-matroska',
  mp3: 'audio/mpeg',
  wav: 'audio/wav',
  ogg: 'audio/ogg',
  m4a: 'audio/mp4',
  flac: 'audio/flac',
};

// ---------- UI feedback ----------

export function toast(message, type = 'info', ms = 3200) {
  const box = document.getElementById('toasts');
  if (!box) return;
  const t = h('div', { class: `toast toast-${type}`, role: 'status' }, message);
  box.append(t);
  requestAnimationFrame(() => t.classList.add('show'));
  const dismiss = () => { t.classList.remove('show'); setTimeout(() => t.remove(), 300); };
  setTimeout(dismiss, ms);
  return { dismiss };
}

export function busy(message = 'Working…') {
  const el = h('div', { class: 'busy' }, h('div', { class: 'busy-card' }, h('div', { class: 'spinner' }), h('div', { class: 'busy-msg' }, message)));
  document.body.append(el);
  return {
    update: (m) => { el.querySelector('.busy-msg').textContent = m; },
    close: () => el.remove(),
  };
}

/**
 * Shows a modal dialog. Resolves with the `value` of the clicked action,
 * or null when dismissed. `body` may be a Node, a string or a function(dialog) → Node.
 */
export function modal({ title, body, actions = [{ label: 'Close', value: null }], wide = false, onOpen }) {
  return new Promise((resolve) => {
    const dlg = h('dialog', { class: `modal${wide ? ' wide' : ''}` });
    let done = false;
    const finish = (v) => {
      if (done) return;
      done = true;
      dlg.close();
      dlg.remove();
      resolve(v);
    };
    const content = typeof body === 'function' ? body(dlg, finish) : body;
    dlg.append(
      h('div', { class: 'modal-head' }, h('h2', {}, title), h('button', { class: 'icon-btn', 'aria-label': 'Close', onclick: () => finish(null) }, '✕')),
      h('div', { class: 'modal-body' }, typeof content === 'string' ? h('p', {}, content) : content),
      actions.length ? h('div', { class: 'modal-actions' }, actions.map((a) =>
        h('button', {
          class: `btn ${a.primary ? 'btn-primary' : ''} ${a.danger ? 'btn-danger' : ''}`,
          onclick: () => finish(typeof a.value === 'function' ? a.value(dlg) : a.value),
        }, a.label))) : null,
    );
    dlg.addEventListener('cancel', (e) => { e.preventDefault(); finish(null); });
    document.body.append(dlg);
    dlg.showModal();
    onOpen?.(dlg);
  });
}

/**
 * Text prompt. With { rename: true } the box starts empty and shows the current name as a
 * placeholder; pressing ← / → (or Home / End) brings the current name back for editing.
 * Leaving it empty keeps the current name.
 */
export async function promptText(title, label, initial = '', { rename = false } = {}) {
  const input = h('input', { class: 'input', value: rename ? '' : initial, placeholder: rename ? initial : '', 'aria-label': label });
  if (rename) attachRenameKeys(input, initial);
  const res = await modal({
    title,
    body: h('label', { class: 'field' }, h('span', {}, label), input),
    actions: [{ label: 'Cancel', value: null }, { label: 'OK', primary: true, value: () => input.value }],
    onOpen: () => {
      input.focus();
      input.select();
      input.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); input.closest('dialog').querySelector('.btn-primary').click(); } });
    },
  });
  if (rename && res != null && !res.trim()) return initial;
  return res;
}

/** ← → Home End on an empty rename box restore the original text so it can be edited. */
export function attachRenameKeys(input, original) {
  input.addEventListener('keydown', (e) => {
    if (input.value || !['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(e.key)) return;
    e.preventDefault();
    input.value = typeof original === 'function' ? original() : original;
    const n = input.value.length;
    const pos = e.key === 'Home' ? 0 : e.key === 'ArrowLeft' ? Math.max(0, n - 1) : n;
    input.setSelectionRange(pos, pos);
  });
}

export function confirmBox(title, message, okLabel = 'OK', danger = false) {
  return modal({ title, body: message, actions: [{ label: 'Cancel', value: false }, { label: okLabel, primary: !danger, danger, value: true }] });
}

/** Simple dropdown menu anchored to a button. items: [{label, icon?, action, disabled?} | '-'] */
export function dropdown(anchor, items) {
  closeMenus();
  const menu = h('div', { class: 'menu', role: 'menu' }, items.map((it) => it === '-'
    ? h('div', { class: 'menu-sep' })
    : it.heading ? h('div', { class: 'menu-heading' }, it.heading)
    : h('button', {
      class: 'menu-item', role: 'menuitem', disabled: it.disabled,
      onclick: () => { closeMenus(); it.action(); },
    }, it.icon ? h('span', { class: 'mi-icon', html: it.icon }) : null, h('span', {}, it.label), it.hint ? h('span', { class: 'mi-hint' }, it.hint) : null)));
  document.body.append(menu);
  const r = anchor.getBoundingClientRect();
  const mw = menu.offsetWidth, mh = menu.offsetHeight;
  let left = Math.min(r.left, window.innerWidth - mw - 8);
  let top = r.bottom + 4;
  if (top + mh > window.innerHeight - 8) top = Math.max(8, r.top - mh - 4);
  menu.style.left = `${Math.max(8, left)}px`;
  menu.style.top = `${top}px`;
  setTimeout(() => document.addEventListener('pointerdown', outside, true));
  function outside(e) { if (!menu.contains(e.target)) closeMenus(); }
  menu._cleanup = () => document.removeEventListener('pointerdown', outside, true);
  return menu;
}

export function closeMenus() {
  for (const m of $$('.menu')) { m._cleanup?.(); m.remove(); }
}

export function formatDate(ts) {
  const d = new Date(ts);
  const now = new Date();
  if (d.toDateString() === now.toDateString()) return d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
  return d.toLocaleDateString([], { month: 'short', day: 'numeric', year: d.getFullYear() === now.getFullYear() ? undefined : 'numeric' });
}

export function clamp(v, lo, hi) { return Math.max(lo, Math.min(hi, v)); }

// ---------- stale build detection ----------
const CHUNK_ERR = /dynamically imported module|Importing a module script failed|error loading dynamically imported module|Unable to preload CSS/i;
export const isChunkError = (err) => CHUNK_ERR.test(String(err?.message || err || ''));
/** If err means this tab runs an outdated build, asks the app to reload into the new one. */
export function handleStale(err, file) {
  if (!isChunkError(err)) return false;
  window.dispatchEvent(new CustomEvent('muze:stale', { detail: { file } }));
  return true;
}
