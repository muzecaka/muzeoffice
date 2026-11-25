// Shared editor frame: top bar (back, name, save status, actions) + toolbar helpers + autosave.

import { h, debounce, dropdown, toast, busy, downloadBlob, handleStale } from '../util.js';
import { icon } from '../icons.js';

const META = {
  doc: { icon: 'doc', cls: 'k-doc' },
  sheet: { icon: 'sheet', cls: 'k-sheet' },
  slides: { icon: 'slides', cls: 'k-slides' },
  pdf: { icon: 'pdf', cls: 'k-pdf' },
};

/**
 * Builds the editor frame.
 * opts.exports: [{ label, ext, run: () => Promise<{blob, name}> }] shown in the Download menu.
 * opts.actions: extra topbar Nodes.
 */
export function editorFrame(root, record, app, { getData, exports = [], actions = [], onRename } = {}) {
  const meta = META[record.kind];
  const status = h('span', { class: 'save-status' }, 'All changes saved');
  const nameInput = h('input', { class: 'doc-name', value: record.name, 'aria-label': 'File name', spellcheck: false });
  nameInput.addEventListener('change', () => {
    record.name = nameInput.value.trim() || 'Untitled';
    nameInput.value = record.name;
    document.title = `${record.name} – MuzeOffice`;
    onRename?.(record.name);
    persist.flush();
  });
  nameInput.addEventListener('keydown', (e) => { if (e.key === 'Enter') nameInput.blur(); });

  let dirty = false;
  const persist = debounce(async () => {
    try {
      record.data = await getData();
      await app.save(record);
      dirty = false;
      status.textContent = 'All changes saved';
    } catch (err) {
      console.error(err);
      status.textContent = 'Save failed';
      toast(`Could not save: ${err.message}`, 'error');
    }
  }, 700);

  const changed = () => { dirty = true; status.textContent = 'Saving…'; persist(); };

  const runExport = async (ex) => {
    const b = busy(`Exporting ${ex.label}…`);
    try {
      const { blob, name } = await ex.run((m) => b.update(m));
      await downloadBlob(blob, name);
    } catch (err) {
      console.error(err);
      if (!handleStale(err)) toast(`Export failed: ${err.message}`, 'error', 6000);
    } finally { b.close(); }
  };

  const dlBtn = h('button', { class: 'btn btn-primary' }, h('span', { html: icon('download', 16) }), h('span', {}, 'Download'));
  dlBtn.addEventListener('click', () => dropdown(dlBtn, [
    { heading: 'Save a copy as' },
    ...exports.map((ex) => (ex === '-' ? '-' : { label: ex.label, hint: `.${ex.ext}`, action: () => runExport(ex) })),
  ]));

  const topbar = h('div', { class: 'topbar' },
    h('button', { class: 'icon-btn', title: 'Home', 'aria-label': 'Home', html: icon('back', 20), onclick: async () => { await persist.flush(); app.home(); } }),
    h('div', { class: `app-badge ${meta.cls}`, html: icon(meta.icon, 17) }),
    nameInput,
    status,
    h('div', { class: 'spacer' }),
    ...actions,
    dlBtn,
  );
  const toolbar = h('div', { class: 'toolbar', role: 'toolbar' });
  const body = h('div', { class: 'editor-body' });
  root.append(topbar, toolbar, body);

  const beforeUnload = (e) => { if (dirty) { persist.flush(); e.preventDefault(); } };
  window.addEventListener('beforeunload', beforeUnload);

  return {
    topbar, toolbar, body, changed, status,
    flush: () => (dirty ? persist.flush() : undefined),
    destroy: () => { window.removeEventListener('beforeunload', beforeUnload); if (dirty) persist.flush(); },
    runExport,
  };
}

// ---------- toolbar building blocks ----------

export function tbBtn(ic, title, onclick, { text, cls = '' } = {}) {
  const b = h('button', { class: `tb ${cls}`, title, 'aria-label': title, type: 'button' });
  b.innerHTML = ic ? icon(ic, 18) : '';
  if (text) b.append(h('span', { class: ic ? 'tb-label' : '' }, text));
  // Keep focus (and the text selection) inside the editor.
  b.addEventListener('mousedown', (e) => e.preventDefault());
  b.addEventListener('click', onclick);
  return b;
}

export function tbText(label, title, onclick, style = {}) {
  const b = h('button', { class: 'tb', title, 'aria-label': title, type: 'button', style }, label);
  b.addEventListener('mousedown', (e) => e.preventDefault());
  b.addEventListener('click', onclick);
  return b;
}

export const tbSep = () => h('div', { class: 'sep' });

export function tbSelect(options, title, onchange, value) {
  const s = h('select', { class: 'tb-select', title, 'aria-label': title },
    options.map((o) => (typeof o === 'string' ? h('option', { value: o }, o) : h('option', { value: o.value }, o.label))));
  if (value != null) s.value = value;
  s.addEventListener('change', () => onchange(s.value));
  return s;
}

export function tbColor(label, title, initial, oninput) {
  const swatch = h('span', { class: 'swatch', style: { background: initial } });
  const input = h('input', { type: 'color', value: initial, 'aria-label': title });
  const wrap = h('label', { class: 'tb tb-color', title }, h('span', { style: { fontWeight: 700, fontSize: '14px', marginBottom: '3px' }, html: label }), swatch, input);
  wrap.addEventListener('mousedown', (e) => { if (e.target !== input) e.preventDefault(); });
  input.addEventListener('input', () => { swatch.style.background = input.value; oninput(input.value); });
  wrap.set = (v) => { input.value = v; swatch.style.background = v; };
  return wrap;
}
