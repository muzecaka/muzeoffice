// Shared editor frame: top bar (back, name, save status, actions) + toolbar helpers + autosave.

import { h, debounce, dropdown, toast, busy, downloadBlob, handleStale, modal, MIME } from '../util.js';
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
export function editorFrame(root, record, app, { getData, exports = [], actions = [], onRename, fileItems = [] } = {}) {
  const meta = META[record.kind];
  root.style.setProperty('--app', `var(--${record.kind})`);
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

  const dlBtn = h('button', { class: 'btn btn-primary' }, h('span', { html: icon('download', 16) }), h('span', { class: 'btn-text' }, 'Download'));
  dlBtn.addEventListener('click', () => dropdown(dlBtn, [
    { heading: 'Save a copy as' },
    ...exports.map((ex) => (ex === '-' ? '-' : { label: ex.label, hint: `.${ex.ext}`, action: () => runExport(ex) })),
  ]));

  // Share / Save to… (Android share sheet: Drive, WhatsApp, Gmail, Files…)
  const canShareFiles = (() => { try { return !!navigator.canShare?.({ files: [new File(['x'], 'x.pdf', { type: 'application/pdf' })] }); } catch { return false; } })();
  const runShare = async (ex) => {
    const b = busy(`Preparing ${ex.label}…`);
    let file;
    try {
      const { blob, name } = await ex.run((m) => b.update(m));
      file = new File([blob], name, { type: blob.type || MIME[name.split('.').pop()] || 'application/octet-stream' });
    } catch (err) {
      console.error(err);
      if (!handleStale(err)) toast(`Export failed: ${err.message}`, 'error', 6000);
      return;
    } finally { b.close(); }
    if (!navigator.canShare?.({ files: [file] })) {
      toast(`This device can't share .${file.name.split('.').pop()} files, so it was downloaded instead`);
      await downloadBlob(file, file.name);
      return;
    }
    const share = () => navigator.share({ files: [file], title: file.name });
    try {
      await share();
    } catch (err) {
      if (err.name === 'AbortError') return;
      // Browsers need a fresh tap if preparing the file took a while.
      if (err.name === 'NotAllowedError') {
        const ok = await modal({ title: 'Your file is ready', body: `Share "${file.name}" to Drive, WhatsApp, email or another app.`, actions: [{ label: 'Cancel', value: false }, { label: 'Share', primary: true, value: true }] });
        if (ok) share().catch((e) => { if (e.name !== 'AbortError') toast(`Sharing failed: ${e.message}`, 'error'); });
      } else toast(`Sharing failed: ${err.message}`, 'error');
    }
  };
  const shareBtn = canShareFiles ? h('button', { class: 'btn', title: 'Share or save to another app', 'aria-label': 'Share' }, h('span', { html: icon('share', 16) }), h('span', { class: 'btn-text' }, 'Share')) : null;
  shareBtn?.addEventListener('click', () => dropdown(shareBtn, [
    { heading: 'Share / save to… as' },
    ...exports.filter((ex) => ex !== '-').map((ex) => ({ label: ex.label, hint: `.${ex.ext}`, action: () => runShare(ex) })),
  ]));

  const updateBtn = h('button', { class: 'btn btn-update', hidden: !window.__muzeUpdateReady, title: 'A new version of MuzeOffice is ready. Your work is saved.' }, h('span', { html: icon('refresh', 16) }), h('span', { class: 'btn-text' }, 'Update ready'));
  updateBtn.addEventListener('click', async () => { await persist.flush(); window.dispatchEvent(new CustomEvent('muze:reload')); });
  const onUpdateReady = () => { updateBtn.hidden = false; };
  window.addEventListener('muze:update-ready', onUpdateReady);

  const topbar = h('div', { class: 'topbar' },
    h('button', { class: 'icon-btn', title: 'Home', 'aria-label': 'Home', html: icon('back', 20), onclick: async () => { await persist.flush(); app.home(); } }),
    h('div', { class: `app-badge ${meta.cls}`, html: icon(meta.icon, 17) }),
    nameInput,
    status,
    h('div', { class: 'spacer' }),
    updateBtn,
    ...actions,
    shareBtn,
    dlBtn,
  );
  const toolbar = h('div', { class: 'ribbon', role: 'toolbar' });
  const body = h('div', { class: 'editor-body' });
  root.append(topbar, toolbar, body);

  // ---- File menu ----
  const fileMenu = () => [
    { label: 'Home', icon: icon('home', 16), action: async () => { await persist.flush(); app.home(); } },
    { label: 'New document', icon: icon('doc', 16), action: () => app.newFile?.('doc') },
    { label: 'New spreadsheet', icon: icon('sheet', 16), action: () => app.newFile?.('sheet') },
    { label: 'New presentation', icon: icon('slides', 16), action: () => app.newFile?.('slides') },
    { label: 'Open file…', icon: icon('open', 16), action: () => app.pickAndOpen?.() },
    '-',
    { heading: 'Save a copy as' },
    ...exports.map((ex) => (ex === '-' ? '-' : { label: ex.label, icon: icon('download', 16), hint: `.${ex.ext}`, action: () => runExport(ex) })),
    ...(canShareFiles ? ['-', { label: 'Share / save to another app…', icon: icon('share', 16), action: () => shareBtn.click() }] : []),
    ...(fileItems.length ? ['-', ...fileItems] : []),
    '-',
    { label: 'Rename', icon: icon('text', 16), action: () => { nameInput.focus(); nameInput.select(); } },
    { label: 'Reload app (get latest version)', icon: icon('refresh', 16), action: async () => { await persist.flush(); window.dispatchEvent(new CustomEvent('muze:reload')); } },
  ];

  /**
   * Builds the ribbon: tabs = [{ name, groups: [[item, item…], …] }].
   * Items are nodes from tbBtn/tbSelect/tbColor…; tbBtn(..., { big: true }) spans both rows.
   */
  function ribbon(tabs) {
    const key = `muze-tab-${record.kind}`;
    let active;
    try { active = localStorage.getItem(key); } catch { /* ignore */ }
    if (!tabs.some((t) => t.name === active)) active = tabs[0].name;
    const tabBar = h('div', { class: 'ribbon-tabs', role: 'tablist' });
    const panel = h('div', { class: 'ribbon-panel' });
    const fileBtn = h('button', { class: 'rtab rtab-file', type: 'button', html: `${icon('more', 16)}<span>File</span>` });
    fileBtn.addEventListener('mousedown', (e) => e.preventDefault());
    fileBtn.addEventListener('click', () => dropdown(fileBtn, fileMenu()));
    const panes = new Map();
    for (const t of tabs) {
      const pane = h('div', { class: 'ribbon-pane', role: 'tabpanel' }, t.groups.filter((g) => g.length).map((g) => h('div', { class: 'rgroup' }, g)));
      panes.set(t.name, pane);
    }
    const show = (name) => {
      active = name;
      try { localStorage.setItem(key, name); } catch { /* ignore */ }
      for (const btn of tabBar.querySelectorAll('.rtab[data-tab]')) btn.classList.toggle('active', btn.dataset.tab === name);
      panel.replaceChildren(panes.get(name));
    };
    tabBar.append(fileBtn, ...tabs.map((t) => {
      const b = h('button', { class: 'rtab', type: 'button', role: 'tab', dataset: { tab: t.name } }, t.name);
      b.addEventListener('mousedown', (e) => e.preventDefault());
      b.addEventListener('click', () => show(t.name));
      return b;
    }));
    toolbar.replaceChildren(tabBar, panel);
    show(active);
    return { show };
  }

  const beforeUnload = (e) => { if (dirty) { persist.flush(); e.preventDefault(); } };
  window.addEventListener('beforeunload', beforeUnload);

  return {
    topbar, toolbar, body, changed, status, ribbon,
    flush: () => (dirty ? persist.flush() : undefined),
    destroy: () => { window.removeEventListener('beforeunload', beforeUnload); window.removeEventListener('muze:update-ready', onUpdateReady); if (dirty) persist.flush(); },
    runExport,
  };
}

// ---------- toolbar building blocks ----------

const shortTitle = (t) => String(t || '').replace(/\s*\(.*?\)\s*/g, ' ').replace(/[:–—].*$/, '').trim();

/** Toolbar button with icon + visible label. opts: { text, big, noLabel, cls } */
export function tbBtn(ic, title, onclick, { text, cls = '', big = false, noLabel = false } = {}) {
  const b = h('button', { class: `tb ${big ? 'tb-big' : ''} ${cls}`, title, 'aria-label': title, type: 'button' });
  b.innerHTML = ic ? icon(ic, big ? 22 : 18) : '';
  const label = text ?? (noLabel ? '' : shortTitle(title));
  if (label) b.append(h('span', { class: 'tb-label' }, label));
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
  const glyph = h('span', { class: 'tb-color-glyph' }, h('span', { style: { fontWeight: 700, fontSize: '14px' }, html: label }), swatch);
  const wrap = h('label', { class: 'tb tb-color', title }, glyph, h('span', { class: 'tb-label' }, shortTitle(title)), input);
  wrap.addEventListener('mousedown', (e) => { if (e.target !== input) e.preventDefault(); });
  input.addEventListener('input', () => { swatch.style.background = input.value; oninput(input.value); });
  wrap.set = (v) => { input.value = v; swatch.style.background = v; };
  return wrap;
}

/** A select with a small caption, for ribbon groups. */
export function tbField(caption, control) {
  return h('label', { class: 'tb-field' }, h('span', { class: 'tb-caption' }, caption), control);
}

/** Lays several controls side by side inside one row of a ribbon group. */
export const tbRow = (...items) => h('div', { class: 'rgroup-row' }, items);
