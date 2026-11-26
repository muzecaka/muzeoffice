// Shared editor frame: top bar (back, name, save status, actions) + toolbar helpers + autosave.

import { h, debounce, dropdown, toast, busy, downloadBlob, handleStale, modal, MIME, attachRenameKeys, sanitizeFileName } from '../util.js';
import { icon } from '../icons.js';
import { idleState, syncNow } from '../sync.js';
import * as drive from '../drive.js';
import { themeMenuItems, toggleDarkPages, isDark, getDarkPages } from '../theme.js';

const META = {
  doc: { icon: 'doc', cls: 'k-doc' },
  sheet: { icon: 'sheet', cls: 'k-sheet' },
  slides: { icon: 'slides', cls: 'k-slides' },
  pdf: { icon: 'pdf', cls: 'k-pdf' },
  image: { icon: 'image', cls: 'k-image' },
};

/**
 * Builds the editor frame.
 * opts.exports: [{ label, ext, run: () => Promise<{blob, name}> }] shown in the Download menu.
 * opts.actions: extra topbar Nodes.
 */
export function editorFrame(root, record, app, { getData, exports = [], actions = [], onRename, fileItems = [], nativeExt } = {}) {
  const meta = META[record.kind];
  root.style.setProperty('--app', `var(--${record.kind})`);
  const status = h('button', { class: 'save-status', type: 'button', title: 'Save status' }, 'All changes saved');
  const nameInput = h('input', { class: 'doc-name', value: record.name, 'aria-label': 'File name', spellcheck: false });
  nameInput.addEventListener('change', () => {
    record.name = nameInput.value.trim() || 'Untitled';
    nameInput.value = record.name;
    document.title = `${record.name} – MuzeOffice`;
    onRename?.(record.name);
    window.dispatchEvent(new CustomEvent('muze:renamed', { detail: { id: record.id, name: record.name } }));
    persist.flush();
  });
  nameInput.addEventListener('keydown', (e) => { if (e.key === 'Enter') nameInput.blur(); if (e.key === 'Escape') { nameInput.value = record.name; nameInput.blur(); } });
  // File → Rename: empty box with the current name as placeholder; ← → bring it back for editing.
  attachRenameKeys(nameInput, () => record.name);
  nameInput.addEventListener('blur', () => { if (!nameInput.value.trim()) nameInput.value = record.name; nameInput.placeholder = ''; });
  const startRename = () => { nameInput.value = ''; nameInput.placeholder = record.name; nameInput.focus(); };

  let dirty = false;
  const persist = debounce(async () => {
    try {
      record.data = await getData();
      await app.save(record);
      dirty = false;
      showSync(record.sync?.excluded ? 'local' : idleState());
    } catch (err) {
      console.error(err);
      status.textContent = 'Save failed';
      toast(`Could not save: ${err.message}`, 'error');
    }
  }, 700);

  const changed = () => { dirty = true; status.textContent = 'Saving…'; persist(); };

  // ---- Google Drive sync status ----
  const SYNC_TEXT = {
    local: ['All changes saved', null],
    pending: ['Saved · uploading to Drive soon', 'cloud'],
    syncing: ['Saving to Google Drive…', 'cloud'],
    synced: ['Saved to Google Drive', 'cloud'],
    offline: ['Saved on this device · offline', 'cloudOff'],
    'needs-auth': ['Saved on this device · Reconnect Drive', 'cloudOff'],
    error: ['Saved on this device · Drive sync failed (retry)', 'cloudOff'],
  };
  let syncState = 'local';
  function showSync(state) {
    syncState = state;
    const [text, ic] = SYNC_TEXT[state] || SYNC_TEXT.local;
    status.innerHTML = ic ? icon(ic, 14) : '';
    status.append(text);
    status.classList.toggle('attention', state === 'needs-auth' || state === 'error');
  }
  status.addEventListener('click', async () => {
    if (syncState === 'needs-auth') { try { await drive.connect(); await persist.flush(); syncNow(record.id, record); } catch (e) { toast(e.message, 'error'); } }
    else if (syncState === 'error' || syncState === 'offline' || syncState === 'pending') syncNow(record.id, record);
  });
  const onSync = (e) => { if (e.detail?.id !== record.id) return; showSync(e.detail.state); if (e.detail.renamed) { nameInput.value = e.detail.renamed; window.dispatchEvent(new CustomEvent('muze:renamed', { detail: { id: record.id, name: e.detail.renamed } })); } };
  window.addEventListener('muze:sync', onSync);
  const onRenamedElsewhere = (e) => { if (e.detail?.id === record.id && e.detail.name !== nameInput.value && document.activeElement !== nameInput) { record.name = e.detail.name; nameInput.value = e.detail.name; } };
  window.addEventListener('muze:renamed', onRenamedElsewhere);
  const onUnlinked = (e) => { if (e.detail?.id === record.id) { delete record.drive; record.sync = { dirty: false, excluded: true }; showSync('local'); } };
  window.addEventListener('muze:unlinked', onUnlinked);
  if (record.drive) showSync(record.sync?.dirty ? idleState() : (drive.state().linked ? 'synced' : 'local'));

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

  // ---- Save / Save As ----
  const realExports = exports.filter((ex) => ex !== '-');
  const native = () => (typeof nativeExt === 'function' ? nativeExt() : nativeExt) || realExports[0]?.ext;
  const exportFor = (ext) => realExports.find((ex) => ex.ext === ext) || realExports[0];
  const extOfName = (n) => (n.match(/\.(\w+)$/) || [])[1]?.toLowerCase();
  async function writeHandle(handle, blob) {
    if (handle.queryPermission && (await handle.queryPermission({ mode: 'readwrite' })) !== 'granted') {
      if ((await handle.requestPermission({ mode: 'readwrite' })) !== 'granted') throw Object.assign(new Error('Permission to save to that file was not given'), { name: 'NotAllowedError' });
    }
    const w = await handle.createWritable();
    await w.write(blob);
    await w.close();
  }

  /** Save: this device, the original file on the computer (if any) and Google Drive (if linked). */
  async function save() {
    await persist.flush();
    const where = [];
    if (record.handle) {
      if (!record.handleConfirmed) {
        const choice = await modal({
          title: 'Save to the original file?',
          body: `Your changes will be written into "${record.handle.name}" on your computer. Formatting that MuzeOffice doesn't support may be lost, so you can also save a separate copy.`,
          actions: [{ label: 'Cancel', value: null }, { label: 'Save As…', value: 'as' }, { label: 'Replace file', primary: true, value: 'replace' }],
        });
        if (choice === 'as') return saveAs();
        if (choice !== 'replace') return;
        record.handleConfirmed = true;
      }
      const b = busy('Saving…');
      try {
        const { blob } = await exportFor(extOfName(record.handle.name)).run((m) => b.update(m));
        await writeHandle(record.handle, blob);
        where.push(`"${record.handle.name}" on your computer`);
      } catch (err) {
        console.error(err);
        toast(err.name === 'NotAllowedError' ? 'MuzeOffice was not allowed to write to that file. Use Save As to choose a location.' : `Could not save to your computer: ${err.message}`, 'error', 6000);
      } finally { b.close(); }
    }
    if (record.drive && drive.state().configured && drive.state().linked && !record.sync?.excluded) {
      try {
        if (!drive.isConnected()) await drive.connect();
        record.sync = { ...(record.sync || {}), dirty: true };
        await syncNow(record.id, record);
        if (!record.sync?.dirty) where.push('Google Drive');
      } catch (err) { toast(`Saved on this device. Google Drive: ${err.message}`, 'error', 5000); }
    }
    await app.save(record);
    dirty = false;
    toast(where.length ? `Saved to ${where.join(' and ')}` : 'Saved on this device. Use Save As to save a file to your computer or Google Drive.', 'success', where.length ? 2500 : 4000);
  }

  /** Save As: choose a name, a format and where to save it. */
  async function saveAs() {
    await persist.flush();
    const nameBox = h('input', { class: 'input', value: record.name, 'aria-label': 'File name' });
    const fmt = h('select', { class: 'select' }, realExports.map((ex) => h('option', { value: ex.ext }, `${ex.label} (.${ex.ext})`)));
    fmt.value = native();
    const canPick = !!window.showSaveFilePicker && window.top === window.self;
    const st = drive.state();
    const dest = await modal({
      title: 'Save As',
      body: h('div', {}, h('label', { class: 'field' }, h('span', {}, 'File name'), nameBox), h('label', { class: 'field' }, h('span', {}, 'Format'), fmt),
        h('p', {}, canPick ? 'Choose a folder on your computer, or save to Google Drive.' : 'The file will be saved to your Downloads folder.')),
      actions: [
        { label: 'Cancel', value: null },
        ...(st.configured && st.linked ? [{ label: 'Google Drive', value: 'drive' }] : []),
        { label: canPick ? 'Save to computer…' : 'Download', primary: true, value: 'local' },
      ],
      onOpen: () => { nameBox.focus(); nameBox.select(); },
    });
    if (!dest) return;
    const name = sanitizeFileName(nameBox.value.trim() || record.name).replace(/\.\w+$/, '');
    const ext = fmt.value;
    const ex = exportFor(ext);
    const isNative = ext === native();
    const rename = () => { if (isNative && name !== record.name) { record.name = name; nameInput.value = name; document.title = `${name} – MuzeOffice`; window.dispatchEvent(new CustomEvent('muze:renamed', { detail: { id: record.id, name } })); } };
    if (dest === 'local' && canPick) {
      let handle;
      try {
        handle = await window.showSaveFilePicker({ suggestedName: `${name}.${ext}`, types: [{ description: ex.label, accept: { [MIME[ext] || 'application/octet-stream']: [`.${ext}`] } }] });
      } catch (err) { if (err.name !== 'AbortError') toast(err.message, 'error'); return; }
      const b = busy('Saving…');
      try {
        const { blob } = await ex.run((m) => b.update(m));
        await writeHandle(handle, blob);
        if (isNative) { record.handle = handle; record.handleConfirmed = true; }
        rename();
        await app.save(record);
        toast(`Saved "${handle.name}" to your computer`, 'success');
      } catch (err) { console.error(err); toast(`Could not save: ${err.message}`, 'error', 6000); } finally { b.close(); }
    } else if (dest === 'local') {
      const b = busy('Preparing…');
      try { const { blob } = await ex.run((m) => b.update(m)); await downloadBlob(blob, `${name}.${ext}`); rename(); await app.save(record); } catch (err) { toast(`Could not save: ${err.message}`, 'error'); } finally { b.close(); }
    } else if (dest === 'drive') {
      const b = busy('Saving to Google Drive…');
      try {
        if (!drive.isConnected()) await drive.connect();
        const folder = await drive.ensureFolder();
        const { blob } = await ex.run((m) => b.update(m));
        const res = await drive.upload({ name: `${name}.${ext}`, blob, mimeType: MIME[ext] || blob.type || 'application/octet-stream', parents: [folder] });
        if (isNative) { record.drive = { id: res.id, name: res.name, modifiedTime: res.modifiedTime }; record.sync = { dirty: false, syncedAt: Date.now() }; showSync('synced'); }
        rename();
        await app.save(record);
        toast(`Saved "${res.name}" to Google Drive`, 'success');
      } catch (err) { console.error(err); toast(`Could not save to Google Drive: ${err.message}`, 'error', 6000); } finally { b.close(); }
    }
  }
  const saveBtn = h('button', { class: 'icon-btn', title: 'Save (Ctrl+S)', 'aria-label': 'Save', html: icon('save', 19), onclick: () => save() });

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
    saveBtn,
    ...actions,
    shareBtn,
    dlBtn,
  );
  const toolbar = h('div', { class: 'ribbon', role: 'toolbar' });
  const body = h('div', { class: 'editor-body' });
  root.append(topbar, toolbar, body);

  // ---- File menu ----
  const fileMenu = () => [
    { label: 'Save', icon: icon('save', 16), hint: 'Ctrl+S', action: () => save() },
    { label: 'Save As…', icon: icon('save', 16), action: () => saveAs() },
    '-',
    { label: 'Home', icon: icon('home', 16), action: async () => { await persist.flush(); app.home(); } },
    { label: 'New document', icon: icon('doc', 16), action: () => app.newFile?.('doc') },
    { label: 'New spreadsheet', icon: icon('sheet', 16), action: () => app.newFile?.('sheet') },
    { label: 'New presentation', icon: icon('slides', 16), action: () => app.newFile?.('slides') },
    { label: 'Open file…', icon: icon('open', 16), action: () => app.pickAndOpen?.() },
    '-',
    { heading: 'Download a copy as' },
    ...exports.map((ex) => (ex === '-' ? '-' : { label: ex.label, icon: icon('download', 16), hint: `.${ex.ext}`, action: () => runExport(ex) })),
    ...(canShareFiles ? ['-', { label: 'Share / save to another app…', icon: icon('share', 16), action: () => shareBtn.click() }] : []),
    ...(fileItems.length ? ['-', ...fileItems] : []),
    '-',
    { label: 'Rename', icon: icon('text', 16), action: startRename },
    '-',
    ...themeMenuItems(icon),
    '-',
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
    topbar, toolbar, body, changed, status, ribbon, save, saveAs,
    flush: () => (dirty ? persist.flush() : undefined),
    destroy: () => { window.removeEventListener('beforeunload', beforeUnload); window.removeEventListener('muze:update-ready', onUpdateReady); window.removeEventListener('muze:sync', onSync); window.removeEventListener('muze:renamed', onRenamedElsewhere); window.removeEventListener('muze:unlinked', onUnlinked); if (dirty) persist.flush(); },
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

/** "Night mode" ribbon button: dark pages (switches the app to dark if needed). */
export function nightModeBtn() {
  const b = tbBtn('moon', 'Night mode: dark pages', () => toggleDarkPages(), { big: true, text: 'Night Mode' });
  const sync = () => b.classList.toggle('on', isDark() && getDarkPages());
  sync();
  window.addEventListener('muze:theme', sync);
  return b;
}
