import './styles.css';
import { themeMenuItems, isDark } from './theme.js';
import { Workbox } from 'workbox-window';
import { h, $, uid, toast, busy, modal, pickFiles, fileKind, baseName, extOf, ACCEPT, formatDate, dropdown, promptText, confirmBox, downloadBlob, escapeHtml, isChunkError, handleStale } from './util.js';
import { icon } from './icons.js';
import { saveRecord, getRecord, deleteRecord, listRecords, requestPersistence, savePendingFile, takePendingFile } from './storage.js';
import { TEMPLATES } from './templates.js';
import * as drive from './drive.js';
import { initSync, recordChanged, openDriveFile, saveToDrive, unlinkLocal } from './sync.js';


export const KIND_META = {
  doc: { label: 'Document', icon: 'doc', cls: 'k-doc' },
  sheet: { label: 'Spreadsheet', icon: 'sheet', cls: 'k-sheet' },
  slides: { label: 'Presentation', icon: 'slides', cls: 'k-slides' },
  pdf: { label: 'PDF', icon: 'pdf', cls: 'k-pdf' },
  image: { label: 'Image', icon: 'image', cls: 'k-image' },
};

const loaders = {
  doc: () => import('./editors/word.js'),
  sheet: () => import('./editors/sheet.js'),
  slides: () => import('./editors/slides.js'),
  pdf: () => import('./editors/pdf.js'),
  image: () => import('./editors/image.js'),
};
export const loadEditor = (kind) => loaders[kind]();

const app = document.getElementById('app');
let current = null; // home / converter view { destroy?, flush? }
let updateReady = false; // a new version is active; reload when it is safe

// ---------------- document tabs (like WPS) ----------------
// One "Home" tab plus a tab per open file. Editors stay mounted in the background so
// switching tabs keeps scroll position, selection and undo history.

const tabBar = h('nav', { class: 'tabbar', role: 'tablist', 'aria-label': 'Open files' });
const views = h('div', { class: 'views' });
const homeHost = h('div', { class: 'home-host' });
views.append(homeHost);
app.append(tabBar, views);

const TABS_KEY = 'muze-tabs';
const tabs = []; // { id, kind, name, root?, view?, mounting? }
let activeId = null; // null = Home
try { for (const t of JSON.parse(localStorage.getItem(TABS_KEY) || '[]')) if (t?.id && t.kind) tabs.push({ id: t.id, kind: t.kind, name: t.name || 'Untitled' }); } catch { /* ignore */ }
const persistTabs = () => { try { localStorage.setItem(TABS_KEY, JSON.stringify(tabs.map(({ id, kind, name }) => ({ id, kind, name })))); } catch { /* ignore */ } };

function showOnly(el) {
  for (const child of views.children) child.hidden = child !== el;
}

async function flushAll() {
  await Promise.allSettled([current?.flush?.(), ...tabs.map((t) => t.view?.flush?.())]);
}

function renderTabBar() {
  const homeTab = h('button', { class: `dtab home-tab${activeId === null ? ' active' : ''}`, role: 'tab', title: 'Home', 'aria-selected': String(activeId === null), onclick: () => { location.hash = '#/'; } },
    h('img', { src: `${import.meta.env.BASE_URL}logo-160.png`, alt: '' }), h('span', { class: 'tname' }, 'Home'));
  const plus = h('button', { class: 'tab-plus', title: 'New tab', 'aria-label': 'New tab', html: icon('plus', 18) });
  plus.addEventListener('click', () => dropdown(plus, [
    { label: 'New document', icon: icon('doc', 16), action: () => newFile('doc') },
    { label: 'New spreadsheet', icon: icon('sheet', 16), action: () => newFile('sheet') },
    { label: 'New presentation', icon: icon('slides', 16), action: () => newFile('slides') },
    '-',
    { label: 'Open file…', icon: icon('open', 16), action: () => appApi.pickAndOpen() },
    { label: 'Convert files', icon: icon('convert', 16), action: () => { location.hash = '#/convert'; } },
  ]));
  tabBar.replaceChildren(homeTab, ...tabs.map((t, i) => {
    const meta = KIND_META[t.kind] || KIND_META.doc;
    const close = h('button', { class: 'tclose', title: 'Close tab', 'aria-label': `Close ${t.name}`, html: icon('x', 14) });
    close.addEventListener('click', (e) => { e.stopPropagation(); closeTab(t.id); });
    const el = h('div', { class: `dtab${t.id === activeId ? ' active' : ''}`, role: 'tab', tabindex: 0, title: t.name, draggable: true, 'aria-selected': String(t.id === activeId) },
      h('span', { class: `kdot ${meta.cls}`, html: icon(meta.icon, 13) }), h('span', { class: 'tname' }, t.name), close);
    el.addEventListener('click', () => { location.hash = `#/edit/${t.id}`; });
    el.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); el.click(); } });
    el.addEventListener('auxclick', (e) => { if (e.button === 1) { e.preventDefault(); closeTab(t.id); } });
    el.addEventListener('dragstart', (e) => { e.dataTransfer.setData('text/muze-tab', String(i)); e.dataTransfer.effectAllowed = 'move'; });
    el.addEventListener('dragover', (e) => { if (e.dataTransfer.types.includes('text/muze-tab')) { e.preventDefault(); el.classList.add('drop'); } });
    el.addEventListener('dragleave', () => el.classList.remove('drop'));
    el.addEventListener('drop', (e) => {
      const from = +e.dataTransfer.getData('text/muze-tab');
      el.classList.remove('drop');
      if (Number.isNaN(from) || from === i) return;
      e.preventDefault();
      const [moved] = tabs.splice(from, 1);
      tabs.splice(i, 0, moved);
      persistTabs();
      renderTabBar();
    });
    return el;
  }), plus);
  tabBar.querySelector('.dtab.active')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
}

async function activateTab(id) {
  let tab = tabs.find((t) => t.id === id);
  const record = !tab?.view ? await getRecord(id) : null;
  if (!tab?.view && !record) {
    toast('That file no longer exists', 'error');
    if (tab) { tabs.splice(tabs.indexOf(tab), 1); persistTabs(); }
    location.hash = '#/';
    return;
  }
  if (!tab) { tab = { id, kind: record.kind, name: record.name }; tabs.push(tab); persistTabs(); }
  // Leaving Home/Converter: save and tear that view down.
  if (current) { try { await current.flush?.(); } catch { /* ignore */ } current.destroy?.(); current = null; homeHost.replaceChildren(); }
  const prev = tabs.find((t) => t.id === activeId && t.id !== id);
  try { await prev?.view?.flush?.(); } catch { /* ignore */ }
  activeId = id;
  if (!tab.root) {
    tab.root = h('div', { class: 'editor' });
    views.append(tab.root);
  }
  showOnly(tab.root);
  renderTabBar();
  if (!tab.view) {
    tab.mounting ||= (async () => {
      const mod = await loadEditor(record.kind);
      tab.name = record.name;
      tab.record = record;
      tab.view = await mod.mount(tab.root, record, appApi);
    })();
    try { await tab.mounting; } catch (err) { tab.mounting = null; tab.root.remove(); tab.root = null; throw err; }
    tab.mounting = null;
    renderTabBar();
  }
  document.title = `${tab.name} – MuzeOffice`;
}

async function closeTab(id) {
  const i = tabs.findIndex((t) => t.id === id);
  if (i < 0) return;
  const tab = tabs[i];
  try { await tab.view?.flush?.(); } catch { /* ignore */ }
  tab.view?.destroy?.();
  tab.root?.remove();
  tabs.splice(i, 1);
  persistTabs();
  if (activeId === id) {
    activeId = null;
    const next = tabs[i] || tabs[i - 1];
    location.hash = next ? `#/edit/${next.id}` : '#/';
  }
  renderTabBar();
}

window.addEventListener('muze:renamed', (e) => {
  const t = tabs.find((x) => x.id === e.detail?.id);
  if (!t) return;
  t.name = e.detail.name;
  persistTabs();
  renderTabBar();
  if (t.id === activeId) document.title = `${t.name} – MuzeOffice`;
});

// ---------------- recovering from a new deployment ----------------
// A tab opened before a deploy still references the previous build's code files, which no
// longer exist on the server. When that happens we reload into the new version.

export async function reloadForUpdate(file) {
  let last = 0;
  try { last = +sessionStorage.getItem('muze-reloaded') || 0; } catch { /* ignore */ }
  if (Date.now() - last < 15000) {
    toast('MuzeOffice was updated. Please refresh the page.', 'error', 8000);
    return;
  }
  try { sessionStorage.setItem('muze-reloaded', String(Date.now())); } catch { /* ignore */ }
  if (file) { try { await savePendingFile(file); } catch { /* ignore */ } }
  try { await flushAll(); } catch { /* ignore */ }
  toast('Updating MuzeOffice…');
  try { const reg = await navigator.serviceWorker?.getRegistration(); await reg?.update(); reg?.waiting?.postMessage({ type: 'SKIP_WAITING' }); } catch { /* ignore */ }
  location.reload();
}
window.addEventListener('muze:stale', (e) => reloadForUpdate(e.detail?.file));
window.addEventListener('unhandledrejection', (e) => { if (isChunkError(e.reason)) { e.preventDefault(); reloadForUpdate(); } });

// ---------------- routing ----------------

async function route() {
  const hash = location.hash.replace(/^#\/?/, '');
  const [view, id] = hash.split('/');
  if (updateReady && view !== 'edit') { await flushAll(); location.reload(); return; }
  try {
    if (view === 'edit' && id) { await activateTab(id); return; }
    // Home-type views share one area; editors stay open in their tabs.
    try { await current?.flush?.(); } catch { /* ignore */ }
    current?.destroy?.();
    current = null;
    activeId = null;
    homeHost.replaceChildren();
    showOnly(homeHost);
    renderTabBar();
    if (view === 'convert') current = await renderConverter();
    else if (view === 'share-retry') {
      history.replaceState(null, '', '#/');
      current = await renderHome();
      toast('MuzeOffice just updated. Please share your file again.', 'info', 7000);
    } else if (view === 'shared') {
      history.replaceState(null, '', '#/');
      current = await renderHome();
      receiveShared();
    } else current = await renderHome();
  } catch (err) {
    console.error(err);
    if (isChunkError(err)) { reloadForUpdate(); return; }
    toast(err.message || 'Something went wrong', 'error', 5000);
    if (view) location.hash = '#/';
  }
}

export const appApi = {
  save: (record) => { recordChanged(record); return saveRecord(record); },
  newFile: (kind) => newFile(kind),
  async pickAndOpen() { const [f] = await pickFiles({}); if (f) openFile(f); },
  home: () => { location.hash = '#/'; },
  openFile,
  openRecord: (rec) => { location.hash = `#/edit/${rec.id}`; },
  async createRecord(kind, name, data) {
    const rec = { id: uid(), name, kind, data };
    await saveRecord(rec);
    return rec;
  },
};

// ---------------- opening files ----------------

export async function openFile(file, { autoRemoveBg = false, startRetouch = false } = {}) {
  let kind = fileKind(file.name);
  if (!kind) { toast(`Can't open .${extOf(file.name) || 'unknown'} files`, 'error'); return; }
  const b = busy(`Opening ${file.name}…`);
  try {
    let data;
    const mod = await loadEditor(kind);
    data = await mod.importFile(file);
    if (autoRemoveBg) data.autoRemoveBg = true;
    if (startRetouch) data.startRetouch = true;
    const rec = await appApi.createRecord(kind, baseName(file.name), data);
    location.hash = `#/edit/${rec.id}`;
  } catch (err) {
    console.error(err);
    if (isChunkError(err)) { b.close(); await reloadForUpdate(file); return; }
    toast(`Could not open ${file.name}: ${err.message}`, 'error', 6000);
  } finally {
    b.close();
  }
}

/** Picks up files/text shared from Android's Share menu (stored by public/share-target.js). */
async function receiveShared() {
  let files = [], text = '';
  try {
    const cache = await caches.open('muze-share');
    for (const req of await cache.keys()) {
      const res = await cache.match(req);
      if (new URL(req.url).pathname === '/__shared/text') text = await res.text();
      else {
        const type = (res.headers.get('content-type') || '').split(';')[0];
        let name = decodeURIComponent(res.headers.get('x-file-name') || 'shared-file');
        const extByType = { 'application/pdf': 'pdf', 'text/csv': 'csv', 'text/plain': 'txt', 'text/markdown': 'md', 'text/html': 'html', 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'application/vnd.ms-excel': 'xls', 'application/vnd.oasis.opendocument.spreadsheet': 'ods' };
        const office = { wordprocessingml: 'docx', spreadsheetml: 'xlsx', presentationml: 'pptx' };
        const guess = extByType[type] || Object.entries(office).find(([k]) => type.includes(k))?.[1];
        if (!fileKind(name) && guess) name = `${name.replace(/\.$/, '')}.${guess}`;
        files.push(new File([await res.blob()], name, { type }));
      }
    }
    await caches.delete('muze-share');
  } catch (err) {
    console.error(err);
  }
  if (files.length === 1) return openFile(files[0]);
  if (files.length > 1) { pendingConvertFiles = files; location.hash = '#/convert'; toast(`${files.length} files received — choose what to convert them to`); return; }
  if (text) {
    const html = text.split(/\n\s*\n/).map((p) => `<p>${escapeHtml(p).replace(/\n/g, '<br>').replace(/(https?:\/\/[^\s<]+)/g, '<a href="$1">$1</a>')}</p>`).join('');
    const rec = await appApi.createRecord('doc', 'Shared text', { html });
    location.hash = `#/edit/${rec.id}`;
    return;
  }
  toast('Nothing was received from the share', 'error');
}

async function newFile(kind, templateKey) {
  const mod = await loadEditor(kind);
  const tpl = TEMPLATES[kind]?.find((t) => t.key === templateKey);
  const data = tpl?.data ? await tpl.data() : mod.create();
  const rec = await appApi.createRecord(kind, tpl?.name && tpl.key !== 'blank' ? tpl.name : `Untitled ${KIND_META[kind].label.toLowerCase()}`, data);
  location.hash = `#/edit/${rec.id}`;
}

async function mergePdfs() {
  const files = await pickFiles({ accept: '.pdf', multiple: true });
  if (!files.length) return;
  if (files.length < 2) { toast('Pick two or more PDFs to merge'); return; }
  const b = busy('Merging PDFs…');
  try {
    const { PDFDocument } = await import('pdf-lib');
    const out = await PDFDocument.create();
    for (const f of files) {
      const src = await PDFDocument.load(await f.arrayBuffer(), { ignoreEncryption: true });
      const pages = await out.copyPages(src, src.getPageIndices());
      pages.forEach((p) => out.addPage(p));
    }
    const bytes = await out.save();
    const rec = await appApi.createRecord('pdf', 'Merged PDF', { bytes, annotations: {} });
    location.hash = `#/edit/${rec.id}`;
  } catch (err) {
    toast(`Merge failed: ${err.message}`, 'error', 6000);
  } finally { b.close(); }
}

async function imagesToPdf() {
  const files = await pickFiles({ accept: 'image/*', multiple: true });
  if (!files.length) return;
  const b = busy('Creating PDF…');
  try {
    const { convertFiles } = await import('./convert/index.js');
    const [res] = await convertFiles(files, 'pdf');
    const mod = await loadEditor('pdf');
    const data = await mod.importFile(new File([res.blob], res.name));
    const rec = await appApi.createRecord('pdf', baseName(res.name), data);
    location.hash = `#/edit/${rec.id}`;
  } catch (err) {
    toast(`Failed: ${err.message}`, 'error', 6000);
  } finally { b.close(); }
}

// ---------------- home ----------------

let installPrompt = null;
window.addEventListener('beforeinstallprompt', (e) => {
  e.preventDefault();
  installPrompt = e;
  const btn = $('#install-btn');
  if (btn) btn.hidden = false;
});

async function renderHome() {
  document.title = 'MuzeOffice';
  const driveSection = driveCard(() => refresh());
  const recentBox = h('div', { class: 'recent' });
  const fileInputDrop = async (files) => {
    if (!files.length) return;
    if (files.length > 1 && files.every((f) => fileKind(f.name) === 'image')) { pendingConvertFiles = files; location.hash = '#/convert'; return; }
    if (files.length > 1) { pendingConvertFiles = files; location.hash = '#/convert'; toast('Multiple files — choose what to convert them to'); return; }
    openFile(files[0]);
  };
  const dz = h('div', {
    class: 'dropzone', tabindex: 0, role: 'button',
    onclick: async () => fileInputDrop(await pickFiles({ multiple: false })),
    onkeydown: async (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); fileInputDrop(await pickFiles({})); } },
  }, h('div', { html: icon('upload', 34) }), h('strong', {}, 'Open or drop a file'), h('span', {}, 'PDF, Word, Excel, CSV, PowerPoint, text, Markdown or images'));
  wireDrop(dz, fileInputDrop);

  const themeBtn = h('button', { class: 'icon-btn', title: 'Appearance: light or dark', 'aria-label': 'Appearance', html: icon(isDark() ? 'moon' : 'sun', 20) });
  themeBtn.addEventListener('click', () => dropdown(themeBtn, themeMenuItems(icon)));
  const onTheme = () => { themeBtn.innerHTML = icon(isDark() ? 'moon' : 'sun', 20); };
  window.addEventListener('muze:theme', onTheme);
  const installBtn = h('button', { id: 'install-btn', class: 'btn', hidden: !installPrompt, onclick: async () => { if (!installPrompt) return; installPrompt.prompt(); await installPrompt.userChoice; installPrompt = null; installBtn.hidden = true; } }, h('span', { html: icon('download') }), h('span', { class: 'btn-text' }, 'Install app'));

  const tile = (kind, title, desc, onclick, cls = KIND_META[kind]?.cls, ic = KIND_META[kind]?.icon) =>
    h('button', { class: 'tile', onclick }, h('div', { class: `tile-icon ${cls}`, html: icon(ic, 22) }), h('strong', {}, title), h('span', {}, desc));

  const view = h('div', { class: 'home' },
    h('header', { class: 'home-header' },
      h('div', { class: 'logo' }, h('img', { src: `${import.meta.env.BASE_URL}logo-160.png`, alt: 'MuzeOffice logo' }), 'MuzeOffice'),
      h('div', { class: 'spacer' }),
      installBtn,
      themeBtn,
      h('button', { class: 'btn', 'aria-label': 'Convert', onclick: () => { location.hash = '#/convert'; } }, h('span', { html: icon('convert') }), h('span', { class: 'btn-text' }, 'Convert')),
    ),
    h('section', { class: 'hero' },
      h('div', {},
        h('h1', {}, 'Your office suite. Free forever.'),
        h('p', {}, 'Write documents, build spreadsheets, design presentations, edit PDFs and convert between formats. No accounts, no subscriptions, no uploads. Everything runs on your device, even offline.'),
        h('div', { class: 'badges' },
          h('span', { class: 'badge', html: `${icon('gift', 15)} No subscription` }),
          h('span', { class: 'badge', html: `${icon('shield', 15)} Files stay on your device` }),
          h('span', { class: 'badge', html: `${icon('wifiOff', 15)} Works offline` }),
        ),
      ),
      dz,
    ),
    driveSection.el,
    h('div', { class: 'section-title' }, 'Create'),
    h('div', { class: 'tiles' },
      tile('doc', 'Document', 'Write letters, reports and notes. Opens and saves Word.', () => newFile('doc')),
      tile('sheet', 'Spreadsheet', 'Formulas, sorting, multiple sheets. Opens and saves Excel and CSV.', () => newFile('sheet')),
      tile('slides', 'Presentation', 'Slides with themes and a present mode. Opens and saves PowerPoint.', () => newFile('slides')),
      tile('pdf', 'PDF editor', 'Annotate, sign, fill, merge, split, rotate and reorder pages.', async () => { const [f] = await pickFiles({ accept: '.pdf' }); if (f) openFile(f); }),
      tile('image', 'Image editor', 'Crop, resize, adjust, draw and remove backgrounds. PNG, JPG, WebP.', async () => { const [f] = await pickFiles({ accept: 'image/*' }); if (f) openFile(f); }),
      tile('convert', 'Converter', 'PDF to Word, Word to PDF, Excel to PDF, images to PNG/JPG/WebP and more.', () => { location.hash = '#/convert'; }, 'k-convert', 'convert'),
    ),
    h('div', { class: 'section-title' }, 'Templates & quick tools'),
    h('div', { class: 'quick' },
      ...Object.entries(TEMPLATES).flatMap(([kind, list]) => list.filter((t) => t.key !== 'blank').map((t) =>
        h('button', { class: 'chip', onclick: () => newFile(kind, t.key), html: `${icon(KIND_META[kind].icon, 15)} ${escapeHtml(t.name)}` }))),
      h('button', { class: 'chip', onclick: mergePdfs, html: `${icon('merge', 15)} Merge PDFs` }),
      h('button', { class: 'chip', onclick: imagesToPdf, html: `${icon('image', 15)} Images to PDF` }),
      h('button', { class: 'chip', onclick: async () => { const fs = await pickFiles({ accept: 'image/*', multiple: true }); if (fs.length) { pendingConvertFiles = fs; location.hash = '#/convert'; } }, html: `${icon('fit', 15)} Resize images` }),
      h('button', { class: 'chip', onclick: async () => { const [f] = await pickFiles({ accept: 'image/*' }); if (f) openFile(f, { autoRemoveBg: true }); }, html: `${icon('sparkle', 15)} Remove background` }),
      h('button', { class: 'chip', onclick: async () => { const [f] = await pickFiles({ accept: 'image/*' }); if (f) openFile(f, { startRetouch: true }); }, html: `${icon('eraser', 15)} Remove logo` }),
      h('button', { class: 'chip', onclick: async () => { const fs = await pickFiles({ accept: 'image/*', multiple: true }); if (fs.length) { pendingConvertFiles = fs; location.hash = '#/convert'; } }, html: `${icon('convert', 15)} Convert images` }),
      h('button', { class: 'chip', onclick: () => { location.hash = '#/convert'; }, html: `${icon('convert', 15)} PDF to Word` }),
    ),
    h('div', { class: 'section-title' }, h('span', {}, 'Recent files'), h('span', { class: 'muted', style: { fontWeight: 400, fontSize: '12px' } }, 'Saved automatically in this browser')),
    recentBox,
    h('p', { class: 'footer-note' }, 'MuzeOffice is a free, installable web app. Use your browser\'s "Install" option to add it to your desktop or home screen.',
      h('br'), h('a', { href: `${import.meta.env.BASE_URL}privacy.html` }, 'Privacy Policy'), ' · ', h('a', { href: `${import.meta.env.BASE_URL}terms.html` }, 'Terms of Service')),
  );
  homeHost.append(view);

  async function refresh() {
    const recs = await listRecords();
    recentBox.replaceChildren();
    if (!recs.length) { recentBox.append(h('div', { class: 'empty' }, 'No files yet. Create something above or open a file.')); return; }
    for (const r of recs) {
      const meta = KIND_META[r.kind] || KIND_META.doc;
      const more = h('button', { class: 'icon-btn', 'aria-label': 'More actions', html: icon('more') });
      more.addEventListener('click', (e) => {
        e.stopPropagation();
        dropdown(more, [
          { label: 'Open', icon: icon('open', 16), action: () => { location.hash = `#/edit/${r.id}`; } },
          { label: 'Download', icon: icon('download', 16), action: () => downloadRecord(r.id) },
          { label: 'Rename', icon: icon('text', 16), action: async () => { const n = await promptText('Rename', 'Name', r.name); if (n) { const rec = await getRecord(r.id); rec.name = n.trim() || rec.name; await saveRecord(rec); refresh(); } } },
          { label: 'Duplicate', icon: icon('copy', 16), action: async () => { const rec = await getRecord(r.id); await saveRecord({ ...rec, id: uid(), name: `${rec.name} (copy)` }); refresh(); } },
          '-',
          ...(drive.state().configured && drive.state().linked ? [{ label: r.drive ? 'Save to Google Drive now' : 'Save to Google Drive', icon: icon('cloud', 16), action: async () => {
            if (!drive.isConnected()) { try { await drive.connect(); } catch (e) { toast(e.message, 'error'); return; } }
            const b = busy(`Saving ${r.name} to Google Drive…`);
            try { await saveToDrive(r.id); toast('Saved to Google Drive', 'success'); } finally { b.close(); refresh(); driveSection.reload(); }
          } }] : []),
          '-',
          { label: 'Delete', icon: icon('trash', 16), action: async () => {
            let choice;
            if (r.drive) {
              choice = await modal({ title: 'Delete file?', body: `"${r.name}" is also saved in your Google Drive.`, actions: [{ label: 'Cancel', value: null }, { label: 'This device only', value: 'local' }, { label: 'Device and Google Drive', danger: true, value: 'all' }] });
            } else choice = (await confirmBox('Delete file?', `"${r.name}" will be permanently removed from this device.`, 'Delete', true)) ? 'local' : null;
            if (!choice) return;
            if (choice === 'all') {
              try { if (!drive.isConnected()) await drive.connect(); await drive.trash(r.drive.id); } catch (e) { toast(`Could not remove from Drive: ${e.message}`, 'error'); return; }
            }
            await closeTab(r.id); await deleteRecord(r.id); refresh(); driveSection.reload();
            toast(choice === 'all' ? 'Deleted from this device and moved to Google Drive trash' : 'Deleted from this device');
          } },
        ]);
      });
      recentBox.append(h('div', { class: 'recent-row', onclick: () => { location.hash = `#/edit/${r.id}`; } },
        h('div', { class: `kicon ${meta.cls}`, html: icon(meta.icon, 16) }),
        h('div', { class: 'name' }, r.name),
        r.drive ? h('span', { class: 'cloud-mark', title: r.sync?.dirty ? 'Changes waiting to upload to Google Drive' : 'Saved in Google Drive', html: icon(r.sync?.dirty ? 'cloudOff' : 'cloud', 16) }) : null,
        h('div', { class: 'date' }, formatDate(r.updated)),
        more,
      ));
    }
  }
  await refresh();
  // Keep the home screen current while files upload to Drive.
  let syncT;
  const onSync = (e) => { if (e.detail?.state !== 'synced') return; clearTimeout(syncT); syncT = setTimeout(() => { refresh(); driveSection.reload(); }, 800); };
  window.addEventListener('muze:sync', onSync);
  return { destroy: () => { driveSection.destroy(); window.removeEventListener('muze:sync', onSync); window.removeEventListener('muze:theme', onTheme); clearTimeout(syncT); } };
}

async function downloadRecord(id) {
  const rec = await getRecord(id);
  const mod = await loadEditor(rec.kind);
  const b = busy('Preparing download…');
  try {
    const { blob, name } = await mod.download(rec);
    await downloadBlob(blob, name);
  } catch (err) {
    if (!handleStale(err)) toast(`Download failed: ${err.message}`, 'error');
  } finally { b.close(); }
}

function wireDrop(el, onFiles) {
  el.addEventListener('dragover', (e) => { e.preventDefault(); el.classList.add('over'); });
  el.addEventListener('dragleave', () => el.classList.remove('over'));
  el.addEventListener('drop', (e) => { e.preventDefault(); el.classList.remove('over'); onFiles([...e.dataTransfer.files]); });
}

// ---------------- converter ----------------

let pendingConvertFiles = null;

async function renderConverter() {
  document.title = 'Convert – MuzeOffice';
  const { targetsFor, optionsFor, convertFiles, FORMATS } = await import('./convert/index.js');
  let files = pendingConvertFiles || [];
  pendingConvertFiles = null;
  let target = null;
  let layout = 'text';
  const imgOpt = { resize: { mode: 'none', pct: 50, w: 1920, h: 1080, keep: true }, quality: 0.9, removeBg: false };

  const fileList = h('div', { class: 'conv-files' });
  const targetsBox = h('div', { class: 'targets' });
  const optsBox = h('div', {});
  const goBtn = h('button', { class: 'btn btn-primary', disabled: true, onclick: run }, h('span', { html: icon('convert') }), 'Convert');
  const resultBox = h('div', {});
  const stepTarget = h('div', { class: 'conv-card', hidden: true }, h('h3', { style: { marginTop: 0 } }, '2. Convert to'), targetsBox, optsBox, h('div', { class: 'row', style: { marginTop: '14px', justifyContent: 'flex-end' } }, goBtn));

  const drop = h('div', { class: 'conv-drop', tabindex: 0, role: 'button', onclick: async () => add(await pickFiles({ multiple: true })) },
    h('div', { html: icon('upload', 32) }), h('strong', {}, 'Choose files or drop them here'),
    h('div', { style: { fontSize: '13px', marginTop: '4px' } }, 'PDF · DOCX · XLSX · XLS · CSV · ODS · PPTX · TXT · MD · HTML · JPG · PNG'));
  wireDrop(drop, add);

  function add(newFiles) {
    const ok = newFiles.filter((f) => fileKind(f.name));
    if (ok.length < newFiles.length) toast('Some files were skipped (unsupported type)', 'error');
    files = [...files, ...ok];
    target = null;
    refresh();
  }

  function refresh() {
    fileList.replaceChildren(...files.map((f, i) => {
      const k = fileKind(f.name);
      const meta = KIND_META[k] || { icon: 'image', cls: 'k-image' };
      return h('div', { class: 'conv-file' },
        h('div', { class: `kicon ${meta.cls}`, style: { width: '28px', height: '28px', borderRadius: '7px', display: 'grid', placeItems: 'center', color: '#fff' }, html: icon(meta.icon, 15) }),
        h('div', { class: 'name' }, f.name),
        h('span', { class: 'muted', style: { fontSize: '12px' } }, `${(f.size / 1024 / 1024).toFixed(f.size > 1e6 ? 1 : 2)} MB`),
        h('button', { class: 'icon-btn', 'aria-label': 'Remove', html: icon('x', 16), onclick: () => { files.splice(i, 1); target = null; refresh(); } }));
    }));
    const targets = targetsFor(files);
    stepTarget.hidden = !files.length;
    if (files.length && !targets.length) targetsBox.replaceChildren(h('p', { class: 'muted' }, 'These files can\'t be converted together. Convert files of one type at a time.'));
    else targetsBox.replaceChildren(...targets.map((t) => h('button', {
      class: `target${t === target ? ' active' : ''}`,
      onclick: () => { target = t; refresh(); },
    }, h('div', {}, h('div', { class: 'ext' }, FORMATS[t].label), h('small', {}, `.${t} · ${FORMATS[t].desc}`)))));
    const opts = target ? optionsFor(files, target) : [];
    optsBox.replaceChildren();
    if (opts.includes('layout')) {
      const opt = (val, title, desc) => h('label', { class: 'opt' },
        h('input', { type: 'radio', name: 'layout', checked: layout === val, onchange: () => { layout = val; } }),
        h('div', {}, h('strong', {}, title), h('small', {}, desc)));
      optsBox.append(h('h4', { style: { margin: '16px 0 8px' } }, 'Layout'),
        opt('text', 'Editable text', 'Recovers headings, paragraphs and lists as editable text. Best for editing.'),
        opt('exact', 'Exact look', 'Each page becomes a picture, so it looks exactly like the PDF. The text can\'t be edited.'));
    }
    if (opts.includes('image')) {
      const r = imgOpt.resize;
      const num = (key, label) => { const inp = h('input', { class: 'input', type: 'number', min: '1', max: '20000', value: String(r[key] || ''), style: { width: '110px' } }); inp.addEventListener('input', () => { r[key] = +inp.value || 0; }); return h('label', { class: 'field', style: { marginBottom: 0 } }, h('span', {}, label), inp); };
      const modeSel = h('select', { class: 'select', style: { maxWidth: '260px' } },
        [['none', 'Keep original size'], ['percent', 'Scale by percentage'], ['max', 'Fit within max width / height'], ['exact', 'Exact width / height']].map(([v, l]) => h('option', { value: v }, l)));
      modeSel.value = r.mode;
      const sizeRow = h('div', { class: 'row', style: { marginTop: '8px' } });
      const drawSize = () => {
        sizeRow.replaceChildren();
        if (r.mode === 'percent') {
          const pct = h('input', { type: 'range', min: '5', max: '300', step: '5', value: String(r.pct), style: { width: '220px', accentColor: 'var(--accent)' } });
          const lbl = h('strong', {}, `${r.pct}%`);
          pct.addEventListener('input', () => { r.pct = +pct.value; lbl.textContent = `${r.pct}%`; });
          sizeRow.append(pct, lbl);
        } else if (r.mode === 'max') sizeRow.append(num('w', 'Max width (px)'), num('h', 'Max height (px)'));
        else if (r.mode === 'exact') {
          const keep = h('input', { type: 'checkbox', checked: r.keep });
          keep.addEventListener('change', () => { r.keep = keep.checked; });
          sizeRow.append(num('w', 'Width (px)'), num('h', 'Height (px)'), h('label', { class: 'row', title: 'Leave one box empty to keep proportions' }, keep, 'Keep proportions'));
        }
      };
      modeSel.addEventListener('change', () => { r.mode = modeSel.value; drawSize(); });
      drawSize();
      optsBox.append(h('h4', { style: { margin: '16px 0 8px' } }, 'Resize'), modeSel, sizeRow);
      if (target === 'jpg' || target === 'webp') {
        const q = h('input', { type: 'range', min: '30', max: '100', step: '5', value: String(Math.round(imgOpt.quality * 100)), style: { width: '220px', accentColor: 'var(--accent)' } });
        const ql = h('strong', {}, `${Math.round(imgOpt.quality * 100)}%`);
        q.addEventListener('input', () => { imgOpt.quality = +q.value / 100; ql.textContent = `${q.value}%`; });
        optsBox.append(h('h4', { style: { margin: '16px 0 8px' } }, 'Quality'), h('div', { class: 'row' }, q, ql, h('span', { class: 'muted', style: { fontSize: '13px' } }, 'Lower = smaller file')));
      }
      const bg = h('input', { type: 'checkbox', checked: imgOpt.removeBg });
      bg.addEventListener('change', () => { imgOpt.removeBg = bg.checked; });
      optsBox.append(h('label', { class: 'opt', style: { marginTop: '14px' } }, bg,
        h('div', {}, h('strong', {}, 'Remove background (AI)'), h('small', {}, target === 'jpg' ? 'JPG has no transparency, so the background becomes white. Choose PNG or WebP to keep it transparent.' : 'Keeps the main subject and makes the background transparent. The first use downloads the AI model (about 20 MB).'))));
    }
    goBtn.disabled = !target || !files.length;
    if (files.length > 1 && target && files.every((f) => fileKind(f.name) === 'image')) goBtn.lastChild.textContent = ['png', 'jpg', 'webp'].includes(target) ? `Convert ${files.length} images` : `Combine ${files.length} images`;
    else goBtn.lastChild.textContent = files.length > 1 ? `Convert ${files.length} files` : 'Convert';
  }

  async function run() {
    const b = busy('Converting…');
    try {
      const results = await convertFiles(files, target, { layout, onProgress: b.update, image: imgOpt });
      resultBox.replaceChildren(h('div', { class: 'conv-card' },
        h('h3', { style: { marginTop: 0 } }, 'Done'),
        ...results.map((r) => {
          const outKind = fileKind(r.name);
          return h('div', { class: 'conv-file' },
            h('div', { html: icon('check', 18), style: { color: 'var(--success)' } }),
            h('div', { class: 'name' }, r.name),
            outKind && loaders[outKind] ? h('button', { class: 'btn', onclick: () => openFile(new File([r.blob], r.name, { type: r.blob.type })) }, 'Open in editor') : null,
            h('button', { class: 'btn btn-primary', onclick: () => downloadBlob(r.blob, r.name) }, h('span', { html: icon('download', 16) }), 'Download'));
        })));
      for (const r of results) downloadBlob(r.blob, r.name);
      resultBox.scrollIntoView({ behavior: 'smooth' });
    } catch (err) {
      console.error(err);
      if (!handleStale(err)) toast(`Conversion failed: ${err.message}`, 'error', 6000);
    } finally { b.close(); }
  }

  const matrix = h('table', { class: 'matrix' },
    h('tr', {}, h('th', {}, 'From'), h('th', {}, 'To')),
    [['PDF', 'Word, PowerPoint, Excel, CSV, Text, HTML, Markdown, PNG/JPG'],
      ['Word / HTML / Text / Markdown', 'PDF, PowerPoint, Excel, CSV, HTML, Text, Markdown, Word'],
      ['Excel / CSV / ODS', 'PDF, Word, PowerPoint, Excel, CSV, ODS, HTML, Text'],
      ['PowerPoint', 'PDF, Word, Excel, HTML, Text, PNG/JPG'],
      ['Images', 'PDF (combined), Word, PowerPoint']].map(([a, b2]) => h('tr', {}, h('td', {}, a), h('td', {}, b2))));

  homeHost.append(h('div', { class: 'conv' },
    h('header', { class: 'home-header' },
      h('button', { class: 'icon-btn', 'aria-label': 'Back', html: icon('back', 20), onclick: () => { location.hash = '#/'; } }),
      h('div', { class: 'app-badge k-convert', html: icon('convert', 18) }),
      h('h2', { style: { margin: 0, fontSize: '19px' } }, 'Convert files'),
    ),
    h('div', { class: 'conv-card' }, h('h3', { style: { marginTop: 0 } }, '1. Add files'), drop, fileList),
    stepTarget,
    resultBox,
    h('div', { class: 'conv-card' }, h('h3', { style: { marginTop: 0 } }, 'Supported conversions'), matrix,
      h('p', { class: 'muted', style: { fontSize: '13px', lineHeight: 1.5 } }, 'All conversions run privately in your browser. Converting from PDF recovers text, headings, lists and table layout as well as it can. Pick "Exact look" when the page design matters more than editing.')),
  ));
  refresh();
  return {};
}


// ---------------- Google Drive card ----------------

async function connectDrive() {
  const b = busy('Connecting to Google Drive…');
  try {
    await drive.connect();
    b.update('Preparing your MuzeOffice folder…');
    await drive.ensureFolder();
    b.close();
    toast('Google Drive connected. Files you open are saved to Drive automatically.', 'success', 5000);
  } catch (err) {
    console.error(err);
    toast(err.message || 'Could not connect to Google Drive', 'error', 6000);
  } finally { b.close(); }
}

const MIME_KIND = (f) => {
  const m = f.mimeType || '';
  if (m.includes('pdf')) return 'pdf';
  if (m.includes('spreadsheet') || m.includes('excel') || m.includes('csv')) return 'sheet';
  if (m.includes('presentation')) return 'slides';
  if (m.startsWith('image/')) return 'image';
  return 'doc';
};

function driveCard(homeRefresh) {
  const el = h('section', { class: 'drive-card', hidden: !drive.state().configured });
  let files = null;
  let showAll = false;
  async function renameDriveFile(f) {
    const ext = (f.name.match(/\.\w+$/) || [''])[0];
    const n = await promptText('Rename in Google Drive', 'Name', f.name.replace(/\.\w+$/, ''));
    if (!n?.trim()) return;
    try {
      const res = await drive.rename(f.id, n.trim() + ext);
      for (const r of await listRecords()) if (r.drive?.id === f.id) { const rec = tabs.find((t) => t.id === r.id)?.record || await getRecord(r.id); rec.name = n.trim(); rec.drive = { ...rec.drive, name: res.name, modifiedTime: res.modifiedTime }; await saveRecord(rec, { touch: false }); window.dispatchEvent(new CustomEvent('muze:renamed', { detail: { id: r.id, name: rec.name } })); }
      files = null; render(); homeRefresh?.();
    } catch (e) { toast(`Rename failed: ${e.message}`, 'error'); }
  }
  async function removeDriveFile(f) {
    const ok = await confirmBox('Remove from Google Drive?', `"${f.name}" will be moved to your Google Drive trash (you can restore it from Drive's Trash for 30 days). A copy on this device, if any, is kept and won't be uploaded again unless you choose "Save to Google Drive".`, 'Remove', true);
    if (!ok) return;
    try {
      await drive.trash(f.id);
      await unlinkLocal(f.id);
      toast('Moved to Google Drive trash', 'success');
      files = null; render(); homeRefresh?.();
    } catch (e) { toast(`Could not remove: ${e.message}`, 'error'); }
  }
  async function render() {
    const st = drive.state();
    el.hidden = !st.configured;
    if (!st.configured) return;
    const head = h('div', { class: 'drive-head' }, h('div', { class: 'drive-logo', html: icon('cloud', 22) }));
    el.replaceChildren(head);
    if (!st.linked) {
      head.append(
        h('div', { class: 'drive-text' }, h('strong', {}, 'Save your files to Google Drive'), h('span', {}, 'Open and edit them on any phone or computer. Files are kept in a "MuzeOffice" folder in your own Drive.')),
        h('button', { class: 'btn btn-primary', onclick: connectDrive }, 'Connect Google Drive'));
      return;
    }
    const who = st.user?.email || 'Google Drive';
    if (!st.connected) {
      head.append(
        h('div', { class: 'drive-text' }, h('strong', {}, 'Google Drive'), h('span', {}, `${who} · tap Reconnect to sync your latest changes`)),
        h('button', { class: 'btn btn-primary', onclick: connectDrive }, 'Reconnect'),
        h('button', { class: 'btn', onclick: () => disconnectDrive() }, 'Disconnect'));
      return;
    }
    head.append(
      h('div', { class: 'drive-text' }, h('strong', {}, 'Google Drive'), h('span', {}, `${who} · files you open are saved to Drive automatically`)),
      h('button', { class: 'btn btn-primary', onclick: async () => { try { for (const f of await drive.pick()) await openDriveFile(f); } catch (e) { toast(e.message, 'error'); } } }, h('span', { html: icon('open', 16) }), h('span', { class: 'btn-text' }, 'Open from Drive')),
      h('button', { class: 'icon-btn', title: 'Refresh', 'aria-label': 'Refresh', html: icon('refresh', 18), onclick: () => { files = null; render(); } }),
      h('button', { class: 'btn', onclick: () => disconnectDrive() }, 'Disconnect'));
    const list = h('div', { class: 'drive-files' }, h('div', { class: 'muted', style: { padding: '10px 4px' } }, 'Loading your Drive files…'));
    el.append(list);
    try {
      files ||= await drive.listFiles();
      list.replaceChildren();
      if (!files.length) { list.append(h('div', { class: 'muted', style: { padding: '10px 4px' } }, 'No MuzeOffice files in your Drive yet. Create or open a file and it will be saved there.')); return; }
      for (const f of showAll ? files : files.slice(0, 12)) {
        const k = MIME_KIND(f);
        const meta = KIND_META[k] || { icon: 'image', cls: 'k-image' };
        const more = h('button', { class: 'icon-btn drive-more', title: 'More actions', 'aria-label': `More actions for ${f.name}`, html: icon('more', 16) });
        more.addEventListener('click', (e) => {
          e.stopPropagation();
          dropdown(more, [
            { label: 'Open', icon: icon('open', 16), action: () => openDriveFile(f) },
            { label: 'Rename', icon: icon('text', 16), action: () => renameDriveFile(f) },
            '-',
            { label: 'Remove from Google Drive', icon: icon('trash', 16), action: () => removeDriveFile(f) },
          ]);
        });
        list.append(h('div', { class: 'drive-file', role: 'button', tabindex: 0, title: f.name, onclick: () => openDriveFile(f), onkeydown: (e) => { if (e.key === 'Enter') openDriveFile(f); } },
          h('div', { class: `kicon ${meta.cls}`, html: icon(meta.icon, 15) }),
          h('span', { class: 'name' }, f.name),
          h('span', { class: 'date' }, formatDate(new Date(f.modifiedTime).getTime())),
          more));
      }
      if (files.length > 12) el.append(h('div', { style: { textAlign: 'center', marginTop: '10px' } }, h('button', { class: 'btn', onclick: () => { showAll = !showAll; render(); } }, showAll ? 'Show fewer' : `Show all ${files.length} files`)));
    } catch (err) {
      list.replaceChildren(h('div', { class: 'muted', style: { padding: '10px 4px' } }, err instanceof drive.DriveAuthError ? 'Session expired. Tap Reconnect.' : `Could not load Drive files: ${err.message}`));
    }
  }
  async function disconnectDrive() {
    if (!(await confirmBox('Disconnect Google Drive?', 'MuzeOffice will stop saving to Drive on this device. Your files stay in your Drive and on this device.', 'Disconnect'))) return;
    await drive.disconnect();
  }
  const off = drive.onChange(() => { files = null; render(); });
  render();
  return { el, destroy: off, reload: () => { files = null; render(); } };
}

// ---------------- boot ----------------

initSync({ loadEditor, openFile, navigate: (id) => { location.hash = `#/edit/${id}`; }, openIds: () => tabs.map((t) => t.id), liveRecord: (id) => tabs.find((t) => t.id === id && t.view)?.record, closeTab });
window.addEventListener('hashchange', route);
route();
requestPersistence();
// Re-open a file that was being opened when the app reloaded itself to update.
takePendingFile().then((f) => { if (f) openFile(f); }).catch(() => {});

// Open files passed by the OS when installed ("Open with MuzeOffice").
if ('launchQueue' in window) {
  window.launchQueue.setConsumer(async (params) => {
    for (const handle of params.files || []) {
      const file = await handle.getFile();
      await openFile(file);
      break;
    }
  });
}

// Global drag & drop: drop a file anywhere on the home screen to open it.
document.addEventListener('dragover', (e) => { if (!location.hash || location.hash === '#/') e.preventDefault(); });
document.addEventListener('drop', (e) => {
  if ((location.hash && location.hash !== '#/') || e.defaultPrevented) return;
  e.preventDefault();
  const f = e.dataTransfer?.files?.[0];
  if (f) openFile(f);
});

// ---------------- updates ----------------
// New versions activate immediately (so features like Android sharing work right away).
// The page reloads into the new version on the home screen; inside an editor we never
// reload on our own: an "Update ready" button appears instead.

function onUpdateActivated() {
  if (!location.hash.startsWith('#/edit/')) { flushAll().finally(() => location.reload()); return; }
  updateReady = true;
  window.__muzeUpdateReady = true;
  window.dispatchEvent(new CustomEvent('muze:update-ready'));
}
window.addEventListener('muze:reload', () => location.reload());

if ('serviceWorker' in navigator && import.meta.env.PROD) {
  const wb = new Workbox(`${import.meta.env.BASE_URL}sw.js`, { scope: import.meta.env.BASE_URL });
  wb.addEventListener('activated', (e) => {
    if (e.isUpdate || e.isExternal) onUpdateActivated();
    else toast('MuzeOffice is ready to work offline', 'success');
  });
  wb.register().catch((err) => console.warn('Service worker registration failed', err));
  const check = () => wb.update().catch(() => {});
  setInterval(check, 30 * 60 * 1000);
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') check(); });
}
