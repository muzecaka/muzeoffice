// Keeps local files in step with Google Drive.
//
// - Every local save marks the file "dirty" and schedules an upload a few seconds later.
// - Files are stored in Drive as real Office/PDF files (.docx .xlsx .pptx .pdf) in a "MuzeOffice" folder.
// - Offline or signed-out changes stay queued and upload when Drive is available again.
// - If the Drive copy changed on another device since our last sync, we never overwrite it:
//   this device's version is saved alongside it as a "conflict copy".

import * as drive from './drive.js';
import { getRecord, saveRecord, listRecords } from './storage.js';
import { toast, MIME, sanitizeFileName, fileKind, extOf, baseName, modal, busy } from './util.js';

export const SAVE_EXT = { doc: 'docx', sheet: 'xlsx', slides: 'pptx', pdf: 'pdf', image: 'png' };

let deps = null; // { loadEditor, openFile, navigate }
export function initSync(d) {
  deps = d;
  window.addEventListener('online', () => syncAll());
  drive.onChange((st) => { if (st.connected) syncAll(); });
  drive.warmUp();
}

// ---------- status ----------
const status = new Map();
export const statusOf = (id) => status.get(id);
function setStatus(id, state, extra = {}) {
  status.set(id, state);
  window.dispatchEvent(new CustomEvent('muze:sync', { detail: { id, state, ...extra } }));
}

/** What the editor should show for a file that was just saved locally. */
export function idleState() {
  const st = drive.state();
  if (!st.configured || !st.linked) return 'local';
  if (!navigator.onLine) return 'offline';
  return st.connected ? 'pending' : 'needs-auth';
}

// ---------- scheduling ----------
const timers = new Map();
const running = new Map();

/** Called after every local save of a record (the live object from the editor). */
export function recordChanged(record) {
  record.sync = { ...(record.sync || {}), dirty: true };
  const st = drive.state();
  if (!st.configured || !st.linked) return;
  // Removed from Drive by the user: keep it local until they choose "Save to Google Drive".
  if (record.sync.excluded) return;
  clearTimeout(timers.get(record.id));
  setStatus(record.id, idleState());
  timers.set(record.id, setTimeout(() => syncNow(record.id, record), 3000));
}

export async function syncNow(id, live) {
  if (running.has(id)) { running.get(id).again = live || true; return; }
  const job = { again: null };
  running.set(id, job);
  try {
    await syncOnce(id, live);
  } catch (err) {
    console.error('Drive sync failed', err);
    if (err instanceof drive.DriveAuthError) setStatus(id, 'needs-auth');
    else if (!navigator.onLine) setStatus(id, 'offline');
    else setStatus(id, 'error', { message: err.message });
  } finally {
    running.delete(id);
    if (job.again) syncNow(id, job.again === true ? undefined : job.again);
  }
}

async function syncOnce(id, live) {
  const st = drive.state();
  if (!st.configured || !st.linked) return;
  if (!navigator.onLine) { setStatus(id, 'offline'); return; }
  if (!st.connected) { setStatus(id, 'needs-auth'); return; }
  // Always use the open editor's own record object when the file is open, so the
  // Drive link we store is never overwritten by the editor's next save.
  const rec = live || deps?.liveRecord?.(id) || await getRecord(id);
  if (!rec || !rec.sync?.dirty) { if (rec?.drive) setStatus(id, 'synced'); return; }

  setStatus(id, 'syncing');
  const version = rec.updated;
  const mod = await deps.loadEditor(rec.kind);
  const { blob, name: dlName } = await mod.download(rec);
  const ext = extOf(dlName) || SAVE_EXT[rec.kind];
  const mimeType = MIME[ext];
  const name = `${sanitizeFileName(rec.name)}.${ext}`;

  let link = rec.drive;
  let conflict = false;
  if (link?.id) {
    try {
      const meta = await drive.getMeta(link.id);
      if (meta.trashed) link = null;
      else if (link.modifiedTime && meta.modifiedTime !== link.modifiedTime) conflict = true;
    } catch (err) {
      if (err.status === 404) link = null; else throw err;
    }
  }

  let res;
  if (link?.id && !conflict) {
    res = await drive.upload({ id: link.id, name, blob, mimeType });
  } else {
    const folder = await drive.ensureFolder();
    const stamp = new Date().toLocaleString([], { year: 'numeric', month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit' }).replace(/[/:]/g, '-');
    const fname = conflict ? `${sanitizeFileName(rec.name)} (this device ${stamp}).${ext}` : name;
    res = await drive.upload({ name: fname, blob, mimeType, parents: [folder] });
    if (conflict) {
      rec.name = baseName(fname);
      toast(`"${link.name || name}" was changed on another device, so this version was saved separately as "${fname}".`, 'info', 9000);
    }
  }
  rec.drive = { id: res.id, name: res.name, modifiedTime: res.modifiedTime };
  if (rec.updated === version) rec.sync = { dirty: false, syncedAt: Date.now() };
  await saveRecord(rec, { touch: false });
  setStatus(id, rec.sync.dirty ? 'pending' : 'synced', { renamed: conflict ? rec.name : undefined });
  if (rec.sync.dirty) recordChanged(rec);
}

/**
 * Automatic sync covers only:
 *  - files currently open in a tab, and
 *  - files already saved in Drive that have unsynced edits (e.g. made offline).
 * Other local files are never uploaded unless the user chooses "Save to Google Drive".
 */
let syncingAll = false;
export async function syncAll() {
  if (syncingAll || !drive.isConnected() || !navigator.onLine) return;
  syncingAll = true;
  try {
    const open = new Set(deps?.openIds?.() || []);
    for (const r of await listRecords()) {
      if (r.sync?.excluded) continue;
      if (open.has(r.id) && !r.drive) { await saveToDrive(r.id); continue; }
      if (r.sync?.dirty && (r.drive || open.has(r.id))) await syncNow(r.id);
    }
  } finally { syncingAll = false; }
}

/** Uploads one file on request (Home → ⋯ → Save to Google Drive), even if it is closed. */
export async function saveToDrive(id) {
  const rec = deps?.liveRecord?.(id) || await getRecord(id);
  if (!rec) return;
  rec.sync = { dirty: true };
  await saveRecord(rec, { touch: false });
  await syncNow(id);
}

/** Forget the Drive link of a local file (used after the Drive copy is removed). */
export async function unlinkLocal(driveId) {
  for (const r of await listRecords()) {
    if (r.drive?.id !== driveId) continue;
    const rec = deps?.liveRecord?.(r.id) || await getRecord(r.id);
    delete rec.drive;
    rec.sync = { dirty: false, excluded: true };
    await saveRecord(rec, { touch: false });
    window.dispatchEvent(new CustomEvent('muze:unlinked', { detail: { id: r.id } }));
  }
}

// ---------- opening from Drive ----------

/** Opens a Drive file, reusing (and refreshing) the local copy when one exists. */
export async function openDriveFile(meta) {
  const local = (await listRecords()).find((r) => r.drive?.id === meta.id);
  const b = busy(`Opening ${meta.name}…`);
  try {
    if (!meta.modifiedTime) Object.assign(meta, await drive.getMeta(meta.id));
    if (local) {
      if (local.drive.modifiedTime === meta.modifiedTime) { deps.navigate(local.id); return; }
      // A newer version is in Drive: close an open tab first so it can't overwrite the refresh.
      if (deps?.liveRecord?.(local.id)) await deps.closeTab?.(local.id);
      const full = await getRecord(local.id);
      if (full.sync?.dirty) {
        b.close();
        const choice = await modal({
          title: 'Two different versions',
          body: `"${meta.name}" was changed in Google Drive, and this device also has changes that haven't been uploaded. Which version do you want to open?`,
          actions: [{ label: 'This device', value: 'local' }, { label: 'Google Drive', primary: true, value: 'drive' }],
        });
        if (choice === 'local') { deps.navigate(local.id); return; }
        if (choice !== 'drive') return;
      }
      const file = await drive.download(meta);
      const mod = await deps.loadEditor(full.kind);
      full.data = await mod.importFile(file);
      full.drive = { id: meta.id, name: meta.name, modifiedTime: meta.modifiedTime };
      full.sync = { dirty: false, syncedAt: Date.now() };
      await saveRecord(full);
      deps.navigate(full.id);
      return;
    }
    const file = await drive.download(meta);
    const kind = fileKind(file.name);
    if (!kind) throw new Error(`MuzeOffice can't open .${extOf(file.name) || '?'} files`);
    const mod = await deps.loadEditor(kind);
    const data = await mod.importFile(file);
    // Only link when saving back keeps the same format (e.g. .docx stays .docx).
    const linkable = !drive.GOOGLE_NATIVE[meta.mimeType] && (kind === 'image' ? ['png', 'jpg', 'jpeg', 'webp'].includes(extOf(file.name)) : extOf(file.name) === SAVE_EXT[kind]);
    const rec = { id: crypto.randomUUID?.() || String(Date.now()), name: baseName(file.name), kind, data };
    if (linkable) rec.drive = { id: meta.id, name: meta.name, modifiedTime: meta.modifiedTime };
    rec.sync = { dirty: !linkable };
    await saveRecord(rec);
    deps.navigate(rec.id);
    if (linkable && kind !== 'pdf') toast('Your edits will save back to this file in Google Drive. Earlier versions stay in Drive\'s version history.', 'info', 7000);
    else if (!linkable) toast(`Opened a copy. Your edits will be saved to Drive as "${rec.name}.${SAVE_EXT[kind]}".`, 'info', 7000);
  } catch (err) {
    console.error(err);
    if (err instanceof drive.DriveAuthError) toast('Please reconnect Google Drive and try again', 'error');
    else toast(`Could not open ${meta.name}: ${err.message}`, 'error', 6000);
  } finally { b.close(); }
}
