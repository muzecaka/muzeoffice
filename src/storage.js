// Local-only persistence in IndexedDB. Nothing ever leaves the device.

const DB_NAME = 'muzeoffice';
const STORE = 'files';
let dbPromise;

function db() {
  if (!dbPromise) {
    dbPromise = new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => {
        const s = req.result.createObjectStore(STORE, { keyPath: 'id' });
        s.createIndex('updated', 'updated');
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  return dbPromise;
}

function tx(mode, fn) {
  return db().then((d) => new Promise((resolve, reject) => {
    const t = d.transaction(STORE, mode);
    const req = fn(t.objectStore(STORE));
    t.oncomplete = () => resolve(req?.result);
    t.onerror = () => reject(t.error);
    t.onabort = () => reject(t.error || new Error('Storage transaction aborted'));
  }));
}

/** record: { id, name, kind: 'doc'|'sheet'|'slides'|'pdf', data, updated } */
export async function saveRecord(record, { touch = true } = {}) {
  if (touch || !record.updated) record.updated = Date.now();
  try {
    return await tx('readwrite', (s) => s.put(record));
  } catch (err) {
    // A link to a file on the computer can't be stored in every browser: keep it in memory only.
    if (err?.name !== 'DataCloneError' || !record.handle) throw err;
    const { handle, ...rest } = record;
    return tx('readwrite', (s) => s.put(rest));
  }
}

export const getRecord = (id) => tx('readonly', (s) => s.get(id));
export const deleteRecord = (id) => tx('readwrite', (s) => s.delete(id));

const PENDING = '__pending_open';

/** Holds a file across a page reload (used when the app reloads itself to update). */
export function savePendingFile(file) {
  return tx('readwrite', (s) => s.put({ id: PENDING, file, name: file.name, type: file.type, updated: Date.now() }));
}
export async function takePendingFile() {
  const rec = await tx('readonly', (s) => s.get(PENDING));
  if (!rec) return null;
  await tx('readwrite', (s) => s.delete(PENDING));
  if (Date.now() - rec.updated > 5 * 60 * 1000) return null;
  return new File([rec.file], rec.name, { type: rec.type });
}

/** Lists records without their (possibly large) data payload. */
export async function listRecords() {
  const all = (await tx('readonly', (s) => s.getAll()) || []).filter((r) => r.id !== PENDING);
  return all
    .map(({ id, name, kind, updated, drive, sync }) => ({ id, name, kind, updated, drive, sync }))
    .sort((a, b) => b.updated - a.updated);
}

export async function requestPersistence() {
  try { if (navigator.storage?.persist) await navigator.storage.persist(); } catch { /* ignore */ }
}
