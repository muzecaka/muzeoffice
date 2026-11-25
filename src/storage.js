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
export function saveRecord(record) {
  record.updated = Date.now();
  return tx('readwrite', (s) => s.put(record));
}

export const getRecord = (id) => tx('readonly', (s) => s.get(id));
export const deleteRecord = (id) => tx('readwrite', (s) => s.delete(id));

/** Lists records without their (possibly large) data payload. */
export async function listRecords() {
  const all = await tx('readonly', (s) => s.getAll());
  return (all || [])
    .map(({ id, name, kind, updated }) => ({ id, name, kind, updated }))
    .sort((a, b) => b.updated - a.updated);
}

export async function requestPersistence() {
  try { if (navigator.storage?.persist) await navigator.storage.persist(); } catch { /* ignore */ }
}
