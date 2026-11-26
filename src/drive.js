// Google Drive client: sign-in (Google Identity Services), files API and Google Picker.
// Runs entirely in the browser. Uses the narrow `drive.file` scope: MuzeOffice can only
// see files it created or that the user explicitly opened with it.

import { GOOGLE, driveConfigured } from './config.js';

const SCOPE = 'https://www.googleapis.com/auth/drive.file';
const API = 'https://www.googleapis.com/drive/v3';
const UPLOAD = 'https://www.googleapis.com/upload/drive/v3';
const FOLDER_MIME = 'application/vnd.google-apps.folder';
const STORE_KEY = 'muze-drive';

export const GOOGLE_NATIVE = {
  'application/vnd.google-apps.document': { ext: 'docx', mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
  'application/vnd.google-apps.spreadsheet': { ext: 'xlsx', mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
  'application/vnd.google-apps.presentation': { ext: 'pptx', mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' },
};

export const OPENABLE_MIMES = [
  'application/pdf',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  'application/vnd.ms-excel', 'application/vnd.oasis.opendocument.spreadsheet',
  'text/csv', 'text/plain', 'text/markdown', 'text/html',
  'image/png', 'image/jpeg', 'image/webp',
  ...Object.keys(GOOGLE_NATIVE),
];

export class DriveAuthError extends Error {
  constructor(msg = 'Google Drive sign-in needed') { super(msg); this.name = 'DriveAuthError'; }
}

// ---------- state ----------
let token = null; // { access_token, expires_at }
let user = null; // { name, email, photo }
const listeners = new Set();
let saved = (() => { try { return JSON.parse(localStorage.getItem(STORE_KEY) || 'null') || {}; } catch { return {}; } })();

function persist(v) { try { if (v) localStorage.setItem(STORE_KEY, JSON.stringify(v)); else localStorage.removeItem(STORE_KEY); } catch { /* ignore */ } }
function emit() { for (const fn of listeners) { try { fn(state()); } catch (e) { console.error(e); } } }

export function state() {
  return {
    configured: driveConfigured(),
    /** The user linked Drive on this device (may need a click to refresh the session). */
    linked: !!saved.linked,
    /** We currently hold a valid access token. */
    connected: !!token && token.expires_at > Date.now(),
    user: user || (saved.email ? { email: saved.email, name: saved.name, photo: saved.photo } : null),
    folderId: saved.folderId || null,
  };
}
export const onChange = (fn) => { listeners.add(fn); return () => listeners.delete(fn); };
export const isConnected = () => state().connected;

// ---------- scripts ----------
const scripts = {};
function loadScript(src) {
  scripts[src] ||= new Promise((resolve, reject) => {
    const s = document.createElement('script');
    s.src = src; s.async = true; s.defer = true;
    s.onload = resolve;
    s.onerror = () => { delete scripts[src]; reject(new Error('Could not reach Google. Check your internet connection.')); };
    document.head.append(s);
  });
  return scripts[src];
}
const loadGis = () => loadScript('https://accounts.google.com/gsi/client');
const loadGapi = () => loadScript('https://apis.google.com/js/api.js');

/** Preloads Google's sign-in script so a later click can open the popup immediately. */
export function warmUp() {
  if (driveConfigured() && navigator.onLine) loadGis().catch(() => {});
}

// ---------- auth ----------
let tokenClient = null;
let pending = null;

function getTokenClient() {
  if (tokenClient) return tokenClient;
  tokenClient = window.google.accounts.oauth2.initTokenClient({
    client_id: GOOGLE.clientId,
    scope: SCOPE,
    callback: (resp) => {
      const p = pending; pending = null;
      if (resp.error) { p?.reject(new Error(resp.error_description || resp.error)); return; }
      token = { access_token: resp.access_token, expires_at: Date.now() + (Number(resp.expires_in || 3600) - 120) * 1000 };
      p?.resolve(token);
    },
    error_callback: (err) => {
      const p = pending; pending = null;
      p?.reject(new Error(err?.type === 'popup_closed' ? 'Sign-in was cancelled' : err?.type === 'popup_failed_to_open' ? 'The sign-in window was blocked. Allow pop-ups for this site and try again.' : (err?.message || 'Sign-in failed')));
    },
  });
  return tokenClient;
}

/** Signs in (or silently refreshes the session). Call from a click/tap. */
export async function connect({ forceConsent = false } = {}) {
  if (!driveConfigured()) throw new Error('Google Drive is not set up for this site yet');
  if (!navigator.onLine) throw new Error('You are offline');
  await loadGis();
  const client = getTokenClient();
  await new Promise((resolve, reject) => {
    pending = { resolve, reject };
    client.requestAccessToken({ prompt: forceConsent || !saved.linked ? 'consent' : '', login_hint: saved.email || undefined });
  });
  const about = await api('/about?fields=user(displayName,emailAddress,photoLink)');
  user = { name: about.user?.displayName, email: about.user?.emailAddress, photo: about.user?.photoLink };
  writeSaved({ linked: true, email: user.email, name: user.name, photo: user.photo });
  emit();
  return state();
}

function writeSaved(patch) {
  saved = { ...saved, ...patch };
  persist(saved);
}

export async function disconnect() {
  try { if (token && window.google?.accounts?.oauth2) window.google.accounts.oauth2.revoke(token.access_token, () => {}); } catch { /* ignore */ }
  token = null;
  user = null;
  saved = {};
  persist(null);
  try { localStorage.removeItem('muze-drive-files'); } catch { /* ignore */ }
  emit();
}

// ---------- REST ----------
async function api(path, { method = 'GET', body, headers = {}, raw = false, base = API } = {}) {
  if (!token || token.expires_at <= Date.now()) { token = null; emit(); throw new DriveAuthError(); }
  const res = await fetch(path.startsWith('http') ? path : base + path, {
    method, body,
    headers: { Authorization: `Bearer ${token.access_token}`, ...headers },
  });
  if (res.status === 401) { token = null; emit(); throw new DriveAuthError(); }
  if (!res.ok) {
    let msg = `Google Drive error ${res.status}`;
    try { msg = (await res.json()).error?.message || msg; } catch { /* ignore */ }
    const err = new Error(msg);
    err.status = res.status;
    throw err;
  }
  return raw ? res : res.status === 204 ? null : res.json();
}

const q = (s) => encodeURIComponent(s);
const FILE_FIELDS = 'id,name,mimeType,modifiedTime,size,parents,trashed';

/** Finds or creates the "MuzeOffice" folder in the user's Drive. */
export async function ensureFolder() {
  const cur = saved.folderId;
  if (cur) {
    try { const f = await api(`/files/${cur}?fields=id,trashed`); if (!f.trashed) return cur; } catch (e) { if (e instanceof DriveAuthError) throw e; }
  }
  const found = await api(`/files?q=${q(`mimeType='${FOLDER_MIME}' and name='MuzeOffice' and trashed=false`)}&fields=files(id)&spaces=drive`);
  let id = found.files?.[0]?.id;
  if (!id) {
    const created = await api('/files?fields=id', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ name: 'MuzeOffice', mimeType: FOLDER_MIME }) });
    id = created.id;
  }
  writeSaved({ folderId: id });
  return id;
}

/** Files MuzeOffice can access (created by it or opened with it), newest first. */
export async function listFiles() {
  const res = await api(`/files?q=${q(`trashed=false and mimeType!='${FOLDER_MIME}'`)}&orderBy=modifiedTime desc&pageSize=100&fields=files(${FILE_FIELDS})&spaces=drive`);
  return res.files || [];
}

export const getMeta = (id) => api(`/files/${id}?fields=${FILE_FIELDS}`);

/** Moves a file to the user's Drive trash (restorable from Drive for 30 days). */
export const trash = (id) => api(`/files/${id}?fields=${FILE_FIELDS}`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ trashed: true }) });

export const rename = (id, name) => api(`/files/${id}?fields=${FILE_FIELDS}`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ name }) });

/** Creates (no id) or updates (id) a file using a resumable upload (works for large files). */
export async function upload({ id, name, blob, mimeType, parents }) {
  const meta = id ? { name } : { name, mimeType, parents };
  const init = await api(`${UPLOAD}/files${id ? `/${id}` : ''}?uploadType=resumable&fields=${FILE_FIELDS}`, {
    method: id ? 'PATCH' : 'POST',
    headers: { 'Content-Type': 'application/json; charset=UTF-8', 'X-Upload-Content-Type': mimeType, 'X-Upload-Content-Length': String(blob.size) },
    body: JSON.stringify(meta),
    raw: true,
  });
  const location = init.headers.get('Location');
  if (!location) throw new Error('Google Drive did not accept the upload');
  const res = await fetch(location, { method: 'PUT', headers: { 'Content-Type': mimeType }, body: blob });
  if (res.status === 401) { token = null; emit(); throw new DriveAuthError(); }
  if (!res.ok) throw new Error(`Upload failed (${res.status})`);
  return res.json();
}

/** Downloads a Drive file as a File. Google Docs/Sheets/Slides are exported to Office formats. */
export async function download(file) {
  const native = GOOGLE_NATIVE[file.mimeType];
  if (native) {
    const res = await api(`/files/${file.id}/export?mimeType=${q(native.mime)}`, { raw: true });
    const name = /\.\w+$/.test(file.name) ? file.name.replace(/\.\w+$/, `.${native.ext}`) : `${file.name}.${native.ext}`;
    return new File([await res.blob()], name, { type: native.mime });
  }
  const res = await api(`/files/${file.id}?alt=media`, { raw: true });
  return new File([await res.blob()], file.name, { type: file.mimeType });
}

// ---------- Picker ----------
export async function pick() {
  if (!state().connected) await connect();
  await loadGapi();
  await new Promise((resolve, reject) => window.gapi.load('picker', { callback: resolve, onerror: reject }));
  const P = window.google.picker;
  return new Promise((resolve) => {
    const view = new P.DocsView(P.ViewId.DOCS).setIncludeFolders(true).setSelectFolderEnabled(false).setMimeTypes(OPENABLE_MIMES.join(','));
    const builder = new P.PickerBuilder()
      .addView(view)
      .setOAuthToken(token.access_token)
      .setDeveloperKey(GOOGLE.apiKey)
      .setTitle('Open from Google Drive')
      .setCallback((data) => {
        if (data[P.Response.ACTION] === P.Action.PICKED) {
          resolve(data[P.Response.DOCUMENTS].map((d) => ({ id: d[P.Document.ID], name: d[P.Document.NAME], mimeType: d[P.Document.MIME_TYPE] })));
        } else if (data[P.Response.ACTION] === P.Action.CANCEL) resolve([]);
      });
    if (GOOGLE.appId) builder.setAppId(GOOGLE.appId);
    builder.build().setVisible(true);
  });
}
