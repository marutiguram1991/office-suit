// Local persistence: file bytes in IndexedDB, metadata + settings in localStorage.
const DB_NAME = 'officemate';
const STORE = 'files';
let dbp = null;

function db() {
  if (!dbp) {
    dbp = new Promise((resolve, reject) => {
      const r = indexedDB.open(DB_NAME, 1);
      r.onupgradeneeded = () => r.result.createObjectStore(STORE);
      r.onsuccess = () => resolve(r.result);
      r.onerror = () => reject(r.error);
    });
  }
  return dbp;
}
async function tx(mode, fn) {
  const d = await db();
  return new Promise((resolve, reject) => {
    const t = d.transaction(STORE, mode);
    const req = fn(t.objectStore(STORE));
    t.oncomplete = () => resolve(req && req.result);
    t.onerror = () => reject(t.error);
  });
}
export const putBlob = (id, blob) => tx('readwrite', s => s.put(blob, id));
export const getBlob = (id) => tx('readonly', s => s.get(id));
/** Key of the small picture of a file's first page. It goes when the file goes. */
export const thumbId = (id) => 'th_' + id;
export const dropThumb = (id) => tx('readwrite', s => s.delete(thumbId(id)));
export const delBlob = (id) => tx('readwrite', s => { s.delete(thumbId(id)); return s.delete(id); });

/** Key of the untouched original, kept from before OfficeMate first wrote over a file. */
export const backupId = (id) => 'bak_' + id;

const RKEY = 'om_recent_v1';
export function listRecent() {
  try { return JSON.parse(localStorage.getItem(RKEY) || '[]'); } catch { return []; }
}
function saveRecent(list) { localStorage.setItem(RKEY, JSON.stringify(list)); }
export function getMeta(id) { return listRecent().find(f => f.id === id); }
export function upsertRecent(meta) {
  const list = listRecent().filter(f => f.id !== meta.id);
  const prev = listRecent().find(f => f.id === meta.id) || {};
  list.unshift({ ...prev, ...meta, opened: Date.now() });
  saveRecent(list.slice(0, 300));
}
export function patchRecent(id, patch) {
  saveRecent(listRecent().map(f => (f.id === id ? { ...f, ...patch } : f)));
}
export async function removeRecent(id) {
  saveRecent(listRecent().filter(f => f.id !== id));
  try { await delBlob(id); await delBlob(backupId(id)); } catch {}
  await dropVersions(id);
}
/* ---------- Version history: earlier saves of a file, newest first ---------- */
const VKEY = 'om_versions_v1', VMAX = 10, VGAP = 5 * 60e3;
export const versionId = (id, k) => 'ver_' + id + '_' + k;
function allVersions() { try { return JSON.parse(localStorage.getItem(VKEY) || '{}'); } catch { return {}; } }
function saveVersions(id, list) { const a = allVersions(); if (list.length) a[id] = list; else delete a[id]; localStorage.setItem(VKEY, JSON.stringify(a)); }
/** [{ k, t, size, name }]: k is the storage key part, t when that content was saved. */
export function listVersions(id) { return allVersions()[id] || []; }
/** Keep the bytes about to be replaced. force: the first save since the file was opened; otherwise at most one every 5 minutes. */
export async function keepVersion(id, force = false) {
  const list = listVersions(id), now = Date.now();
  if (!force && list[0] && now - list[0].k < VGAP) return false;
  const old = await getBlob(id); if (!old || !old.size) return false;
  const m = getMeta(id) || {};
  await putBlob(versionId(id, now), old);
  list.unshift({ k: now, t: m.updated || now, size: old.size, name: m.name || '' });
  while (list.length > VMAX) { const x = list.pop(); try { await tx('readwrite', s => s.delete(versionId(id, x.k))); } catch {} }
  saveVersions(id, list); return true;
}
export const getVersion = (id, k) => getBlob(versionId(id, k));
export async function deleteVersion(id, k) {
  try { await tx('readwrite', s => s.delete(versionId(id, k))); } catch {}
  saveVersions(id, listVersions(id).filter(v => v.k !== k));
}
/** All earlier versions together: { n, size }. */
export function versionsUsage() { let n = 0, size = 0; for (const l of Object.values(allVersions())) for (const v of l) { n++; size += v.size || 0; } return { n, size }; }
export async function dropAllVersions() { for (const id of Object.keys(allVersions())) await dropVersions(id); }
export async function dropVersions(id) {
  for (const v of listVersions(id)) { try { await tx('readwrite', s => s.delete(versionId(id, v.k))); } catch {} }
  saveVersions(id, []);
}
/* ---------- Recycle bin: deleted files are kept 30 days ---------- */
const TKEY = 'om_trash_v1', TRASH_DAYS = 30;
export function listTrash() { try { return JSON.parse(localStorage.getItem(TKEY) || '[]'); } catch { return []; } }
function saveTrash(list) { localStorage.setItem(TKEY, JSON.stringify(list)); }
export function trashRecent(id) {
  const f = getMeta(id); if (!f) return null;
  saveRecent(listRecent().filter(x => x.id !== id));
  saveTrash([{ ...f, deletedAt: Date.now() }, ...listTrash().filter(x => x.id !== id)]);
  return f;
}
export function restoreTrash(id) {
  const f = listTrash().find(x => x.id === id); if (!f) return null;
  saveTrash(listTrash().filter(x => x.id !== id));
  const { deletedAt, ...meta } = f;
  saveRecent([meta, ...listRecent().filter(x => x.id !== id)]);
  return meta;
}
export async function purgeTrash(id) {
  saveTrash(listTrash().filter(x => x.id !== id));
  try { await delBlob(id); await delBlob(backupId(id)); } catch {}
  await dropVersions(id);
}
export async function emptyTrash() { for (const f of listTrash()) await purgeTrash(f.id); }
export async function autoPurgeTrash() {
  const cut = Date.now() - TRASH_DAYS * 86400e3;
  for (const f of listTrash()) if ((f.deletedAt || 0) < cut) await purgeTrash(f.id);
}
export const trashDaysLeft = (f) => Math.max(0, Math.ceil(((f.deletedAt || 0) + TRASH_DAYS * 86400e3 - Date.now()) / 86400e3));
export async function clearRecent() {
  for (const f of listRecent()) { try { await delBlob(f.id); await delBlob(backupId(f.id)); } catch {} await dropVersions(f.id); }
  saveRecent([]);
}
export const newId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);

const SKEY = 'om_settings_v1';
const defaults = { theme: 'system', author: '', autosave: true, pageView: true, spell: true };
export function getSettings() {
  try { return { ...defaults, ...JSON.parse(localStorage.getItem(SKEY) || '{}') }; } catch { return { ...defaults }; }
}
export function setSetting(k, v) {
  const s = getSettings(); s[k] = v; localStorage.setItem(SKEY, JSON.stringify(s));
}
