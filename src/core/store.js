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
export const delBlob = (id) => tx('readwrite', s => s.delete(id));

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
  try { await delBlob(id); } catch {}
}
export async function clearRecent() {
  for (const f of listRecent()) { try { await delBlob(f.id); } catch {} }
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
