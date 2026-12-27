// App lock (PIN) and the encrypted Private folder.
// The PIN is never stored. A random AES-256 key (the "file key") encrypts private files; it is kept wrapped
// with a key derived from the PIN (PBKDF2-SHA256). Unlocking = unwrapping the file key, so a wrong PIN simply fails.
import { icon, h, esc, toast, confirm, closeTopOverlay } from './ui.js';
import { putBlob, getBlob, delBlob, newId } from './store.js';

const LKEY = 'om_lock_v1', PKEY = 'om_private_v1', FKEY = 'om_lock_fails';
const ITER = 210000;
const enc = new TextEncoder(), dec = new TextDecoder();
const b64 = (u8) => btoa(String.fromCharCode(...new Uint8Array(u8)));
const unb64 = (s) => Uint8Array.from(atob(s), c => c.charCodeAt(0));
const rnd = (n) => crypto.getRandomValues(new Uint8Array(n));

let fileKey = null;          // CryptoKey while unlocked
let index = null;            // decrypted private file list while unlocked
let hiddenAt = 0, lockShown = false;
const pending = new Map();   // private saves made while locked, written after unlock
const unlockWaiters = [];

const cfg = () => { try { return JSON.parse(localStorage.getItem(LKEY) || 'null'); } catch { return null; } };
export const hasPin = () => !!cfg();
export const appLockOn = () => !!cfg()?.app;
export const lockTimeout = () => cfg()?.timeout ?? 30;
export const isUnlocked = () => !!fileKey;

async function kekFrom(pin, salt, iter = ITER) {
  const base = await crypto.subtle.importKey('raw', enc.encode(pin), 'PBKDF2', false, ['deriveKey']);
  return crypto.subtle.deriveKey({ name: 'PBKDF2', salt, iterations: iter, hash: 'SHA-256' }, base, { name: 'AES-GCM', length: 256 }, false, ['wrapKey', 'unwrapKey']);
}
async function wrap(pin, key, extra = {}) {
  const salt = rnd(16), iv = rnd(12), kek = await kekFrom(pin, salt);
  const wrapped = await crypto.subtle.wrapKey('raw', key, kek, { name: 'AES-GCM', iv });
  const old = cfg() || {};
  localStorage.setItem(LKEY, JSON.stringify({ app: old.app ?? false, timeout: old.timeout ?? 30, ...extra, v: 1, iter: ITER, salt: b64(salt), iv: b64(iv), key: b64(wrapped) }));
}
async function tryPin(pin) {
  const c = cfg(); if (!c) return null;
  try {
    const kek = await kekFrom(pin, unb64(c.salt), c.iter);
    return await crypto.subtle.unwrapKey('raw', unb64(c.key), kek, { name: 'AES-GCM', iv: unb64(c.iv) }, { name: 'AES-GCM', length: 256 }, true, ['encrypt', 'decrypt']);
  } catch { return null; }
}
async function encBytes(bytes) { const iv = rnd(12); const ct = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, fileKey, bytes); const out = new Uint8Array(12 + ct.byteLength); out.set(iv); out.set(new Uint8Array(ct), 12); return out; }
async function decBytes(u8) { return new Uint8Array(await crypto.subtle.decrypt({ name: 'AES-GCM', iv: u8.slice(0, 12) }, fileKey, u8.slice(12))); }

async function loadIndex() {
  const s = localStorage.getItem(PKEY);
  index = s ? JSON.parse(dec.decode(await decBytes(unb64(s)))) : [];
}
async function saveIndex() { localStorage.setItem(PKEY, b64(await encBytes(enc.encode(JSON.stringify(index))))); }
export const privateCount = () => (isUnlocked() ? index.length : (localStorage.getItem(PKEY) ? null : 0));

async function becomeUnlocked(key) {
  fileKey = key; await loadIndex();
  for (const [id, p] of pending) await savePrivate(id, p.name, p.kind, p.blob);
  pending.clear();
  unlockWaiters.splice(0).forEach(f => f(true));
}
let privateEditing = false;
export const setPrivateEditing = (v) => { privateEditing = !!v; };
export function lockNow() { const was = !!fileKey; fileKey = null; index = null; if (was) window.dispatchEvent(new Event('om-locked')); }

/* ---------- PIN pad ---------- */
const failState = () => { try { return JSON.parse(localStorage.getItem(FKEY) || '{"n":0,"until":0}'); } catch { return { n: 0, until: 0 }; } };
/**
 * Full-screen PIN pad. mode: 'unlock' (check PIN), 'new' (enter + confirm a new PIN).
 * Resolves the entered PIN (new) / true (unlock) or null when cancelled.
 */
export function pinPad({ mode = 'unlock', title, sub = '', cancel = true, forgot = false } = {}) {
  return new Promise((resolve) => {
    let pin = '', first = null, busy = false;
    const el = h(`<div class="lock-screen ${mode}"><div class="lk-top"><div class="lk-ic">${icon(mode === 'new' ? 'key-round' : 'lock-keyhole')}</div><b class="lk-t"></b><div class="lk-s"></div><div class="lk-dots"></div></div>
      <div class="lk-pad">${[1, 2, 3, 4, 5, 6, 7, 8, 9].map(n => `<button data-n="${n}">${n}</button>`).join('')}<button data-a="${cancel ? 'cancel' : forgot ? 'forgot' : ''}" class="lk-txt">${cancel ? 'Cancel' : forgot ? 'Forgot?' : ''}</button><button data-n="0">0</button><button data-a="del" class="lk-txt" aria-label="Delete">${icon('delete')}</button></div>
      <button class="lk-ok btn primary" hidden>OK</button></div>`);
    const t = el.querySelector('.lk-t'), s = el.querySelector('.lk-s'), dots = el.querySelector('.lk-dots'), ok = el.querySelector('.lk-ok');
    const MAX = 8, MIN = 4;
    const setText = () => { t.textContent = title || (mode === 'new' ? (first ? 'Confirm your PIN' : 'Create a PIN') : 'Enter PIN'); s.textContent = first ? 'Type the same PIN again' : sub || (mode === 'new' ? '4 to 8 digits. You will need it to open the app and the Private folder.' : ''); };
    const draw = () => { const n = Math.max(mode === 'unlock' ? (cfg()?.len || MIN) : MIN, pin.length); dots.innerHTML = Array.from({ length: n }, (_, i) => `<i class="${i < pin.length ? 'on' : ''}"></i>`).join(''); ok.hidden = !(mode === 'new' && pin.length >= MIN); };
    const shake = (msg) => { el.classList.remove('shake'); void el.offsetWidth; el.classList.add('shake'); if (msg) s.textContent = msg; navigator.vibrate?.(60); pin = ''; draw(); };
    const close = (v) => { document.documentElement.classList.remove('pin-open'); el.classList.add('out'); setTimeout(() => el.remove(), 220); document.removeEventListener('keydown', onKey, true); resolve(v); };
    const check = async () => {
      if (busy) return; const f = failState(); const wait = Math.ceil((f.until - Date.now()) / 1000);
      if (wait > 0) return shake(`Too many tries. Wait ${wait} s`);
      busy = true; el.classList.add('busy');
      const key = await tryPin(pin); busy = false; el.classList.remove('busy');
      if (key) { localStorage.removeItem(FKEY); await becomeUnlocked(key); return close(true); }
      const n = f.n + 1; localStorage.setItem(FKEY, JSON.stringify({ n, until: n >= 5 ? Date.now() + Math.min(300, 30 * 2 ** (n - 5)) * 1000 : 0 }));
      shake(n >= 5 ? 'Wrong PIN. Wait 30 s before trying again' : `Wrong PIN${n >= 3 ? ` · ${5 - n} tries left before a wait` : ''}`);
    };
    const submit = () => {
      if (mode === 'unlock') return check();
      if (pin.length < MIN) return;
      if (!first) { first = pin; pin = ''; setText(); draw(); return; }
      if (pin !== first) { first = null; setText(); return shake('PINs did not match. Start again'); }
      close(pin);
    };
    const press = (k) => {
      if (busy) return;
      if (k === 'del') { pin = pin.slice(0, -1); draw(); return; }
      if (pin.length >= MAX) return; pin += k; draw();
      if (mode === 'unlock' && pin.length >= MIN && pin.length === (cfg()?.len || MIN)) check();
    };
    el.querySelectorAll('[data-n]').forEach(b => b.onclick = () => press(b.dataset.n));
    el.querySelector('[data-a=del]').onclick = () => press('del');
    el.querySelector('[data-a=cancel]')?.addEventListener('click', () => close(null));
    el.querySelector('[data-a=forgot]')?.addEventListener('click', async () => { if (await forgotPin()) close('reset'); });
    ok.onclick = submit;
    const onKey = (e) => { if (/^\d$/.test(e.key)) press(e.key); else if (e.key === 'Backspace') press('del'); else if (e.key === 'Enter') submit(); else if (e.key === 'Escape' && cancel) close(null); else return; e.preventDefault(); e.stopPropagation(); };
    document.addEventListener('keydown', onKey, true);
    if (mode === 'unlock' && !cfg()?.len) { const okU = el.querySelector('.lk-ok'); okU.hidden = false; okU.textContent = 'Unlock'; okU.onclick = check; }
    setText(); draw(); document.documentElement.classList.add('pin-open'); document.body.appendChild(el);
  });
}

/* ---------- PIN management ---------- */
export async function setupPin() {
  const pin = await pinPad({ mode: 'new' }); if (!pin) return false;
  const key = await crypto.subtle.generateKey({ name: 'AES-GCM', length: 256 }, true, ['encrypt', 'decrypt']);
  await wrap(pin, key, { len: pin.length });
  localStorage.removeItem(PKEY); await becomeUnlocked(key); await saveIndex();
  return true;
}
export async function changePin() {
  if (!(await pinPad({ mode: 'unlock', title: 'Enter current PIN' }))) return false;
  const pin = await pinPad({ mode: 'new', title: 'New PIN' }); if (!pin) return false;
  await wrap(pin, fileKey, { len: pin.length }); toast('PIN changed'); return true;
}
/** Turns the PIN off entirely. Only allowed when the Private folder is empty. */
export async function removePin() {
  if (!(await pinPad({ mode: 'unlock', title: 'Enter PIN to turn it off' }))) return false;
  if (index.length) { toast('Move your files out of the Private folder first'); return false; }
  localStorage.removeItem(LKEY); localStorage.removeItem(PKEY); lockNow(); toast('PIN removed'); return true;
}
export function setAppLock(on) { const c = cfg(); if (c) { c.app = !!on; localStorage.setItem(LKEY, JSON.stringify(c)); } }
export function setLockTimeout(sec) { const c = cfg(); if (c) { c.timeout = sec; localStorage.setItem(LKEY, JSON.stringify(c)); } }
async function forgotPin() {
  const ok = await confirm('Forgot PIN?', 'For your safety a PIN cannot be recovered. Resetting turns off App lock and PERMANENTLY deletes every file in the Private folder. Your other files are not touched.', 'Reset and delete private files', true);
  if (!ok) return false;
  // we cannot read the encrypted list, so delete private blobs by their key prefix
  try {
    const req = indexedDB.open('officemate', 1);
    await new Promise((res) => { req.onsuccess = () => { const d = req.result, t = d.transaction('files', 'readwrite'), st = t.objectStore('files'); const k = st.getAllKeys(); k.onsuccess = () => { k.result.filter(x => String(x).startsWith('priv_')).forEach(x => st.delete(x)); }; t.oncomplete = res; t.onerror = res; }; req.onerror = res; });
  } catch {}
  localStorage.removeItem(LKEY); localStorage.removeItem(PKEY); localStorage.removeItem(FKEY); lockNow();
  toast('App lock reset'); return true;
}
/** Makes sure the Private folder is unlocked (asks for the PIN, or to create one). */
export async function ensureUnlocked(reason = 'Private folder') {
  if (isUnlocked()) return true;
  if (!hasPin()) return setupPin();
  return !!(await pinPad({ mode: 'unlock', title: reason, sub: 'Enter your PIN' }));
}

/* ---------- Private files ---------- */
export const listPrivate = () => (index ? [...index].sort((a, b) => b.updated - a.updated) : []);
export async function savePrivate(id, name, kind, blob) {
  if (!isUnlocked()) { pending.set(id, { name, kind, blob }); return; }
  const data = await encBytes(new Uint8Array(await blob.arrayBuffer()));
  await putBlob('priv_' + id, new Blob([data], { type: 'application/octet-stream' }));
  const m = { id, name, kind, size: blob.size, updated: Date.now(), type: blob.type };
  index = [m, ...index.filter(x => x.id !== id)]; await saveIndex();
}
export async function readPrivate(id) {
  const m = index?.find(x => x.id === id); const b = await getBlob('priv_' + id); if (!m || !b) return null;
  return new Blob([await decBytes(new Uint8Array(await b.arrayBuffer()))], { type: m.type || '' });
}
export async function renamePrivate(id, name) { const m = index.find(x => x.id === id); if (m) { m.name = name; await saveIndex(); } }
export async function deletePrivate(id) { await delBlob('priv_' + id); index = index.filter(x => x.id !== id); await saveIndex(); }
export async function addPrivate(name, kind, blob) { const id = newId(); await savePrivate(id, name, kind, blob); return id; }

/* ---------- auto lock ---------- */
async function showLock() {
  if (lockShown || !appLockOn()) return; lockShown = true; lockNow();
  for (let i = 0; i < 10 && closeTopOverlay(); i++);
  document.documentElement.classList.add('app-locked');
  const r = await pinPad({ mode: 'unlock', title: 'OfficeMate is locked', cancel: false, forgot: true });
  document.documentElement.classList.remove('app-locked'); lockShown = false;
  if (r === 'reset') window.__om?.renderShell?.();
}
export function initAppLock() {
  if (appLockOn()) showLock();
  document.addEventListener('visibilitychange', () => {
    if (document.hidden) { hiddenAt = Date.now(); return; }
    if (!hasPin() || !hiddenAt) return;
    const away = (Date.now() - hiddenAt) / 1000; hiddenAt = 0;
    if (away >= lockTimeout()) { if (appLockOn()) showLock(); else if (!privateEditing) lockNow(); }
  });
}
export { esc };
