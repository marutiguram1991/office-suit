// In-app (live) updates: downloads a newer web bundle from UPDATE_BASE into app storage and switches
// the WebView to it (Capacitor's built-in WebView.setServerBasePath). A bundle is only kept for good
// after it has started successfully; if it fails to start, the app falls back to the previous one.
import { Capacitor, WebView } from '@capacitor/core';
import { Filesystem, Directory } from '@capacitor/filesystem';
import { App } from '@capacitor/app';
import { UPDATE_BASE } from '../update-config.js';
import { toast, dialog, esc } from './ui.js';

export const APP_VERSION = __APP_VERSION__;
const K = { ready: 'om.upd.ready', trying: 'om.upd.trying', bad: 'om.upd.bad', last: 'om.upd.lastCheck' };
const configured = () => !UPDATE_BASE.includes('__OWNER__');

/** Builds made for Google Play use versionCode 100+ (see .github/workflows/play-release.yml). */
let playBuild = null;
export async function isPlayBuild() {
  if (playBuild !== null) return playBuild;
  if (!Capacitor.isNativePlatform()) return (playBuild = false);
  try { playBuild = +(await App.getInfo()).build >= 100; } catch { playBuild = false; }
  return playBuild;
}

export function cmpVer(a, b) {
  const x = String(a).split('.').map(Number), y = String(b).split('.').map(Number);
  for (let i = 0; i < Math.max(x.length, y.length); i++) { const d = (x[i] || 0) - (y[i] || 0); if (d) return d > 0 ? 1 : -1; }
  return 0;
}
const bad = () => JSON.parse(localStorage.getItem(K.bad) || '[]');
const isBad = (v) => bad().includes(v);
const markBad = (v) => localStorage.setItem(K.bad, JSON.stringify([...new Set([...bad(), v])].slice(-10)));
// fetch with a timeout and retries, so a dropped connection can never leave the updater stuck
async function fetchT(url, init = {}, ms = 45000, tries = 3) {
  let err;
  for (let k = 0; k < tries; k++) {
    const ac = new AbortController(), t = setTimeout(() => ac.abort(), ms);
    try { const r = await fetch(url, { ...init, signal: ac.signal }); if (!r.ok) throw new Error('HTTP ' + r.status); const buf = await r.arrayBuffer(); clearTimeout(t); return buf; }
    catch (e) { clearTimeout(t); err = e; if (/HTTP 404/.test(e.message)) break; await new Promise(r => setTimeout(r, 1200 * (k + 1))); }
  }
  throw err;
}
const getJson = async (url) => JSON.parse(new TextDecoder().decode(await fetchT(url, { cache: 'no-store' }, 20000)));

let runId = 0, runSeq = 0, beat = 0, progress = 0, wantDialog = false, opts = { canRestart: () => true };
const STALE = 3 * 60e3; // a run with no progress for 3 minutes is considered dead

export async function initUpdater(o = {}) {
  opts = { ...opts, ...o };
  if (!Capacitor.isNativePlatform()) return;
  // 1. Did we just switch to a new bundle?
  const trying = localStorage.getItem(K.trying);
  if (trying) {
    localStorage.removeItem(K.trying);
    if (trying === APP_VERSION) {
      await WebView.persistServerBasePath().catch(() => {});
      setTimeout(() => toast(`OfficeMate updated to ${APP_VERSION}`), 800);
    } else markBad(trying); // that bundle never confirmed itself → don't try it again
  }
  // 2. An update was downloaded earlier: apply it now, before the user starts working.
  const ready = JSON.parse(localStorage.getItem(K.ready) || 'null');
  if (ready && cmpVer(ready.version, APP_VERSION) > 0 && !isBad(ready.version)) {
    const ok = await Filesystem.stat({ path: ready.dir + '/index.html', directory: Directory.Data }).then(() => true, () => false);
    if (ok) return apply(ready);
  }
  localStorage.removeItem(K.ready);
  // 3. Look for a newer version (now and whenever the app comes back to the foreground).
  setTimeout(() => checkForUpdate(false), 2500);
  App.addListener('resume', () => checkForUpdate(false));
}

async function apply(r) {
  localStorage.removeItem(K.ready);
  localStorage.setItem(K.trying, r.version);
  await WebView.setServerBasePath({ path: r.path }); // reloads the app from the new bundle
}

/** manual = true when the user tapped "Check for updates". */
export async function checkForUpdate(manual = false) {
  if (!Capacitor.isNativePlatform()) { if (manual) toast('Updates work in the Android app'); return; }
  if (!configured()) { if (manual) toast('Update server is not set up yet'); return; }
  if (runId && Date.now() - beat < STALE) { if (manual) { wantDialog = true; toast(`Downloading the update… ${progress}%`); } return; }
  if (!manual && Date.now() - +(localStorage.getItem(K.last) || 0) < 30 * 60e3) return;
  localStorage.setItem(K.last, Date.now());
  const run = runId = ++runSeq; beat = Date.now(); progress = 0; wantDialog = manual;
  try {
    if (manual) toast('Checking for updates…');
    const latest = await getJson(UPDATE_BASE + 'latest.json?t=' + Date.now());
    if (cmpVer(latest.version, APP_VERSION) <= 0 || isBad(latest.version)) { if (manual) toast(`You have the latest version (${APP_VERSION})`); return; }
    const native = (await App.getInfo().catch(() => ({ version: '0' }))).version;
    if (latest.minApk && cmpVer(latest.minApk, native) > 0) {
      if (await isPlayBuild()) { if (manual) toast('A new version is available on Google Play'); return; }
      const r = await dialog({ title: 'New app version', body: `<p>Version ${esc(latest.version)} needs a new APK.${latest.notes ? '<br><br>' + esc(latest.notes) : ''}</p>`, buttons: [{ label: 'Later', value: null }, latest.apkUrl && { label: 'Download', value: 'dl', kind: 'primary' }].filter(Boolean) });
      if (r === 'dl') window.open(latest.apkUrl, '_system');
      return;
    }
    const ready = await download(latest, manual, run);
    if (runId !== run) return; // a newer run took over
    runId = 0;
    if (opts.canRestart() || wantDialog) {
      const r = await dialog({ title: 'Update ready', body: `<p>OfficeMate ${esc(latest.version)} is downloaded.${latest.notes ? '<br><br><b>What\'s new:</b> ' + esc(latest.notes) : ''}</p>`, buttons: [{ label: 'Later', value: null }, { label: 'Restart now', value: 'go', kind: 'primary' }] });
      if (r === 'go') return apply(ready);
    }
    toast('Update downloaded. It will be installed next time you open OfficeMate.');
  } catch (e) {
    console.warn('update check failed', e);
    if (manual) toast('Could not check for updates. Check your internet connection.');
  } finally { if (runId === run) runId = 0; }
}

/** If an update finished downloading while a file was open, offer it when the user is back home. */
export async function offerReadyUpdate() {
  const ready = JSON.parse(localStorage.getItem(K.ready) || 'null');
  if (!ready || cmpVer(ready.version, APP_VERSION) <= 0 || isBad(ready.version) || runId) return;
  const r = await dialog({ title: 'Update ready', body: `<p>OfficeMate ${esc(ready.version)} is downloaded.</p>`, buttons: [{ label: 'Later', value: null }, { label: 'Restart now', value: 'go', kind: 'primary' }] });
  if (r === 'go') return apply(ready);
}

async function sha1(buf) { return [...new Uint8Array(await crypto.subtle.digest('SHA-1', buf))].map(b => b.toString(16).padStart(2, '0')).join(''); }
function b64(buf) { const u = new Uint8Array(buf); let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); }

async function download(latest, manual, run) {
  const base = UPDATE_BASE + latest.dir + '/';
  const man = await getJson(base + 'update-manifest.json?t=' + Date.now());
  // Files that did not change are copied from the bundle that is running now instead of downloaded again.
  let cur = new Map();
  try { (await getJson('./update-manifest.json')).files.forEach(f => cur.set(f.p, f.h)); } catch { /* first live update */ }
  const dir = 'live/' + latest.version;
  await Filesystem.rmdir({ path: dir, directory: Directory.Data, recursive: true }).catch(() => {});
  let n = 0, lastToast = 0;
  const one = async (f) => {
    const enc = f.p.split('/').map(encodeURIComponent).join('/');
    let buf = null;
    if (cur.get(f.p) === f.h) { try { buf = await fetchT('./' + enc, {}, 15000, 1); if (await sha1(buf) !== f.h) buf = null; } catch { buf = null; } }
    if (!buf) {
      for (let k = 0; k < 2 && !buf; k++) {
        const b = await fetchT(base + enc + (k ? '?r=' + Date.now() : ''), { cache: 'no-store' });
        if (await sha1(b) === f.h) buf = b;
      }
      if (!buf) throw new Error('Corrupt download: ' + f.p);
    }
    await Filesystem.writeFile({ path: dir + '/' + f.p, data: b64(buf), directory: Directory.Data, recursive: true });
    n++; progress = Math.round(n / man.files.length * 100); beat = Date.now(); // still alive
    if ((manual || wantDialog) && Date.now() - lastToast > 1500) { lastToast = Date.now(); toast(`Downloading update… ${progress}%`); }
  };
  // 4 files at a time: much faster on mobile data
  const queue = [...man.files];
  await Promise.all(Array.from({ length: 4 }, async () => { while (queue.length) await one(queue.shift()); }));
  const { uri } = await Filesystem.getUri({ path: dir, directory: Directory.Data });
  const ready = { version: latest.version, dir, path: decodeURI(uri.replace(/^file:\/\//, '')) };
  localStorage.setItem(K.ready, JSON.stringify(ready));
  // Remove old downloaded versions (keep the one running now and the new one)
  try {
    const { files } = await Filesystem.readdir({ path: 'live', directory: Directory.Data });
    for (const e of files) { const name = e.name || e; if (name !== latest.version && name !== APP_VERSION) await Filesystem.rmdir({ path: 'live/' + name, directory: Directory.Data, recursive: true }).catch(() => {}); }
  } catch { /* nothing to clean */ }
  return ready;
}
