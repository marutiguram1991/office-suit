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
// Mirrors of the update folder: GitHub raw first, then the jsDelivr CDN (faster on some mobile networks).
// Every file is checked against its SHA-1 from the manifest, so a mirror can never install a wrong file.
const MIRRORS = [UPDATE_BASE, UPDATE_BASE.replace(/^https:\/\/raw\.githubusercontent\.com\/([^/]+)\/([^/]+)\/([^/]+)\//, 'https://cdn.jsdelivr.net/gh/$1/$2@$3/')].filter((v, i, a) => a.indexOf(v) === i);
let mirror = 0; // the mirror that worked last
const sleep = (ms) => new Promise(r => setTimeout(r, ms));
const withTimeout = (p, ms, what) => Promise.race([p, new Promise((_, rej) => setTimeout(() => rej(new Error(what + ' timed out')), ms))]);
// One download that is only given up when no data arrives for `stall` ms (a slow but working
// connection is never cut off). onBytes(n) reports progress while the file comes in.
async function fetchOnce(url, init, stall, onBytes) {
  const ac = new AbortController(); let t = setTimeout(() => ac.abort(), stall);
  const kick = () => { clearTimeout(t); t = setTimeout(() => ac.abort(), stall); };
  try {
    const r = await fetch(url, { ...init, signal: ac.signal }); kick();
    if (!r.ok) throw new Error('HTTP ' + r.status);
    if (!r.body || !r.body.getReader) { const buf = await r.arrayBuffer(); onBytes?.(buf.byteLength); return buf; }
    const rd = r.body.getReader(), parts = []; let len = 0;
    for (;;) { const { done, value } = await rd.read(); if (done) break; kick(); parts.push(value); len += value.length; onBytes?.(value.length); }
    const out = new Uint8Array(len); let o = 0; for (const p of parts) { out.set(p, o); o += p.length; }
    return out.buffer;
  } catch (e) { throw ac.signal.aborted ? new Error('No data for ' + Math.round(stall / 1000) + ' s') : e; }
  finally { clearTimeout(t); }
}
async function fetchT(url, init = {}, stall = 20000, tries = 3, onBytes) {
  let err;
  for (let k = 0; k < tries; k++) {
    let got = 0;
    try { return await fetchOnce(url, init, stall, (n) => { got += n; onBytes?.(n); }); }
    catch (e) { onBytes?.(-got); err = e; if (/HTTP 404/.test(e.message)) break; await sleep(1000 * (k + 1)); }
  }
  throw err;
}
// path inside the update folder → tries each mirror, starting with the one that worked last
async function fetchUpd(path, opt = {}) {
  let err;
  for (let i = 0; i < MIRRORS.length; i++) {
    const m = (mirror + i) % MIRRORS.length;
    try { const buf = await fetchT(MIRRORS[m] + path, { cache: 'no-store' }, opt.stall || 20000, opt.tries || 2, opt.onBytes); mirror = m; return buf; }
    catch (e) { err = e; }
  }
  throw err;
}
const getJson = async (url) => JSON.parse(new TextDecoder().decode(await fetchT(url, { cache: 'no-store' }, 15000, 2)));
const getUpdJson = async (path) => JSON.parse(new TextDecoder().decode(await fetchUpd(path, { stall: 15000 })));

let runId = 0, runSeq = 0, beat = 0, progress = 0, gotBytes = 0, needBytes = 0, wantDialog = false, opts = { canRestart: () => true };
const kb = (n) => (n >= 1048576 ? (n / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(n / 1024)) + ' KB');
const progressText = () => (needBytes ? `Downloading update… ${progress}% (${kb(gotBytes)} of ${kb(needBytes)})` : 'Getting the update ready…');
const STALE = 90e3; // a run with no progress for 90 seconds is considered dead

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
  if (runId && Date.now() - beat < STALE) { if (manual) { wantDialog = true; toast(progressText()); } return; }
  if (!manual && Date.now() - +(localStorage.getItem(K.last) || 0) < 30 * 60e3) return;
  localStorage.setItem(K.last, Date.now());
  const run = runId = ++runSeq; beat = Date.now(); progress = 0; gotBytes = 0; needBytes = 0; wantDialog = manual;
  try {
    if (manual) toast('Checking for updates…');
    const latest = await getUpdJson('latest.json?t=' + Date.now());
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
    if (manual || wantDialog) toast(`Update failed: ${e.message || e}. Check your internet and try again.`, 7000, { label: 'Try again', run: () => checkForUpdate(true) });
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
  const dirPath = latest.dir + '/';
  const man = await getUpdJson(dirPath + 'update-manifest.json?t=' + Date.now());
  // Files that did not change are copied from the bundle that is running now instead of downloaded again.
  let cur = new Map();
  try { (await getJson('./update-manifest.json')).files.forEach(f => cur.set(f.p, f.h)); } catch { /* first live update */ }
  const dir = 'live/' + latest.version;
  await withTimeout(Filesystem.rmdir({ path: dir, directory: Directory.Data, recursive: true }), 20000, 'Cleaning').catch(() => {});
  const enc = (p) => p.split('/').map(encodeURIComponent).join('/');
  const write = (f, buf) => withTimeout(Filesystem.writeFile({ path: dir + '/' + f.p, data: b64(buf), directory: Directory.Data, recursive: true }), 30000, 'Saving ' + f.p);
  const total = man.files.length; let done = 0, lastToast = 0;
  const tick = () => {
    progress = needBytes ? Math.min(99, Math.round(gotBytes / needBytes * 100)) : Math.round(done / total * 100); beat = Date.now(); // still alive
    if ((manual || wantDialog) && Date.now() - lastToast > 1500) { lastToast = Date.now(); toast(progressText()); }
  };
  // 1) unchanged files: copy locally (fast, no internet)
  const remote = [];
  for (const f of man.files) {
    if (runId !== run) throw new Error('Cancelled');
    let buf = null;
    if (cur.get(f.p) === f.h) { try { buf = await fetchT('./' + enc(f.p), {}, 10000, 1); if (await sha1(buf) !== f.h) buf = null; } catch { buf = null; } }
    if (buf) { await write(f, buf); done++; beat = Date.now(); } else remote.push(f);
  }
  // 2) changed files: download, 3 at a time, with progress in bytes
  needBytes = remote.reduce((a, f) => a + (f.s || 50000), 0); gotBytes = 0; tick();
  const one = async (f) => {
    let buf = null;
    for (let k = 0; k < 2 && !buf; k++) {
      let mine = 0;
      const b = await fetchUpd(dirPath + enc(f.p) + (k ? '?r=' + Date.now() : ''), { onBytes: (n) => { mine += n; gotBytes += n; tick(); } });
      if (await sha1(b) === f.h) buf = b; else gotBytes -= mine;
    }
    if (!buf) throw new Error('Damaged download (' + f.p + ')');
    await write(f, buf); done++; tick();
  };
  const queue = [...remote];
  await Promise.all(Array.from({ length: 3 }, async () => { while (queue.length) { if (runId !== run) throw new Error('Cancelled'); await one(queue.shift()); } }));
  progress = 100;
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
