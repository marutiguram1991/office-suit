// Phone files (WPS-style "documents on this phone"): the native DeviceFiles plugin walks the phone's
// storage for office documents. The list is cached and refreshed automatically whenever the app is
// opened or comes back to the foreground, so new downloads / WhatsApp documents appear on their own.
import { Capacitor, registerPlugin } from '@capacitor/core';
import { App } from '@capacitor/app';
import { kindOf } from './io.js';

const DeviceFiles = registerPlugin('DeviceFiles');
const CACHE = 'om.devfiles';
const listeners = new Set();
let scanning = null, lastScan = 0;

/** 'web' (browser), 'old-apk' (installed app is too old for this), or 'ready' */
export function support() {
  if (!Capacitor.isNativePlatform()) return 'web';
  return Capacitor.isPluginAvailable('DeviceFiles') ? 'ready' : 'old-apk';
}

let mem = null; // read from storage once: every screen asks for this list
export function cached() {
  if (!mem) { try { mem = JSON.parse(localStorage.getItem(CACHE) || 'null'); } catch { /* unreadable: start empty */ } mem ||= { files: [], t: 0, granted: false }; }
  return mem;
}
/** Keep a new list; tells the screens only when something is different. */
function keep(c) {
  const same = mem && c.granted === mem.granted && JSON.stringify(c.files) === JSON.stringify(mem.files);
  mem = c; try { localStorage.setItem(CACHE, JSON.stringify(c)); } catch { /* storage full: keep in memory */ }
  if (!same) emit(); return c;
}
export const onChange = (fn) => { listeners.add(fn); return () => listeners.delete(fn); };
const emit = () => listeners.forEach(fn => { try { fn(cached()); } catch { /* ignore */ } });

export async function status() {
  if (support() !== 'ready') return { granted: false };
  try { return await DeviceFiles.status(); } catch { return { granted: false }; }
}

/** Opens Android's "All files access" screen (Android 11+) or the storage permission prompt. */
export async function requestAccess() {
  if (support() !== 'ready') return false;
  await DeviceFiles.requestAccess();
  // The user comes back from the settings screen: the 'resume' listener rescans. Also poll briefly
  // for the plain permission dialog (older Android), which does not always fire a resume.
  for (let i = 0; i < 20; i++) {
    await new Promise(r => setTimeout(r, 1500));
    const s = await status(); if (s.granted) { await refresh(true); return true; }
  }
  return false;
}

/** Rescan the phone (skipped when the last scan was moments ago, unless forced). */
export function refresh(force = false) {
  if (support() !== 'ready') return Promise.resolve(cached());
  if (scanning) return scanning;
  if (!force && Date.now() - lastScan < 15000) return Promise.resolve(cached());
  scanning = (async () => {
    try {
      const s = await status();
      if (!s.granted) return keep({ ...cached(), granted: false });
      const r = await DeviceFiles.scan();
      const files = (r.files || []).map(f => ({ ...f, kind: kindOf(f.name) })).filter(f => f.kind !== 'unknown').sort((a, b) => b.mtime - a.mtime);
      lastScan = Date.now(); return keep({ files, t: Date.now(), granted: true });
    } catch (e) { console.warn('device scan', e); return cached(); } finally { scanning = null; }
  })();
  return scanning;
}

/** Read a phone file into a File object (served by Capacitor's local web server). */
export async function readDeviceFile(f) {
  const res = await fetch(Capacitor.convertFileSrc('file://' + f.path));
  if (!res.ok) throw new Error('HTTP ' + res.status);
  const blob = await res.blob();
  const file = new File([blob], f.name, { type: blob.type, lastModified: f.mtime });
  file.devicePath = f.path;
  return file;
}

/** Friendly folder label: "Download", "WhatsApp", "Documents/Office"… */
export function folderLabel(folder = '') {
  if (/whatsapp/i.test(folder)) return 'WhatsApp';
  if (/telegram/i.test(folder)) return 'Telegram';
  if (/^\/?Download/i.test(folder)) return 'Download' + (folder.split('/').length > 2 ? ' / ' + folder.split('/').pop() : '');
  return folder.replace(/^\//, '') || 'Phone';
}

let started = false;
export function startAutoSync() {
  if (started || support() !== 'ready') return; started = true;
  setTimeout(() => refresh(true), 1200);
  App.addListener('resume', () => refresh(false));
}
