// File input/output: picking, saving to device, sharing. Works natively (Capacitor) and in a browser.
import { Capacitor, registerPlugin } from '@capacitor/core';
export const FileInfo = registerPlugin('FileInfo');
import { Filesystem, Directory } from '@capacitor/filesystem';
import { Share } from '@capacitor/share';
import JSZip from 'jszip';

export const isNative = () => Capacitor.isNativePlatform();

export const MIME = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  pdf: 'application/pdf', csv: 'text/csv', txt: 'text/plain', html: 'text/html',
  png: 'image/png', jpg: 'image/jpeg', zip: 'application/zip', ods: 'application/vnd.oasis.opendocument.spreadsheet',
};

export const ACCEPT = {
  word: '.docx,.txt,.html,.htm,.md,application/vnd.openxmlformats-officedocument.wordprocessingml.document,text/plain',
  excel: '.xlsx,.xls,.xlsm,.csv,.ods,.tsv,text/csv,application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  ppt: '.pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation',
  pdf: '.pdf,application/pdf',
  image: 'image/*',
  any: 'image/*,.docx,.txt,.html,.md,.xlsx,.xls,.xlsm,.csv,.ods,.tsv,.pptx,.pdf,application/pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.openxmlformats-officedocument.presentationml.presentation,text/csv,text/plain',
};

export function extOf(name = '') {
  const m = /\.([a-z0-9]+)$/i.exec(name); return m ? m[1].toLowerCase() : '';
}
export function baseName(name = '') { return name.replace(/\.[^.]+$/, ''); }
export function kindOf(name) {
  const e = extOf(name);
  if (['docx', 'txt', 'html', 'htm', 'md', 'doc'].includes(e)) return 'word';
  if (['xlsx', 'xls', 'xlsm', 'csv', 'ods', 'tsv'].includes(e)) return 'excel';
  if (['pptx', 'ppt'].includes(e)) return 'ppt';
  if (e === 'pdf') return 'pdf';
  if (['png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp'].includes(e)) return 'image';
  return 'unknown';
}
export const KIND_LABEL = { word: 'W', excel: 'S', ppt: 'P', pdf: 'PDF', image: 'IMG', unknown: '?' };

export function pickFiles(accept = ACCEPT.any, multiple = false) {
  return new Promise((resolve) => {
    const inp = document.createElement('input');
    inp.type = 'file'; inp.accept = accept; inp.multiple = multiple;
    inp.style.display = 'none';
    document.body.appendChild(inp);
    let done = false;
    inp.onchange = () => { done = true; resolve(Array.from(inp.files || [])); inp.remove(); };
    // If the user cancels, some WebViews never fire change; resolve empty when focus returns.
    window.addEventListener('focus', () => setTimeout(() => { if (!done) { resolve([]); inp.remove(); } }, 1200), { once: true });
    inp.click();
  });
}

export function blobToBase64(blob) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result).split(',')[1]);
    r.onerror = reject;
    r.readAsDataURL(blob);
  });
}
export function base64ToBytes(b64) {
  const bin = atob(b64); const u = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
  return u;
}
export const blobToDataURL = (blob) => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsDataURL(blob); });

function safeName(n) { return n.replace(/[\\/:*?"<>|]+/g, '_').trim() || 'Untitled'; }

/** Save a file to the device. Native: Documents/OfficeMate. Browser: download. */
export async function saveToDevice(blob, filename) {
  filename = safeName(filename);
  if (!isNative()) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = filename;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
    return { where: 'Downloads', name: filename };
  }
  const data = await blobToBase64(blob);
  const tryWrite = async (directory, path) => {
    const r = await Filesystem.writeFile({ path, data, directory, recursive: true });
    return r.uri;
  };
  let name = filename;
  // avoid overwriting a different file with the same name
  for (let i = 1; i < 50; i++) {
    try { await Filesystem.stat({ path: `OfficeMate/${name}`, directory: Directory.Documents }); name = `${baseName(filename)} (${i}).${extOf(filename)}`; }
    catch { break; }
  }
  try {
    const uri = await tryWrite(Directory.Documents, `OfficeMate/${name}`);
    return { where: 'Documents/OfficeMate', name, uri };
  } catch (e) {
    const uri = await tryWrite(Directory.External, `OfficeMate/${name}`);
    return { where: 'Android/data/com.officemate.app/files/OfficeMate', name, uri };
  }
}

/** Overwrite a file on the phone by its absolute path (a document opened from "On phone"). */
export async function writeToPath(blob, path) {
  const data = await blobToBase64(blob);
  await Filesystem.writeFile({ path: 'file://' + path, data });
}

/** Is there a file at this absolute path? */
export const pathExists = (path) => Filesystem.stat({ path: 'file://' + path }).then(() => true, () => false);
/** `path`, or "name (1).ext", "name (2).ext"… when that name is taken: never lands on another file. */
export async function freePath(path) {
  const m = /^(.*?)(\.[^./]+)?$/.exec(path); let p = path;
  for (let i = 1; await pathExists(p); i++) p = `${m[1]} (${i})${m[2] || ''}`;
  return p;
}

/** Share a file through the Android share sheet (or Web Share / download). */
export async function shareFile(blob, filename) {
  filename = safeName(filename);
  if (!isNative()) {
    const file = new File([blob], filename, { type: blob.type });
    if (navigator.canShare && navigator.canShare({ files: [file] })) { await navigator.share({ files: [file], title: filename }); return; }
    await saveToDevice(blob, filename); return;
  }
  const data = await blobToBase64(blob);
  const r = await Filesystem.writeFile({ path: `share/${filename}`, data, directory: Directory.Cache, recursive: true });
  await Share.share({ title: filename, files: [r.uri], dialogTitle: 'Share ' + filename });
}

/** Read a content:// or file:// URI handed to us by Android ("Open with"). */
export async function readUri(uri) {
  const r = await Filesystem.readFile({ path: uri });
  const bytes = base64ToBytes(r.data);
  let name = null;
  try { name = (await FileInfo.getName({ uri })).name; } catch {}
  if (!name) name = decodeURIComponent(uri.split('?')[0]).split(/[/:]/).pop() || 'Document';
  const type = await sniffKind(bytes);
  if (type && kindOf(name) !== kindOf('x.' + type)) name = baseName(name) + '.' + type;
  return new File([bytes], name, { type: MIME[type] || '' });
}

/** Detect a format from bytes: pdf / docx / xlsx / pptx / csv / txt. */
export async function sniffKind(bytes) {
  const u = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  if (u[0] === 0x25 && u[1] === 0x50 && u[2] === 0x44 && u[3] === 0x46) return 'pdf';
  if (u[0] === 0x50 && u[1] === 0x4b) {
    try {
      const z = await JSZip.loadAsync(u);
      if (z.file('word/document.xml')) return 'docx';
      if (z.file('xl/workbook.xml')) return 'xlsx';
      if (z.file('ppt/presentation.xml')) return 'pptx';
      if (z.file('content.xml')) return 'ods';
    } catch {}
  }
  if (u[0] === 0xD0 && u[1] === 0xCF) return 'xls';
  if (u[0] === 0x89 && u[1] === 0x50) return 'png';
  if (u[0] === 0xFF && u[1] === 0xD8) return 'jpg';
  return 'txt';
}

export function fmtSize(n = 0) {
  if (n < 1024) return n + ' B';
  if (n < 1048576) return (n / 1024).toFixed(1) + ' KB';
  return (n / 1048576).toFixed(1) + ' MB';
}
export function fmtDate(t) {
  const d = new Date(t), now = new Date();
  if (d.toDateString() === now.toDateString()) return d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
  return d.toLocaleDateString([], { day: 'numeric', month: 'short', year: d.getFullYear() === now.getFullYear() ? undefined : 'numeric' });
}
