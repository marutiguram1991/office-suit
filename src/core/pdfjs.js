// Shared pdf.js loader (legacy build for wider Android WebView support).
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import { prompt } from './ui.js';

// Served from /public as .js so Android's local web server sends a JavaScript MIME type.
pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('pdf.worker.min.js', document.baseURI).href;
export { pdfjsLib };

export async function openPdf(bytes) {
  const task = pdfjsLib.getDocument({ data: bytes.slice ? bytes.slice() : bytes, isEvalSupported: false });
  let locked = false;
  task.onPassword = async (update, reason) => {
    locked = true;
    const pw = await prompt(reason === 2 ? 'Wrong password, try again' : 'This PDF is password protected', '', { type: 'password', label: 'Password' });
    if (pw == null) { task.destroy(); return; }
    update(pw);
  };
  const doc = await task.promise; if (doc) doc.locked = locked; return doc;
}

/** Render one page to a canvas at a given scale. */
export async function renderPageCanvas(doc, n, scale = 1.5) {
  const page = await doc.getPage(n);
  const vp = page.getViewport({ scale });
  const c = document.createElement('canvas');
  c.width = Math.ceil(vp.width); c.height = Math.ceil(vp.height);
  const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height);
  await page.render({ canvasContext: g, viewport: vp }).promise;
  return c;
}

/** Extract text as paragraphs (lines grouped by y). */
export async function extractText(doc, onProgress) {
  const pages = [];
  for (let i = 1; i <= doc.numPages; i++) {
    onProgress?.(i, doc.numPages);
    const page = await doc.getPage(i);
    const tc = await page.getTextContent();
    const lines = []; let line = null, lastY = null, lastH = 0;
    for (const it of tc.items) {
      if (!('str' in it)) continue;
      const y = it.transform[5], hgt = Math.abs(it.transform[3]) || it.height || 10;
      if (lastY === null || Math.abs(y - lastY) > hgt * 0.5) { if (line) lines.push(line); line = { text: it.str, y, h: hgt }; }
      else line.text += (line.text && !line.text.endsWith(' ') && !it.str.startsWith(' ') && it.str ? ' ' : '') + it.str;
      if (it.hasEOL) { lines.push(line); line = null; lastY = null; continue; }
      lastY = y; lastH = hgt;
    }
    if (line) lines.push(line);
    pages.push(lines.filter(l => l.text.trim()));
  }
  return pages;
}

/** Parse "1-3, 5, 8-" into sorted 0-based page indexes. */
export function parseRanges(str, total) {
  const set = new Set();
  const s = String(str || '').trim();
  if (!s || /^all$/i.test(s)) { for (let i = 0; i < total; i++) set.add(i); return [...set]; }
  for (const part of s.split(/[,;\s]+/).filter(Boolean)) {
    const m = /^(\d*)\s*-\s*(\d*)$/.exec(part);
    if (m) { const a = m[1] ? +m[1] : 1, b = m[2] ? +m[2] : total; for (let i = Math.max(1, a); i <= Math.min(total, b); i++) set.add(i - 1); }
    else if (/^\d+$/.test(part)) { const n = +part; if (n >= 1 && n <= total) set.add(n - 1); }
    else throw new Error(`"${part}" is not a valid page range`);
  }
  return [...set].sort((a, b) => a - b);
}
/** Parse into separate groups for splitting: "1-3, 4-6" → [[0,1,2],[3,4,5]] */
export function parseGroups(str, total) {
  return String(str).split(/[,;]+/).map(p => p.trim()).filter(Boolean).map(p => parseRanges(p, total)).filter(g => g.length);
}
