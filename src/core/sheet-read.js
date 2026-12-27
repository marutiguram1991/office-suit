import { guardedParse, parse } from './guard.js';

/** The streams of an old Office file: { WordDocument: bytes, … } */
export const readCfb = (data) => readBook(data, { cfb: true });

/**
 * XLSX.read in a worker, stopped when it takes far too long. SheetJS 0.18 has patterns that a crafted file can
 * keep busy for hours (CVE-2024-22363); its fixed version is not on npm and cannot write styles.
 */
export function readBook(data, opts) {
  const size = data.byteLength ?? data.length, limit = 60000 + size / 100; // +10 s per MB
  return new Promise((resolve, reject) => {
    let w;
    const end = (fn, v) => { clearTimeout(timer); w?.terminate(); fn(v); };
    const here = async () => { // no workers on this device
      clearTimeout(timer); w?.terminate();
      try { const XLSX = (await import('xlsx-js-style')).default; resolve(guardedParse(() => parse(XLSX, data, opts))); } catch (e) { reject(e); }
    };
    const timer = setTimeout(() => end(reject, new Error('This spreadsheet is damaged or too complex to open')), limit);
    try {
      w = new Worker(new URL('./sheet.worker.js', import.meta.url));
      w.onmessage = ({ data: m }) => (m.wb ? end(resolve, m.wb) : end(reject, new Error(m.error)));
      w.onerror = (e) => { e.preventDefault(); here(); };
      w.postMessage({ data, opts });
    } catch { here(); }
  });
}
