// Reads the text in pictures, on the phone itself (Tesseract). The reading engine and one file per language are
// downloaded the first time they are needed and kept; pictures never leave the phone.
import { UPDATE_BASE } from '../update-config.js';

const RAW = UPDATE_BASE.replace(/update\/$/, 'ocr/');
const MIRRORS = [RAW, RAW.replace(/^https:\/\/raw\.githubusercontent\.com\/([^/]+)\/([^/]+)\/([^/]+)\//, 'https://cdn.jsdelivr.net/gh/$1/$2@$3/')];
// [size, SHA-256]: a file that is not exactly this one is never used. See ocr/README.md.
const FILES = {
  core: [1454316, '8a0c2cdd59fac46fda16abf9cd0813811dd6eb2f131665c32b0f2193fce959cf'],
  mar: [1966154, 'e4c20d649ab646e1d46da35f45d357eea25b7f28af4b0a7af3e205abaf6be788'],
  hin: [1389692, 'f3b6a0d320df38d886178cdd727b90dbf9df3db053adb32bd9cf73f0463cda07'],
  eng: [2952873, '45b4cb346724ac1774f1c36f42f182b887bcdb28ebe63e6fff90ac41f3fcff91'],
};
const CACHE = 'om-ocr';
const key = (n) => `https://localhost/om-ocr/${n}-${FILES[n][1].slice(0, 16)}`;
const store = () => caches.open(CACHE).catch(() => null);

/** Bytes still to be downloaded before these languages can be read. */
export async function ocrMissing(langs) {
  const c = await store(); let n = 0;
  for (const f of ['core', ...langs]) if (!(await c?.match(key(f)))) n += FILES[f][0];
  return n;
}

async function download(n, onBytes) {
  let err;
  for (const m of MIRRORS) {
    let got = 0;
    try {
      const ac = new AbortController(); let t = setTimeout(() => ac.abort(), 25000);
      const r = await fetch(m + n + '.gz', { signal: ac.signal }); if (!r.ok) throw new Error('HTTP ' + r.status);
      const rd = r.body.getReader(), parts = [];
      for (;;) { const { done, value } = await rd.read(); clearTimeout(t); if (done) break; t = setTimeout(() => ac.abort(), 25000); parts.push(value); got += value.length; onBytes(value.length); }
      const buf = await new Blob(parts).arrayBuffer();
      const sum = [...new Uint8Array(await crypto.subtle.digest('SHA-256', buf))].map(b => b.toString(16).padStart(2, '0')).join('');
      if (sum !== FILES[n][1]) throw new Error('Wrong file');
      return buf;
    } catch (e) { onBytes(-got); err = e; }
  }
  console.warn('ocr download', n, err); throw new Error('Could not download the text reader. Check the internet connection and try again.');
}

/**
 * Start reading. progress(text) reports what is happening. Returns { read(canvas), stop() };
 * read() gives { text: paragraphs[], words: [{ t, x, y, w, h }] } with boxes in canvas pixels.
 */
export async function startOcr(langs, progress = () => {}) {
  const need = await ocrMissing(langs), c = await store(), data = {}; let got = 0;
  for (const n of ['core', ...langs]) {
    const kept = await c?.match(key(n));
    if (kept) { data[n] = await kept.arrayBuffer(); continue; }
    data[n] = await download(n, (b) => { got += b; progress(`Downloading the text reader… ${Math.min(99, Math.round(got / need * 100))}%`); });
    await c?.put(key(n), new Response(data[n])).catch(() => {}); // no room: it is downloaded again next time
  }
  progress('Starting…');
  const { default: workerPath } = await import('tesseract.js/dist/worker.min.js?url');
  const core = URL.createObjectURL(new Blob([await new Response(new Blob([data.core]).stream().pipeThrough(new DecompressionStream('gzip'))).blob()], { type: 'text/javascript' }));
  // Tesseract's own worker, spoken to directly: its page library cannot take language data that is already here.
  const w = new Worker(new URL(workerPath, document.baseURI)); let onPage = () => {}, job = null, n = 0;
  const ask = (action, payload) => new Promise((resolve, reject) => { job = { resolve, reject }; w.postMessage({ workerId: 'om', jobId: 'j' + n++, action, payload }); });
  w.onmessage = ({ data: m }) => { if (m.status === 'resolve') job.resolve(m.data); else if (m.status === 'reject') job.reject(new Error(String(m.data))); else if (m.data?.status === 'recognizing text') onPage(m.data.progress); };
  w.onerror = (e) => { e.preventDefault(); job?.reject(new Error(e.message || 'worker')); };
  try {
    await ask('load', { options: { lstmOnly: true, corePath: core + '#core.js', logging: false } });
    await ask('loadLanguage', { langs: langs.map(l => ({ code: l, data: new Uint8Array(data[l]) })), options: { cacheMethod: 'none', gzip: true, lstmOnly: true } });
    await ask('initialize', { langs: langs.join('+'), oem: 1, config: {} }); // 1 = LSTM only
    await ask('setParameters', { params: { user_defined_dpi: '300' } });
  } catch (e) { w.terminate(); console.warn('ocr', e); throw new Error('Reading text does not work on this phone. Updating "Android System WebView" may help.'); }
  finally { URL.revokeObjectURL(core); }
  return {
    async read(canvas, onProgress = () => {}) {
      onPage = onProgress;
      const png = await new Promise(r => canvas.toBlob(r, 'image/png')), image = new Uint8Array(await png.arrayBuffer());
      const d = await ask('recognize', { image, options: {}, output: { blocks: true } });
      const paras = (d.blocks || []).flatMap(b => b.paragraphs), words = [];
      const text = paras.map(p => p.lines.map(l => l.words.filter(x => x.text.trim() && x.confidence > 15).map(x => {
        words.push({ t: x.text.trim(), x: x.bbox.x0, y: x.bbox.y0, w: x.bbox.x1 - x.bbox.x0, h: x.bbox.y1 - x.bbox.y0 }); return x.text.trim();
      }).join(' ')).filter(Boolean)).filter(l => l.length);
      return { text, words };
    },
    stop: () => w.terminate(),
  };
}
