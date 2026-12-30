// "Photo to text": pictures and scanned PDFs → an editable document, a searchable PDF or plain text.
import { PDFDocument } from 'pdf-lib';
import { form, loading, loadingText, esc } from '../core/ui.js';
import { baseName, extOf, fmtSize } from '../core/io.js';
import { openPdf, renderPageCanvas } from '../core/pdfjs.js';
import { getSettings } from '../core/store.js';
import { startOcr, ocrMissing } from '../core/ocr.js';
import { addText } from '../core/pdf-text.js';
import { wordsToTable } from '../core/table-cluster.js';

const LANGS = [['mar+eng', 'मराठी + English'], ['hin+eng', 'हिंदी + English'], ['eng', 'English'], ['mar', 'मराठी'], ['hin', 'हिंदी']];
const MAX = 3200; // longest side of a picture, in pixels
const longSide = (page) => { const v = page.getViewport({ scale: 1 }); return Math.max(v.width, v.height); };
const isPdf = (f) => extOf(f.name) === 'pdf' || f.type === 'application/pdf';

async function pictureCanvas(f) {
  const img = await createImageBitmap(f).catch(() => { throw new Error(`Couldn't read ${f.name}`); });
  // small pictures are enlarged: letters under about 20 pixels are read badly
  const long = Math.max(img.width, img.height), k = Math.min(MAX / long, Math.max(1, Math.min(3, 1800 / long)));
  const c = document.createElement('canvas'); c.width = Math.round(img.width * k); c.height = Math.round(img.height * k);
  const g = c.getContext('2d'); g.imageSmoothingQuality = 'high'; g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.drawImage(img, 0, 0, c.width, c.height); img.close();
  return c;
}

/** Takes shadows and uneven light out of a photo: every spot is divided by the brightness of the paper around it. */
function evenLight(c) {
  const g = c.getContext('2d', { willReadFrequently: true }), im = g.getImageData(0, 0, c.width, c.height), d = im.data, W = c.width, H = c.height;
  const B = Math.max(12, Math.round(Math.max(W, H) / 70)), w = Math.ceil(W / B), hh = Math.ceil(H / B), L = new Uint8Array(W * H), paper = new Float32Array(w * hh);
  for (let p = 0, i = 0; p < L.length; p++, i += 4) L[p] = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
  for (let by = 0; by < hh; by++) for (let bx = 0; bx < w; bx++) {
    const hist = new Uint16Array(256); let n = 0;
    for (let y = by * B; y < Math.min(H, by * B + B); y += 2) for (let x = bx * B; x < Math.min(W, bx * B + B); x += 2) { hist[L[y * W + x]]++; n++; }
    let v = 255, a = 0; while (v > 0 && (a += hist[v]) < n * 0.2) v--; paper[by * w + bx] = v; // the lighter fifth is paper, not ink
  }
  const small = document.createElement('canvas'); small.width = w; small.height = hh; const sg = small.getContext('2d'), si = sg.createImageData(w, hh);
  for (let y = 0; y < hh; y++) for (let x = 0; x < w; x++) {
    let m = 0; for (let j = -1; j < 2; j++) for (let k = -1; k < 2; k++) m = Math.max(m, paper[Math.min(hh - 1, Math.max(0, y + j)) * w + Math.min(w - 1, Math.max(0, x + k))]);
    const i = (y * w + x) * 4; si.data[i] = si.data[i + 1] = si.data[i + 2] = Math.max(24, (m + paper[y * w + x]) / 2); si.data[i + 3] = 255;
  }
  sg.putImageData(si, 0, 0);
  const big = document.createElement('canvas'); big.width = W; big.height = H; const bg = big.getContext('2d', { willReadFrequently: true }); bg.imageSmoothingQuality = 'high'; bg.drawImage(small, 0, 0, w * B, hh * B);
  const b = bg.getImageData(0, 0, W, H).data;
  for (let p = 0, i = 0; p < L.length; p++, i += 4) d[i] = d[i + 1] = d[i + 2] = Math.min(255, L[p] / b[i] * 255);
  g.putImageData(im, 0, 0); big.width = small.width = 0; return c;
}

/** Asks what to make, reads every page, and returns { blob, name } or { html, name } for the Word editor. */
export async function readText(files, preset = {}) {
  const base = baseName(files[0].name);
  const r = await form('Photo to text', [
    { key: 'lang', label: 'Language in the picture', type: 'select', value: localStorage.getItem('om_ocr_lang') || { hi: 'hin+eng', en: 'eng' }[getSettings().lang] || 'mar+eng', options: LANGS },
    { key: 'out', label: 'Make', type: 'select', value: preset.out || 'word', options: [['word', 'Word document (editable)'], ['pdf', 'Searchable PDF'], ['txt', 'Text file']] },
  ], 'Read text');
  if (!r) return null;
  localStorage.setItem('om_ocr_lang', r.lang);
  const langs = r.lang.split('+'), need = await ocrMissing(langs);
  if (need) {
    const ok = await form('Download needed', [], 'Download', `To read this language the app downloads ${fmtSize(need)} once. After that it works without internet, and your pictures never leave the phone.`);
    if (!ok) return null;
  }
  loading('Starting…'); let ocr;
  try {
    ocr = await startOcr(langs, loadingText);
    const pages = [], docs = []; // docs: for a PDF result, each source file with its own pages
    for (const [i, f] of files.entries()) {
      const pdf = isPdf(f) ? await openPdf(new Uint8Array(await f.arrayBuffer())) : null, n = pdf ? pdf.numPages : 1, own = [];
      for (let k = 1; k <= n; k++) {
        const say = (p) => loadingText(`Reading ${files.length > 1 ? `file ${i + 1} of ${files.length}, ` : ''}page ${k} of ${n}… ${Math.round(p * 100)}%`); say(0);
        const scale = pdf ? Math.min(3, MAX / longSide(await pdf.getPage(k))) : 1;
        const c = pdf ? await renderPageCanvas(pdf, k, scale) : await pictureCanvas(f);
        const jpg = pdf || r.out !== 'pdf' ? null : await new Promise(res => c.toBlob(res, 'image/jpeg', 0.88)), got = await ocr.read(pdf ? c : evenLight(c), say);
        pages.push(got.text); own.push({ words: got.words, scale, w: c.width, h: c.height, jpg });
        c.width = c.height = 0;
      }
      docs.push({ f, pdf: !!pdf, pages: own });
    }
    if (!pages.some(p => p.length)) throw new Error('No text was found. Try a sharper photo or another language.');
    if (r.out === 'word') return { name: base + '.docx', html: pages.map(p => p.map(lines => `<p>${lines.map(esc).join(' ')}</p>`).join('')).join('<hr class="pagebreak">') };
    if (r.out === 'txt') return { name: base + '.txt', blob: new Blob([pages.map(p => p.map(l => l.join('\n')).join('\n\n')).join('\n\n')], { type: 'text/plain;charset=utf-8' }) };
    loadingText('Creating PDF…');
    const out = await PDFDocument.create(), text = [];
    for (const d of docs) {
      const src = d.pdf ? await PDFDocument.load(await d.f.arrayBuffer(), { ignoreEncryption: true }) : null;
      for (const [k, p] of d.pages.entries()) {
        let s = 1 / p.scale;
        if (src && !src.getPage(k).getRotation().angle && !src.getPage(k).getCropBox().x && !src.getPage(k).getCropBox().y) out.addPage((await out.copyPages(src, [k]))[0]); // the page itself, untouched
        else {
          const jpg = p.jpg || await openPdf(new Uint8Array(await d.f.arrayBuffer())).then(x => renderPageCanvas(x, k + 1, p.scale)).then(c => new Promise(res => c.toBlob(res, 'image/jpeg', 0.88)));
          if (!src) s = Math.min(595.28 / Math.min(p.w, p.h), 841.89 / Math.max(p.w, p.h)); // a picture fills an A4 sheet
          const pg = out.addPage([p.w * s, p.h * s]); pg.drawImage(await out.embedJpg(await jpg.arrayBuffer()), { x: 0, y: 0, width: p.w * s, height: p.h * s });
        }
        text.push(p.words.map(w => ({ t: w.t, x: w.x * s, y: w.y * s, w: w.w * s, h: w.h * s })));
      }
    }
    return { name: base + ' (searchable).pdf', blob: await addText(await out.save(), text) };
  } finally { loading(false); ocr?.stop(); }
}

/** "Photo to table": a photo of a printed table → rows of cell texts, or null when cancelled. */
export async function readTable(file) {
  const r = await form('Photo to table', [
    { key: 'lang', label: 'Language in the picture', type: 'select', value: localStorage.getItem('om_ocr_lang') || { hi: 'hin+eng', en: 'eng' }[getSettings().lang] || 'mar+eng', options: LANGS },
  ], 'Read table', 'Take the photo straight from above, with the whole table in it. Numbers are read best in good light.');
  if (!r) return null;
  localStorage.setItem('om_ocr_lang', r.lang);
  const langs = r.lang.split('+'), need = await ocrMissing(langs);
  if (need) {
    const ok = await form('Download needed', [], 'Download', `To read this language the app downloads ${fmtSize(need)} once. After that it works without internet, and your pictures never leave the phone.`);
    if (!ok) return null;
  }
  loading('Starting…'); let ocr;
  try {
    ocr = await startOcr(langs, loadingText);
    const c = await pictureCanvas(file);
    const got = await ocr.read(evenLight(c), (p) => loadingText(`Reading the table… ${Math.round(p * 100)}%`));
    c.width = c.height = 0;
    return wordsToTable(got.words);
  } finally { loading(false); ocr?.stop(); }
}
