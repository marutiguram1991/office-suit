// PDF tools: merge, split, rotate, delete, reorder, extract, watermark, page numbers, compress,
// images→PDF (incl. camera scan), PDF→images, PDF→Word, Office→PDF, edit metadata.
import { fileIcon } from '../core/art.js';
import { PDFDocument, degrees, rgb, StandardFonts } from 'pdf-lib';
import JSZip from 'jszip';
import { cleanHtml } from '../core/safe.js';
import { checkSvg } from '../core/motion.js';
import { icon, h, esc, toast, form, withLoading, loading, sheet } from '../core/ui.js';
import { pickFiles, ACCEPT, fmtSize, baseName, saveToDevice, shareFile, extOf, kindOf } from '../core/io.js';
import { putBlob, upsertRecent, newId } from '../core/store.js';
import { openPdf, renderPageCanvas, parseRanges, parseGroups, extractText } from '../core/pdfjs.js';

const app = () => document.getElementById('app');
const T = {
  merge: ['Merge PDF', 'Combine several PDFs into one, in the order you choose.', true],
  split: ['Split PDF', 'Split a PDF into several files by page ranges, or one file per page.', false],
  img2pdf: ['Images to PDF', 'Turn photos or scans into a single PDF. Reorder them before creating.', true],
  rotate: ['Rotate pages', 'Rotate all pages or only selected pages.', false],
  delete: ['Delete pages', 'Remove pages you don\'t need.', false],
  reorder: ['Reorder pages', 'Move pages up or down, then save.', false],
  extract: ['Extract pages', 'Copy selected pages into a new PDF.', false],
  watermark: ['Watermark', 'Stamp text such as CONFIDENTIAL across every page.', false],
  pagenum: ['Page numbers', 'Add page numbers to the footer or header.', false],
  compress: ['Compress PDF', 'Shrink large scanned PDFs by re-compressing page images. Text in the result will not be selectable.', false],
  grayscale: ['Grayscale PDF', 'Convert color PDFs or scans to crisp Black & White / Grayscale for smaller size and clean printing.', false],
  pdf2img: ['PDF to images', 'Save every page as a JPG/PNG image.', false],
  pdf2word: ['PDF to Word', 'Extract the text of a PDF into an editable document.', false],
  ocr: ['Photo to text', 'Read the text in photos and scanned PDFs, in Marathi, Hindi and English. Make a Word document, a searchable PDF or a text file.', true],
  office2pdf: ['Office to PDF', 'Convert Word, Excel or PowerPoint files to PDF.', false],
  crop: ['Crop pages', 'Trim white margins from every page (or selected pages).', false],
  nup: ['Pages per sheet', 'Put 2 or 4 pages on each sheet to save paper when printing.', false],
  meta: ['Edit PDF info', 'Change title, author, subject and keywords.', false],
  pdf2txt: ['PDF to Text', 'Extract all readable text from a PDF into a clean .txt file.', false],
  pdf2csv: ['PDF to CSV / Excel', 'Extract tabular rows from a PDF into a .csv file you can open in Sheets/Excel.', false],
  flatten: ['Flatten PDF', 'Lock form fields and annotations into flat pages for safe sharing.', false],
  splitn: ['Split by N pages', 'Split a PDF into equal multi-page chunks (bundled as a ZIP).', false],
  protect: ['Protect PDF', 'Lock a PDF with a password. It can only be opened by someone who knows the password (AES-256).', false],
  comparepdf: ['Compare PDF', 'Find what changed between two versions of a PDF. Put the older one first; every added and removed word is marked in a new document.', true],
  unlock: ['Unlock PDF', 'Remove password protection using the current password.', false],
};

export async function runTool(id, opts = {}) {
  const [title, desc, multi] = T[id];
  let files = opts.files ? [...opts.files] : [];
  const root = h(`<div class="editor"><div class="appbar"><button class="icon-btn back">${icon('arrow-left')}</button><div class="title">${esc(title)}</div></div><div class="screen"><div class="tool-screen"><p class="hint">${esc(desc)}</p><div class="list"></div><div class="actions"></div><div class="result"></div></div></div></div>`);
  app().innerHTML = ''; app().appendChild(root);
  const back = () => window.__om.renderShell();
  root.querySelector('.back').onclick = back;
  const list = root.querySelector('.list'), actions = root.querySelector('.actions'), result = root.querySelector('.result');
  const accept = id === 'img2pdf' ? ACCEPT.image : id === 'ocr' ? ACCEPT.image + ',' + ACCEPT.pdf : id === 'office2pdf' ? '.docx,.doc,.xlsx,.xls,.csv,.pptx' : ACCEPT.pdf;

  async function add(camera = false) {
    let picked;
    if (camera) {
      picked = await new Promise(res => { const i = document.createElement('input'); i.type = 'file'; i.accept = 'image/*'; i.capture = 'environment'; i.onchange = () => res([...i.files]); i.click(); });
    } else picked = await pickFiles(accept, multi);
    if (!picked.length) return;
    if (camera) {
      const { scanEdit } = await import('./scanner.js');
      for (let k = 0; k < picked.length; k++) { const r = await scanEdit(picked[k]); if (r) picked[k] = r; }
    }
    files = multi ? files.concat(picked) : picked.slice(0, 1);
    render();
  }
  async function adjust(i) {
    const { scanEdit } = await import('./scanner.js');
    const r = await scanEdit(files[i]); if (r) { files[i] = r; render(); }
  }
  const thumbMap = new Map();
  const thumbUrl = (f) => { if (!thumbMap.has(f)) thumbMap.set(f, URL.createObjectURL(f)); return thumbMap.get(f); };
  function render() {
    list.innerHTML = '';
    files.forEach((f, i) => {
      const kind = kindOf(f.name) === 'unknown' && f.type.startsWith('image/') ? 'image' : kindOf(f.name);
      const row = h(`<div class="picked">${kind === 'image' ? `<img class="pick-thumb" src="${thumbUrl(f)}" alt="">` : fileIcon(kind, 'sm')}<div class="meta"><div class="name">${esc(f.name)}</div><div style="font-size:12px;color:var(--muted)">${fmtSize(f.size)}</div></div>
        ${multi && files.length > 1 ? `<button class="icon-btn" data-a="up">${icon('arrow-up', 'sm')}</button><button class="icon-btn" data-a="down">${icon('arrow-down', 'sm')}</button>` : ''}${id === 'img2pdf' || (id === 'ocr' && kind === 'image') ? `<button class="icon-btn" data-a="adj" title="Crop & enhance">${icon('crop', 'sm')}</button>` : ''}<button class="icon-btn" data-a="rm">${icon('x', 'sm')}</button></div>`);
      row.querySelector('[data-a=adj]') && (row.querySelector('[data-a=adj]').onclick = () => adjust(i));
      row.querySelector('[data-a=rm]').onclick = () => { files.splice(i, 1); render(); };
      row.querySelector('[data-a=up]') && (row.querySelector('[data-a=up]').onclick = () => { if (i) { [files[i - 1], files[i]] = [files[i], files[i - 1]]; render(); } });
      row.querySelector('[data-a=down]') && (row.querySelector('[data-a=down]').onclick = () => { if (i < files.length - 1) { [files[i + 1], files[i]] = [files[i], files[i + 1]]; render(); } });
      list.appendChild(row);
    });
    actions.innerHTML = '';
    if (!files.length || multi) {
      const b = h(`<button class="btn tonal block" style="margin:6px 0">${icon('plus', 'sm')} ${files.length ? 'Add more' : id === 'img2pdf' ? 'Choose images' : id === 'ocr' ? 'Choose photos or PDFs' : id === 'office2pdf' ? 'Choose a document' : 'Choose PDF' + (multi ? 's' : '')}</button>`);
      b.onclick = () => add(false); actions.appendChild(b);
      if (id === 'img2pdf' || id === 'ocr') { const c = h(`<button class="btn tonal block" style="margin:6px 0">${icon('camera', 'sm')} Take photo</button>`); c.onclick = () => add(true); actions.appendChild(c); }
    } else {
      const ch = h(`<button class="btn tonal block" style="margin:6px 0">Choose a different file</button>`); ch.onclick = () => add(false); actions.appendChild(ch);
    }
    if (id === 'comparepdf' && files.length) list.querySelectorAll('.picked .name').forEach((n, k) => { if (k < 2) n.insertAdjacentHTML('afterbegin', `<b class="cmp-tag">${k ? 'Newer' : 'Older'}</b> `); });
    if (files.length && (!multi || files.length >= (id === 'merge' || id === 'comparepdf' ? 2 : 1))) {
      const go = h(`<button class="btn primary block" style="margin-top:10px">${esc(title)}</button>`);
      go.onclick = () => run().catch(e => { loading(false); console.error(e); toast(e.message || String(e)); });
      actions.appendChild(go);
    } else if ((id === 'merge' || id === 'comparepdf') && files.length === 1) actions.appendChild(h('<p class="hint">Add at least one more PDF.</p>'));
    if (id === 'reorder' && files.length) reorderUI();
  }

  // ---- reorder UI with thumbnails ----
  let order = null, thumbs = [];
  async function reorderUI() {
    const doc = await openPdf(new Uint8Array(await files[0].arrayBuffer()));
    if (!order || order.length !== doc.numPages) order = Array.from({ length: doc.numPages }, (_, i) => i);
    const grid = h('<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(110px,1fr));gap:10px;margin-top:12px"></div>');
    list.appendChild(grid);
    if (thumbs.length !== doc.numPages) { thumbs = []; for (let i = 1; i <= Math.min(doc.numPages, 200); i++) thumbs.push((await renderPageCanvas(doc, i, 0.3)).toDataURL('image/jpeg', 0.7)); }
    const draw = () => {
      grid.innerHTML = '';
      order.forEach((p, k) => {
        const c = h(`<div style="background:var(--surface);border-radius:10px;padding:6px;box-shadow:var(--shadow);text-align:center"><img src="${thumbs[p] || ''}" style="width:100%;border:1px solid var(--border);border-radius:4px"><div style="font-size:12px;margin:4px 0">Page ${p + 1}</div><div style="display:flex;justify-content:center"><button class="icon-btn" data-a="l">${icon('arrow-left', 'sm')}</button><button class="icon-btn" data-a="r">${icon('arrow-right', 'sm')}</button></div></div>`);
        c.querySelector('[data-a=l]').onclick = () => { if (k) { [order[k - 1], order[k]] = [order[k], order[k - 1]]; draw(); } };
        c.querySelector('[data-a=r]').onclick = () => { if (k < order.length - 1) { [order[k + 1], order[k]] = [order[k], order[k + 1]]; draw(); } };
        grid.appendChild(c);
      });
    };
    draw();
  }

  async function loadPdf(f) {
    try { return await PDFDocument.load(await f.arrayBuffer(), { ignoreEncryption: true }); }
    catch { throw new Error(`Couldn't read ${f.name}. It may be damaged or password protected.`); }
  }
  const out = async (pdf) => new Blob([await pdf.save({ useObjectStreams: true })], { type: 'application/pdf' });

  async function run() {
    let blob, name, isZip = false, openKind = 'pdf';
    const f = files[0]; const base = f ? baseName(f.name) : 'Document';
    if (id === 'ocr') {
      const r = await (await import('./ocr.js')).readText(files); if (!r) return;
      if (r.html) return window.__om.openEditor('word', { template: { html: () => r.html }, name: r.name });
      ({ blob, name } = r);
    } else if (id === 'merge') {
      blob = await withLoading('Merging…', async () => { const o = await PDFDocument.create(); for (const x of files) { const d = await loadPdf(x); (await o.copyPages(d, d.getPageIndices())).forEach(p => o.addPage(p)); } return out(o); });
      name = 'Merged.pdf';
    } else if (id === 'split') {
      const src = await loadPdf(f); const n = src.getPageCount();
      const r = await form('Split', [{ key: 'mode', label: 'How to split', type: 'select', value: 'ranges', options: [['ranges', 'By page ranges'], ['every', 'Every page into a separate file'], ['n', 'Every N pages']] }, { key: 'ranges', label: `Ranges (1–${n}), e.g. 1-3, 4-6`, value: `1-${Math.ceil(n / 2)}, ${Math.ceil(n / 2) + 1}-${n}` }, { key: 'n', label: 'N (for "Every N pages")', type: 'number', value: 2 }], 'Split');
      if (!r) return;
      let groups = r.mode === 'every' ? Array.from({ length: n }, (_, i) => [i]) : r.mode === 'n' ? Array.from({ length: Math.ceil(n / Math.max(1, +r.n)) }, (_, k) => Array.from({ length: Math.min(+r.n, n - k * r.n) }, (_, j) => k * r.n + j)) : parseGroups(r.ranges, n);
      if (!groups.length) throw new Error('No valid pages selected');
      const parts = await withLoading('Splitting…', async () => { const res = []; for (const g of groups) { const o = await PDFDocument.create(); (await o.copyPages(src, g)).forEach(p => o.addPage(p)); res.push({ name: `${base} (pages ${g[0] + 1}${g.length > 1 ? '-' + (g[g.length - 1] + 1) : ''}).pdf`, blob: await out(o) }); } return res; });
      if (parts.length === 1) { blob = parts[0].blob; name = parts[0].name; }
      else { const z = new JSZip(); parts.forEach(p => z.file(p.name, p.blob)); blob = await z.generateAsync({ type: 'blob' }); name = base + ' (split).zip'; isZip = true; }
    } else if (id === 'img2pdf') {
      const r = await form('PDF options', [{ key: 'size', label: 'Page size', type: 'select', value: 'fit', options: [['fit', 'Same as image'], ['a4', 'A4'], ['letter', 'Letter']] }, { key: 'orient', label: 'Orientation (A4/Letter)', type: 'select', value: 'auto', options: [['auto', 'Automatic'], ['portrait', 'Portrait'], ['landscape', 'Landscape']] }, { key: 'margin', label: 'Margin', type: 'select', value: '0', options: [['0', 'None'], ['20', 'Small'], ['40', 'Large']] }, { key: 'q', label: 'Quality', type: 'select', value: '0.85', options: [['0.92', 'High'], ['0.85', 'Standard'], ['0.65', 'Smaller file']] }], 'Create PDF');
      if (!r) return;
      blob = await withLoading('Creating PDF…', async () => {
        const o = await PDFDocument.create();
        for (const x of files) {
          const url = URL.createObjectURL(x);
          const img = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = () => rej(new Error('Cannot read image ' + x.name)); i.src = url; });
          const max = 2400, s = Math.min(1, max / Math.max(img.width, img.height));
          const c = document.createElement('canvas'); c.width = Math.round(img.width * s); c.height = Math.round(img.height * s);
          const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.drawImage(img, 0, 0, c.width, c.height); URL.revokeObjectURL(url);
          const jpg = await o.embedJpg(await (await fetch(c.toDataURL('image/jpeg', +r.q))).arrayBuffer());
          const m = +r.margin;
          let pw, ph;
          if (r.size === 'fit') { pw = c.width * 0.75 + 2 * m; ph = c.height * 0.75 + 2 * m; }
          else { [pw, ph] = r.size === 'a4' ? [595.28, 841.89] : [612, 792]; const land = r.orient === 'landscape' || (r.orient === 'auto' && c.width > c.height); if (land) [pw, ph] = [ph, pw]; }
          const page = o.addPage([pw, ph]);
          const sc = Math.min((pw - 2 * m) / jpg.width, (ph - 2 * m) / jpg.height);
          page.drawImage(jpg, { x: (pw - jpg.width * sc) / 2, y: (ph - jpg.height * sc) / 2, width: jpg.width * sc, height: jpg.height * sc });
        }
        return out(o);
      });
      name = files.length === 1 ? baseName(files[0].name) + '.pdf' : `Scan ${new Date().toLocaleDateString('en-GB').replace(/\//g, '-')}.pdf`;
    } else if (id === 'rotate') {
      const src = await loadPdf(f); const n = src.getPageCount();
      const r = await form('Rotate', [{ key: 'a', label: 'Rotation', type: 'select', value: '90', options: [['90', '90° clockwise'], ['180', '180°'], ['270', '90° counter-clockwise']] }, { key: 'p', label: `Pages (1–${n}), "all" or e.g. 1,3-5`, value: 'all' }], 'Rotate');
      if (!r) return;
      parseRanges(r.p, n).forEach(i => { const pg = src.getPage(i); pg.setRotation(degrees((pg.getRotation().angle + +r.a) % 360)); });
      blob = await out(src); name = base + ' (rotated).pdf';
    } else if (id === 'delete' || id === 'extract') {
      const src = await loadPdf(f); const n = src.getPageCount();
      const r = await form(id === 'delete' ? 'Delete pages' : 'Extract pages', [{ key: 'p', label: `Pages (1–${n}), e.g. 2, 5-7` }], id === 'delete' ? 'Delete' : 'Extract');
      if (!r) return;
      const sel = parseRanges(r.p || 'none', n);
      if (!r.p || !sel.length) throw new Error('Enter the pages first');
      const keep = id === 'delete' ? src.getPageIndices().filter(i => !sel.includes(i)) : sel;
      if (!keep.length) throw new Error('That would remove every page');
      const o = await PDFDocument.create(); (await o.copyPages(src, keep)).forEach(p => o.addPage(p));
      blob = await out(o); name = base + (id === 'delete' ? ' (edited).pdf' : ` (pages ${r.p.replace(/\s/g, '')}).pdf`);
    } else if (id === 'reorder') {
      const src = await loadPdf(f); const o = await PDFDocument.create();
      (await o.copyPages(src, order || src.getPageIndices())).forEach(p => o.addPage(p));
      blob = await out(o); name = base + ' (reordered).pdf';
    } else if (id === 'watermark') {
      const r = await form('Watermark', [{ key: 't', label: 'Text', value: 'CONFIDENTIAL' }, { key: 's', label: 'Size', type: 'select', value: '60', options: [['36', 'Small'], ['60', 'Medium'], ['90', 'Large']] }, { key: 'o', label: 'Opacity', type: 'select', value: '0.2', options: [['0.1', 'Very light'], ['0.2', 'Light'], ['0.35', 'Medium'], ['0.6', 'Strong']] }, { key: 'c', label: 'Color', type: 'select', value: 'red', options: [['red', 'Red'], ['gray', 'Gray'], ['blue', 'Blue'], ['black', 'Black']] }, { key: 'pos', label: 'Position', type: 'select', value: 'diag', options: [['diag', 'Diagonal, centered'], ['center', 'Horizontal, centered'], ['bottom', 'Bottom']] }], 'Apply');
      if (!r || !r.t) return;
      const src = await loadPdf(f); const font = await src.embedFont(StandardFonts.HelveticaBold);
      const col = { red: rgb(0.85, 0.1, 0.1), gray: rgb(0.5, 0.5, 0.5), blue: rgb(0.1, 0.3, 0.8), black: rgb(0, 0, 0) }[r.c];
      const text = r.t.replace(/[^\x20-\x7E]/g, '?'); const size = +r.s;
      src.getPages().forEach(p => {
        const { width, height } = p.getSize(); const tw = font.widthOfTextAtSize(text, size);
        if (r.pos === 'diag') { const a = Math.atan2(height, width); p.drawText(text, { x: width / 2 - Math.cos(a) * tw / 2 + Math.sin(a) * size / 3, y: height / 2 - Math.sin(a) * tw / 2 - Math.cos(a) * size / 3, size, font, color: col, opacity: +r.o, rotate: degrees(a * 180 / Math.PI) }); }
        else p.drawText(text, { x: (width - tw) / 2, y: r.pos === 'bottom' ? 30 : height / 2 - size / 3, size, font, color: col, opacity: +r.o });
      });
      blob = await out(src); name = base + ' (watermarked).pdf';
    } else if (id === 'pagenum') {
      const r = await form('Page numbers', [{ key: 'pos', label: 'Position', type: 'select', value: 'bc', options: [['bc', 'Bottom center'], ['br', 'Bottom right'], ['bl', 'Bottom left'], ['tc', 'Top center'], ['tr', 'Top right']] }, { key: 'fmt', label: 'Format', type: 'select', value: 'n', options: [['n', '1, 2, 3'], ['pn', 'Page 1'], ['pnt', 'Page 1 of N'], ['nt', '1 / N']] }, { key: 'start', label: 'Start at', type: 'number', value: 1 }, { key: 'skip', label: 'Skip first page', type: 'checkbox', value: false }], 'Add');
      if (!r) return;
      const src = await loadPdf(f); const font = await src.embedFont(StandardFonts.Helvetica); const pages = src.getPages(); const N = pages.length;
      pages.forEach((p, i) => {
        if (r.skip && i === 0) return;
        const n = i + (+r.start || 1) - (r.skip ? 1 : 0); const total = N - (r.skip ? 1 : 0) + (+r.start || 1) - 1;
        const t = { n: `${n}`, pn: `Page ${n}`, pnt: `Page ${n} of ${total}`, nt: `${n} / ${total}` }[r.fmt];
        const { width, height } = p.getSize(); const tw = font.widthOfTextAtSize(t, 10);
        const x = r.pos[1] === 'c' ? (width - tw) / 2 : r.pos[1] === 'r' ? width - tw - 36 : 36; const y = r.pos[0] === 'b' ? 22 : height - 30;
        p.drawText(t, { x, y, size: 10, font, color: rgb(0.25, 0.25, 0.25) });
      });
      blob = await out(src); name = base + ' (numbered).pdf';
    } else if (id === 'crop') {
      const src = await loadPdf(f); const n = src.getPageCount();
      const r = await form('Crop pages', [{ key: 't', label: 'Top (mm)', type: 'number', value: 15 }, { key: 'b', label: 'Bottom (mm)', type: 'number', value: 15 }, { key: 'l', label: 'Left (mm)', type: 'number', value: 15 }, { key: 'r', label: 'Right (mm)', type: 'number', value: 15 }, { key: 'p', label: `Pages (1–${n}) or "all"`, value: 'all' }], 'Crop');
      if (!r) return;
      const mm = (v) => Math.max(0, +v || 0) * 72 / 25.4;
      parseRanges(r.p || 'all', n).forEach(i => {
        const pg = src.getPage(i); const { x, y, width, height } = pg.getCropBox ? pg.getCropBox() : { x: 0, y: 0, ...pg.getSize() };
        const L = mm(r.l), R = mm(r.r), T = mm(r.t), B = mm(r.b);
        if (L + R >= width - 20 || T + B >= height - 20) throw new Error('Margins are bigger than the page');
        const box = [x + L, y + B, width - L - R, height - T - B];
        pg.setCropBox(...box); pg.setMediaBox(...box);
      });
      blob = await out(src); name = base + ' (cropped).pdf';
    } else if (id === 'nup') {
      const r = await form('Pages per sheet', [{ key: 'n', label: 'Pages on each sheet', type: 'select', value: '2', options: [['2', '2 pages (side by side)'], ['4', '4 pages (2 × 2)']] }, { key: 'size', label: 'Sheet size', type: 'select', value: 'a4', options: [['a4', 'A4'], ['letter', 'Letter']] }, { key: 'border', label: 'Thin border around each page', type: 'checkbox', value: true }], 'Create');
      if (!r) return;
      const src = await loadPdf(f); const o = await PDFDocument.create();
      const pages = await o.embedPages(src.getPages());
      const N = +r.n; let [SW, SH] = r.size === 'a4' ? [595.28, 841.89] : [612, 792]; if (N === 2) [SW, SH] = [SH, SW];
      const cols = 2, rows = N / 2, gap = 14, cw = (SW - gap * (cols + 1)) / cols, ch = (SH - gap * (rows + 1)) / rows;
      for (let i = 0; i < pages.length; i += N) {
        const sheet = o.addPage([SW, SH]);
        pages.slice(i, i + N).forEach((ep, k) => {
          const c = k % cols, rr = Math.floor(k / cols); const sc = Math.min(cw / ep.width, ch / ep.height);
          const w = ep.width * sc, hh = ep.height * sc; const x = gap + c * (cw + gap) + (cw - w) / 2, y = SH - (gap + rr * (ch + gap)) - ch + (ch - hh) / 2;
          sheet.drawPage(ep, { x, y, width: w, height: hh });
          if (r.border) sheet.drawRectangle({ x, y, width: w, height: hh, borderColor: rgb(0.7, 0.7, 0.7), borderWidth: 0.5 });
        });
      }
      blob = await out(o); name = base + ` (${N} per sheet).pdf`;
    } else if (id === 'grayscale') {
      const r = await form('Grayscale options', [{ key: 'mode', label: 'Style', type: 'select', value: 'gray', options: [['gray', 'Grayscale (smooth)'], ['bw', 'High-contrast Black & White']] }, { key: 'q', label: 'Quality', type: 'select', value: '1.5', options: [['1.2', 'Compact'], ['1.5', 'Standard'], ['2.0', 'High (sharp)']] }], 'Convert');
      if (!r) return;
      blob = await withLoading('Converting to grayscale…', async () => {
        const doc = await openPdf(new Uint8Array(await f.arrayBuffer())); const o = await PDFDocument.create();
        for (let i = 1; i <= doc.numPages; i++) {
          const page = await doc.getPage(i); const vp1 = page.getViewport({ scale: 1 });
          const c = await renderPageCanvas(doc, i, +r.q);
          const g = c.getContext('2d', { willReadFrequently: true });
          const img = g.getImageData(0, 0, c.width, c.height), d = img.data;
          const bw = r.mode === 'bw';
          for (let j = 0; j < d.length; j += 4) {
            const lum = 0.299 * d[j] + 0.587 * d[j + 1] + 0.114 * d[j + 2];
            const v = bw ? (lum > 165 ? 255 : lum < 90 ? 0 : Math.max(0, Math.min(255, (lum - 90) * 3.4))) : lum;
            d[j] = d[j + 1] = d[j + 2] = v;
          }
          g.putImageData(img, 0, 0);
          const jpg = await o.embedJpg(await (await fetch(c.toDataURL('image/jpeg', 0.8))).arrayBuffer());
          o.addPage([vp1.width, vp1.height]).drawImage(jpg, { x: 0, y: 0, width: vp1.width, height: vp1.height });
        }
        return out(o);
      });
      name = base + ' (grayscale).pdf';
    } else if (id === 'compress') {
      const r = await form('Compression', [{ key: 'lvl', label: 'Level', type: 'select', value: 'med', options: [['low', 'Light (best quality)'], ['med', 'Recommended'], ['high', 'Strong (smallest file)']] }], 'Compress');
      if (!r) return;
      const [dpiScale, q] = { low: [1.6, 0.8], med: [1.3, 0.65], high: [1, 0.45] }[r.lvl];
      blob = await withLoading('Compressing…', async () => {
        const doc = await openPdf(new Uint8Array(await f.arrayBuffer())); const o = await PDFDocument.create();
        for (let i = 1; i <= doc.numPages; i++) {
          const page = await doc.getPage(i); const vp1 = page.getViewport({ scale: 1 });
          const c = await renderPageCanvas(doc, i, dpiScale);
          const jpg = await o.embedJpg(await (await fetch(c.toDataURL('image/jpeg', q))).arrayBuffer());
          o.addPage([vp1.width, vp1.height]).drawImage(jpg, { x: 0, y: 0, width: vp1.width, height: vp1.height });
        }
        return out(o);
      });
      if (blob.size >= f.size) { toast('This PDF is already well compressed — keeping the original.'); blob = f; }
      name = base + ' (compressed).pdf';
    } else if (id === 'pdf2img') {
      const r = await form('Image options', [{ key: 'fmt', label: 'Format', type: 'select', value: 'jpg', options: [['jpg', 'JPG'], ['png', 'PNG']] }, { key: 'q', label: 'Resolution', type: 'select', value: '2', options: [['1.4', 'Screen (100 dpi)'], ['2', 'Standard (150 dpi)'], ['4', 'High (300 dpi)']] }], 'Convert');
      if (!r) return;
      const doc = await openPdf(new Uint8Array(await f.arrayBuffer()));
      const imgs = await withLoading('Rendering pages…', async () => { const res = []; for (let i = 1; i <= doc.numPages; i++) { const c = await renderPageCanvas(doc, i, +r.q); res.push(await new Promise(rs => c.toBlob(rs, r.fmt === 'png' ? 'image/png' : 'image/jpeg', 0.9))); } return res; });
      if (imgs.length === 1) { blob = imgs[0]; name = `${base}.${r.fmt}`; openKind = null; }
      else { const z = new JSZip(); imgs.forEach((b, i) => z.file(`${base} - page ${i + 1}.${r.fmt}`, b)); blob = await z.generateAsync({ type: 'blob' }); name = base + ' (images).zip'; isZip = true; }
    } else if (id === 'comparepdf') {
      if (files.length > 2) toast('Only the first two PDFs are compared');
      const { compareBlocks } = await import('../editors/compare.js');
      const r = await withLoading('Comparing…', async () => {
        const read = async (x) => {
          let doc; try { doc = await openPdf(new Uint8Array(await x.arrayBuffer())); } catch { throw new Error(`Couldn't read ${x.name}. It may be damaged or password protected.`); }
          return (await extractText(doc)).flat().map(l => ({ tag: 'p', text: l.text.replace(/\s+/g, ' ').trim() })).filter(b => b.text);
        };
        const A = await read(files[0]), B = await read(files[1]);
        if (!A.length || !B.length) throw new Error(`${(!A.length ? files[0] : files[1]).name} has no text to compare — it may be a scan. Use Photo to text on it first.`);
        return compareBlocks(A, B);
      });
      if (!r.added && !r.removed && !r.changed) { toast('Both PDFs have the same text'); return; }
      await window.__om.openEditor('word', { template: { html: () => r.html }, name: `Compare – ${baseName(files[0].name)} vs ${baseName(files[1].name)}.docx`.replace(/[\\/:*?"<>|]/g, '-') });
      toast(`${r.changed} changed, ${r.added} added, ${r.removed} removed. Review → Changes to accept or reject`, 6000);
      return;
    } else if (id === 'pdf2word') {
      const doc = await openPdf(new Uint8Array(await f.arrayBuffer()));
      const paras = await withLoading('Extracting text…', () => extractText(doc));
      const html = paras.map((lines, i) => lines.map(l => `<p>${esc(l.text)}</p>`).join('') + (i < paras.length - 1 ? '<hr class="pagebreak">' : '')).join('');
      if (!html.replace(/<[^>]+>/g, '').trim()) { // a scan: read the pictures instead
        toast('This PDF is a scan, so its text is read from the pictures.', 4000);
        return runTool('ocr', { files: [f], go: true });
      }
      return window.__om.openEditor('word', { template: { html: () => html }, name: base + '.docx' });
    } else if (id === 'office2pdf') {
      const k = kindOf(f.name);
      blob = await withLoading('Converting…', async () => {
        const { elementToPdf } = await import('../editors/pdf-export.js');
        if (extOf(f.name) === 'doc') { const d = await (await import('../editors/doc-read.js')).readDoc(await f.arrayBuffer()); if (d) return elementToPdf(cleanHtml(d.html), { width: 794, height: 1123, margin: 96, header: d.page.header, footer: d.page.footer }); }
        if (k === 'word') {
          const mammoth = (await import('mammoth')).default;
          const r = await mammoth.convertToHtml({ arrayBuffer: await f.arrayBuffer() }, { convertImage: mammoth.images.imgElement(img => img.read('base64').then(b => ({ src: `data:${img.contentType};base64,${b}` }))) });
          return elementToPdf(r.value, { width: 794, height: 1123, margin: 96 });
        }
        if (k === 'excel') {
          const XLSX = (await import('xlsx-js-style')).default;
          const { readBook } = await import('../core/sheet-read.js');
          const wb = await readBook(await f.arrayBuffer(), { type: 'array' });
          const html = wb.SheetNames.map((n, i) => `<h3 style="font-family:Arial">${esc(n)}</h3>` + XLSX.utils.sheet_to_html(wb.Sheets[n], { header: '', footer: '' }).replace('<table', '<table border="1" style="border-collapse:collapse;font-size:9pt;font-family:Arial" cellpadding="3"') + (i < wb.SheetNames.length - 1 ? '<hr class="pagebreak">' : '')).join('');
          return elementToPdf(html, { width: 1123, height: 794, margin: 48 });
        }
        if (k === 'ppt') return (await import('../editors/ppt.js')).pptxToPdf(f);
        throw new Error('Choose a .docx, .xlsx or .pptx file');
      });
      name = base + '.pdf';
    } else if (id === 'pdf2txt') {
      const txt = await withLoading('Extracting text…', async () => {
        const doc = await openPdf(new Uint8Array(await f.arrayBuffer()));
        const parts = [];
        for (let i = 1; i <= doc.numPages; i++) {
          const pg = await doc.getPage(i);
          const tc = await pg.getTextContent();
          const line = tc.items.map(it => it.str + (it.hasEOL ? '\n' : ' ')).join('').replace(/ +/g, ' ').replace(/\n /g, '\n').trim();
          parts.push(`--- Page ${i} ---\n${line}`);
        }
        return parts.join('\n\n');
      });
      blob = new Blob([txt], { type: 'text/plain;charset=utf-8' });
      name = base + '.txt';
    } else if (id === 'pdf2csv') {
      const csv = await withLoading('Extracting tables…', async () => {
        const doc = await openPdf(new Uint8Array(await f.arrayBuffer()));
        const rowsAll = [];
        const csvEsc = v => { const st = String(v ?? '').trim(); return /[",\n]/.test(st) ? `"${st.replace(/"/g, '""')}"` : st; };
        for (let i = 1; i <= doc.numPages; i++) {
          const pg = await doc.getPage(i);
          const tc = await pg.getTextContent();
          const byY = new Map();
          for (const it of tc.items) {
            if (!it.str || !it.str.trim()) continue;
            const y = Math.round((it.transform?.[5] ?? 0) / 4) * 4;
            const x = it.transform?.[4] ?? 0;
            if (!byY.has(y)) byY.set(y, []);
            byY.get(y).push({ x, str: it.str.trim() });
          }
          const ys = [...byY.keys()].sort((a, b) => b - a);
          if (i > 1) rowsAll.push([`--- Page ${i} ---`]);
          for (const y of ys) {
            const cols = byY.get(y).sort((a, b) => a.x - b.x).map(c => csvEsc(c.str));
            if (cols.length) rowsAll.push(cols);
          }
        }
        return rowsAll.map(r => r.join(',')).join('\n');
      });
      blob = new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8' });
      name = base + '.csv';
    } else if (id === 'flatten') {
      blob = await withLoading('Flattening PDF…', async () => {
        const src = await loadPdf(f);
        try { src.getForm().flatten(); } catch {}
        return out(src);
      });
      name = base + ' (flattened).pdf';
    } else if (id === 'splitn') {
      const r = await form('Split by N pages', [{ key: 'n', label: 'Pages per PDF file', type: 'number', value: 2, min: 1 }], 'Split');
      if (!r) return;
      const chunk = Math.max(1, Math.floor(+r.n || 1));
      blob = await withLoading('Splitting PDF…', async () => {
        const src = await loadPdf(f), total = src.getPageCount();
        const zip = new JSZip();
        let part = 1;
        for (let i = 0; i < total; i += chunk) {
          const nd = await PDFDocument.create();
          const idx = [];
          for (let j = i; j < Math.min(total, i + chunk); j++) idx.push(j);
          (await nd.copyPages(src, idx)).forEach(pg => nd.addPage(pg));
          zip.file(`${base}-part${part++}.pdf`, await nd.save());
        }
        return zip.generateAsync({ type: 'blob' });
      });
      name = base + '-split.zip'; isZip = true;
    } else if (id === 'protect') {
      const r = await form('Protect PDF', [
        { key: 'pw', label: 'Password to open the PDF', type: 'password', value: '' },
        { key: 'pw2', label: 'Type the password again', type: 'password', value: '' },
        { key: 'print', label: 'Allow printing', type: 'checkbox', value: true },
        { key: 'copy', label: 'Allow copying text', type: 'checkbox', value: false },
      ], 'Protect', 'Remember the password: it cannot be recovered if you forget it.');
      if (!r) return;
      if ((r.pw || '').length < 4) return toast('Use a password of at least 4 characters');
      if (r.pw !== r.pw2) return toast('The two passwords do not match');
      blob = await withLoading('Locking PDF…', async () => {
        const { PDFDocument: SecDoc } = await import('@cantoo/pdf-lib');
        let doc;
        try { doc = await SecDoc.load(new Uint8Array(await f.arrayBuffer()), { updateMetadata: false }); }
        catch { throw new Error('This PDF is already password protected. Unlock it first.'); }
        if (doc.isEncrypted) throw new Error('This PDF is already password protected. Unlock it first.');
        const owner = Array.from(crypto.getRandomValues(new Uint8Array(16)), b => b.toString(16).padStart(2, '0')).join('');
        doc.encrypt({ userPassword: r.pw, ownerPassword: owner, permissions: { printing: r.print ? 'highResolution' : false, copying: !!r.copy, modifying: false, annotating: false, fillingForms: true, contentAccessibility: true, documentAssembly: false } });
        return new Blob([await doc.save({ useObjectStreams: false })], { type: 'application/pdf' });
      });
      name = base + ' (protected).pdf';
    } else if (id === 'unlock') {
      const r = await form('Unlock PDF', [{ key: 'pw', label: 'Current PDF password', type: 'password', value: '' }], 'Unlock');
      if (!r) return;
      blob = await withLoading('Unlocking PDF…', async () => {
        const doc = await openPdf(new Uint8Array(await f.arrayBuffer()), r.pw);
        const nd = await PDFDocument.create();
        for (let i = 1; i <= doc.numPages; i++) {
          const c = await renderPageCanvas(doc, i, 2.0);
          const jpg = await new Promise(res => c.toBlob(b => b.arrayBuffer().then(res), 'image/jpeg', 0.92));
          const img = await nd.embedJpg(jpg);
          const pg = nd.addPage([c.width * 0.5, c.height * 0.5]);
          pg.drawImage(img, { x: 0, y: 0, width: pg.getWidth(), height: pg.getHeight() });
        }
        return out(nd);
      });
      name = base + ' (unlocked).pdf';
    } else if (id === 'meta') {
      const src = await loadPdf(f);
      const r = await form('PDF info', [{ key: 't', label: 'Title', value: src.getTitle() || '' }, { key: 'a', label: 'Author', value: src.getAuthor() || '' }, { key: 's', label: 'Subject', value: src.getSubject() || '' }, { key: 'k', label: 'Keywords (comma separated)', value: (src.getKeywords() || '') }], 'Save');
      if (!r) return;
      src.setTitle(r.t); src.setAuthor(r.a); src.setSubject(r.s); src.setKeywords(r.k.split(',').map(x => x.trim()).filter(Boolean)); src.setModificationDate(new Date());
      blob = await out(src); name = f.name;
    }
    if (!blob) return;
    let recentId = null;
    if (!isZip && extOf(name) === 'pdf') { recentId = newId(); await putBlob(recentId, blob); upsertRecent({ id: recentId, name, kind: 'pdf', size: blob.size, updated: Date.now() }); }
    showResult(blob, name, isZip ? null : (extOf(name) === 'pdf' ? 'pdf' : null), recentId);
  }

  function showResult(blob, name, kind, recentId) {
    result.innerHTML = '';
    const c = h(`<div class="result-card"><div class="rc-check">${checkSvg(58)}</div><div style="font-weight:700;margin-top:6px;word-break:break-word">${esc(name)}</div><div style="color:var(--muted);font-size:13px;margin-top:4px">${fmtSize(blob.size)}</div><div class="row"></div></div>`);
    const row = c.querySelector('.row');
    const btn = (label, ic, fn, kindCls = 'tonal') => { const b = h(`<button class="btn ${kindCls}">${icon(ic, 'sm')} ${label}</button>`); b.onclick = () => fn().catch(e => toast(e.message)); row.appendChild(b); };
    if (kind === 'pdf') btn('Open', 'eye', async () => window.__om.openEditor('pdf', { file: new File([blob], name, { type: 'application/pdf' }), name, id: recentId }), 'primary');
    btn('Save to phone', 'download', async () => { const s = await saveToDevice(blob, name); toast(`Saved to ${s.where}/${s.name}`); });
    btn('Share', 'share-2', () => shareFile(blob, name));
    result.appendChild(c);
    c.scrollIntoView({ behavior: 'smooth' });
  }

  render();
  if (opts.go) actions.querySelector('.primary').click();
  else if (opts.camera) add(true);
  else if (!files.length) add(false);
}
