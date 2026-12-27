// PDF viewer + annotator: lazy rendering, zoom, search, night mode, go-to-page;
// pen / highlighter / text / signature / image annotations saved into the PDF with pdf-lib.
import { PDFDocument, rgb, BlendMode, StandardFonts, PDFName, PDFString, PDFHexString, PDFTextField, PDFCheckBox, PDFDropdown, PDFRadioGroup, PDFOptionList } from 'pdf-lib';
const kindOf = (f) => (f instanceof PDFTextField ? 'PDFTextField' : f instanceof PDFCheckBox ? 'PDFCheckBox' : f instanceof PDFDropdown ? 'PDFDropdown' : f instanceof PDFRadioGroup ? 'PDFRadioGroup' : f instanceof PDFOptionList ? 'PDFOptionList' : 'other');
import SignaturePad from 'signature_pad';
import { createShell, tb, sep } from './shell.js';
import { icon, h, esc, toast, pickColor, prompt, dialog, sheet, withLoading, form, isComposing } from '../core/ui.js';
import { pickFiles, ACCEPT, baseName, blobToDataURL } from '../core/io.js';
import { openPdf, extractText } from '../core/pdfjs.js';
import { pagePicture } from '../core/preview.js';

const hexRgb = (hx) => { const n = parseInt(hx.replace('#', ''), 16); return rgb(((n >> 16) & 255) / 255, ((n >> 8) & 255) / 255, (n & 255) / 255); };

export async function mount(container, ctx, opts) {
  const bytes = new Uint8Array(await opts.file.arrayBuffer());
  const doc = await openPdf(bytes);
  if (!doc) throw new Error('Cancelled');
  const N = doc.numPages; ctx.locked = doc.locked;
  const DRAG = ['rect', 'ellipse', 'line', 'arrow', 'whiteout', 'redact', 'uline', 'strike'];
  let formVals = null; // { fieldName: value } set through Fill form
  let scale = 1, fitScale = 1, night = false, viewH = 0, closed = false;
  let tool = 'hand', color = '#E53935', penW = 2.5, shapeFill = false;
  const ann = Array.from({ length: N }, () => []); // per page annotations in PDF user space
  const undoStack = [];
  const pages = []; // { div, base, over, vp(scale), rendered, pageObj }

  const shell = createShell(container, {
    kind: 'pdf', ctx,
    actions: [`<button class="icon-btn" data-a="search">${icon('search')}</button>`, `<button class="icon-btn" data-a="draw">${icon('pen-line')}</button>`],
    build: async () => ({ blob: await buildPdf(), ext: 'pdf' }),
    exports: [
      { label: 'Convert to Word (text)', icon: 'file-text', run: toWord },
      { label: 'Organize pages (PDF tools)', icon: 'layers', run: async () => { const m = await import('../tools/pdftools.js'); m.runTool('reorder', { files: [new File([await buildPdf()], ctx.name, { type: 'application/pdf' })] }); } },
    ],
    extraMenu: [
      { label: 'Contents & bookmarks', icon: 'list-tree', run: contents },
      { label: 'Bookmark this page', icon: 'bookmark-plus', run: addMark },
      { label: 'Go to page', icon: 'hash', run: goToPage },
      { label: night ? 'Day mode' : 'Night mode', icon: 'moon', run: () => { night = !night; scroll.classList.toggle('night', night); } },
      { label: 'Page thumbnails', icon: 'layout-grid', run: thumbnails },
      { label: 'Fill form', icon: 'clipboard-pen-line', run: fillForm },
      { label: 'Read aloud', icon: 'volume-2', run: readAloud },
      { label: 'Document info', icon: 'info', run: info },
    ],
  });
  const searchHost = h('<div></div>');
  const scroll = h('<div class="pdf-scroll"><div class="pdf-sheets"></div></div>'), sheets = scroll.firstChild;
  const badge = h('<div class="pdf-pagebadge">1 / ' + N + '</div>');
  const wrapRel = h('<div style="position:relative;flex:1;display:flex;flex-direction:column;min-height:0"></div>');
  wrapRel.append(scroll, badge);
  const annBar = h('<div class="ann-tools" style="display:none"></div>');
  const zoomBar = h(`<div class="statusbar zoombar"><span><button class="tbtn" data-z="-">${icon('zoom-out', 'sm')}</button><button class="tbtn" data-z="fit">Fit</button><button class="tbtn" data-z="+">${icon('zoom-in', 'sm')}</button></span><span class="zl"></span></div>`);
  container.append(searchHost, wrapRel, annBar, zoomBar);

  /* ---------- layout & lazy rendering ---------- */
  const firstPage = await doc.getPage(1);
  const baseW = firstPage.getViewport({ scale: 1 }).width;
  function computeFit() { fitScale = Math.max(0.3, (scroll.clientWidth - 16) / baseW); }
  async function build() {
    sheets.innerHTML = ''; pages.length = 0;
    for (let i = 1; i <= N; i++) {
      const p = await doc.getPage(i);
      const div = h(`<div class="pdf-page" data-i="${i - 1}"><span class="pnum">${i}</span></div>`);
      sheets.appendChild(div);
      pages.push({ div, page: p, rendered: 0, base: null, over: null });
    }
    layout();
  }
  const GAP = 12, BETWEEN = 22; // as in the stylesheet
  let tops = []; // where each page starts, so that scrolling never has to ask the page for it
  const quality = () => Math.min(2, window.devicePixelRatio || 1);
  const pageAt = (y) => { let a = 0, b = pages.length - 1; while (a < b) { const m = (a + b + 1) >> 1; if (tops[m] <= y) a = m; else b = m - 1; } return a; };
  function layout() {
    const s = scale * fitScale; let y = GAP;
    pages.forEach((pg, i) => {
      const vp = pg.page.getViewport({ scale: s }), w = vp.width + 'px', ht = vp.height + 'px';
      pg.vp = vp; tops[i] = y; y += vp.height + BETWEEN;
      for (const e of [pg.div, pg.base, pg.over]) if (e) { e.style.width = w; e.style.height = ht; } // the old drawing stays, stretched, until the sharp one is ready
      if (pg.rendered !== s) pg.rendered = 0;
    });
    showZoom(scale);
    observe();
  }
  const showZoom = (z) => { zoomBar.querySelector('.zl').textContent = Math.round(z * 100) + '%'; };
  let io, near = new Set();
  function observe() {
    io?.disconnect(); near = new Set();
    io = new IntersectionObserver((entries) => {
      for (const e of entries) near[e.isIntersecting ? 'add' : 'delete'](+e.target.dataset.i);
      drawSoon();
    }, { root: scroll, rootMargin: '900px 0px' });
    pages.forEach(p => io.observe(p.div));
  }
  // Pages are drawn one at a time, the one being looked at first, and not while pages fly past.
  let drawT = 0, drawing = null, lastY = 0, lastT = 0, speed = 0;
  function drawSoon(ms = 0) { clearTimeout(drawT); drawT = setTimeout(drawNext, ms); }
  async function drawNext() {
    if (drawing || pinch) return;
    if (speed > 3 && performance.now() - lastT < 120) return drawSoon(120);
    const s = scale * fitScale, at = pageAt(scroll.scrollTop + scroll.clientHeight / 2);
    const todo = [...near].filter(i => pages[i].rendered !== s && pages[i].failed !== s).sort((a, b) => Math.abs(a - at) - Math.abs(b - at))[0];
    if (todo == null) return freeFar();
    try { await renderPage(todo); } catch (e) { if (e?.name !== 'RenderingCancelledException') { console.error(e); pages[todo].failed = s; } } finally { drawing = null; }
    if (!closed) drawSoon();
  }
  /** A drawn page takes about 10 MB: long documents keep only the pages around the reader. */
  function freeFar() {
    if (!near.size) return;
    const keep = scale > 1.5 ? 1 : 4, a = Math.min(...near) - keep, b = Math.max(...near) + keep;
    pages.forEach((pg, i) => {
      if (i >= a && i <= b) return;
      for (const c of [pg.base, pg.over]) if (c) { c.width = c.height = 0; c.remove(); }
      pg.base = pg.over = null; pg.rendered = 0;
    });
  }
  async function renderPage(i) {
    const pg = pages[i], s = scale * fitScale, dpr = quality();
    const vp = pg.page.getViewport({ scale: s * dpr });
    const c = document.createElement('canvas'); c.className = 'base';
    c.width = Math.floor(vp.width); c.height = Math.floor(vp.height);
    drawing = pg.page.render({ canvasContext: c.getContext('2d'), viewport: vp });
    await drawing.promise;
    if (s !== scale * fitScale || closed) return; // zoom changed meanwhile
    c.style.width = pg.vp.width + 'px'; c.style.height = pg.vp.height + 'px';
    pg.base?.remove(); pg.base = c; pg.div.prepend(c);
    pg.rendered = s; drawAnn(i);
    if (i === 0 && !ctx.firstPage && !ctx.private && !ctx.locked) ctx.firstPage = pagePicture(c);
  }
  /** The layer for marks and drawing: only on pages that need one. */
  function overlay(i) {
    const pg = pages[i], dpr = quality();
    if (!pg.over) {
      if (!pg.base || (tool === 'hand' && !ann[i].length && sel?.i !== i)) return null;
      pg.over = document.createElement('canvas'); pg.over.className = 'ann'; pg.div.appendChild(pg.over); bindDraw(i);
    }
    const w = Math.floor(pg.vp.width * dpr), ht = Math.floor(pg.vp.height * dpr);
    if (pg.over.width !== w || pg.over.height !== ht) { pg.over.width = w; pg.over.height = ht; pg.over.style.width = pg.vp.width + 'px'; pg.over.style.height = pg.vp.height + 'px'; }
    pg.over.style.pointerEvents = tool === 'hand' ? 'none' : 'auto';
    return pg.over;
  }
  function drawAnn(i) {
    const pg = pages[i]; if (!overlay(i)) return;
    const g = pg.over.getContext('2d'); const dpr = pg.over.width / pg.vp.width;
    g.setTransform(dpr, 0, 0, dpr, 0, 0); g.clearRect(0, 0, pg.vp.width, pg.vp.height);
    const s = scale * fitScale;
    if (sel && sel.i === i) { g.fillStyle = 'rgba(26,115,232,.28)'; for (const r of sel.rects) { const [x1, y1] = pg.vp.convertToViewportPoint(r.x, r.y + r.h), [x2, y2] = pg.vp.convertToViewportPoint(r.x + r.w, r.y); g.fillRect(Math.min(x1, x2), Math.min(y1, y2), Math.abs(x2 - x1), Math.abs(y2 - y1)); } }
    for (const a of ann[i]) {
      if (a.type === 'tm') {
        g.fillStyle = g.strokeStyle = a.color;
        for (const r of a.rects) {
          const [x1, y1] = pg.vp.convertToViewportPoint(r.x, r.y + r.h), [x2, y2] = pg.vp.convertToViewportPoint(r.x + r.w, r.y);
          const L = Math.min(x1, x2), T = Math.min(y1, y2), W = Math.abs(x2 - x1), H = Math.abs(y2 - y1);
          if (a.kind === 'hl') { g.globalAlpha = 0.38; g.globalCompositeOperation = 'multiply'; g.fillRect(L, T, W, H); g.globalCompositeOperation = 'source-over'; g.globalAlpha = 1; }
          else { const yy = a.kind === 'strike' ? T + H * 0.55 : T + H - 0.5; g.lineWidth = Math.max(1, H * 0.08); g.beginPath(); g.moveTo(L, yy); g.lineTo(L + W, yy); g.stroke(); }
        }
      } else if (a.type === 'pen' || a.type === 'hl') {
        g.globalAlpha = a.type === 'hl' ? 0.35 : 1; g.strokeStyle = a.color; g.lineWidth = a.w * s; g.lineCap = a.type === 'hl' ? 'butt' : 'round'; g.lineJoin = 'round';
        g.beginPath(); a.pts.forEach(([x, y], k) => { const [vx, vy] = pg.vp.convertToViewportPoint(x, y); k ? g.lineTo(vx, vy) : g.moveTo(vx, vy); }); g.stroke(); g.globalAlpha = 1;
      } else if (a.type === 'text') {
        const [vx, vy] = pg.vp.convertToViewportPoint(a.x, a.y);
        g.fillStyle = a.color; g.font = `${a.size * s}px Helvetica, Arial, sans-serif`; g.textBaseline = 'alphabetic';
        a.text.split('\n').forEach((ln, k) => g.fillText(ln, vx, vy + k * a.size * 1.2 * s));
      } else if (a.type === 'shape') {
        const [ax, ay] = pg.vp.convertToViewportPoint(a.x1, a.y1), [bx, by] = pg.vp.convertToViewportPoint(a.x2, a.y2);
        const L = Math.min(ax, bx), T = Math.min(ay, by), W = Math.abs(bx - ax), H = Math.abs(by - ay);
        g.strokeStyle = a.color; g.lineWidth = a.w * s; g.lineCap = 'round'; g.lineJoin = 'round';
        if (a.kind === 'whiteout' || a.kind === 'redact') { g.fillStyle = a.kind === 'redact' ? '#000' : '#fff'; g.fillRect(L, T, W, H); if (a.kind === 'whiteout') { g.setLineDash([4, 3]); g.strokeStyle = 'rgba(0,0,0,.25)'; g.lineWidth = 1; g.strokeRect(L, T, W, H); g.setLineDash([]); } }
        else if (a.kind === 'rect') { if (a.fill) { g.globalAlpha = 0.25; g.fillStyle = a.color; g.fillRect(L, T, W, H); g.globalAlpha = 1; } g.strokeRect(L, T, W, H); }
        else if (a.kind === 'ellipse') { g.beginPath(); g.ellipse(L + W / 2, T + H / 2, W / 2, H / 2, 0, 0, Math.PI * 2); if (a.fill) { g.globalAlpha = 0.25; g.fillStyle = a.color; g.fill(); g.globalAlpha = 1; } g.stroke(); }
        else { g.beginPath(); g.moveTo(ax, ay); g.lineTo(bx, by); g.stroke(); if (a.kind === 'arrow') { const an = Math.atan2(by - ay, bx - ax), hl = Math.max(10, a.w * 4) * s; g.beginPath(); g.moveTo(bx, by); g.lineTo(bx - hl * Math.cos(an - 0.45), by - hl * Math.sin(an - 0.45)); g.moveTo(bx, by); g.lineTo(bx - hl * Math.cos(an + 0.45), by - hl * Math.sin(an + 0.45)); g.stroke(); } }
      } else if (a.type === 'note') {
        const [vx, vy] = pg.vp.convertToViewportPoint(a.x, a.y); const z = 22 * Math.min(1.4, Math.max(0.8, s));
        g.fillStyle = '#FFD54F'; g.strokeStyle = '#C79A00'; g.lineWidth = 1.5; g.beginPath(); g.roundRect ? g.roundRect(vx, vy - z, z, z, 4) : g.rect(vx, vy - z, z, z); g.fill(); g.stroke();
        g.strokeStyle = '#8A6D00'; g.lineWidth = 1.5; for (let k = 0; k < 3; k++) { g.beginPath(); g.moveTo(vx + 5, vy - z + 7 + k * 4.5); g.lineTo(vx + z - 5, vy - z + 7 + k * 4.5); g.stroke(); }
      } else if (a.type === 'img') {
        const [x1, y1] = pg.vp.convertToViewportPoint(a.x, a.y + a.h); const [x2, y2] = pg.vp.convertToViewportPoint(a.x + a.w, a.y);
        if (!a._img) { a._img = new Image(); a._img.onload = () => drawAnn(i); a._img.src = a.src; }
        if (a._img.complete) g.drawImage(a._img, Math.min(x1, x2), Math.min(y1, y2), Math.abs(x2 - x1), Math.abs(y2 - y1));
      }
    }
  }

  /* ---------- drawing ---------- */
  function bindDraw(i) {
    const pg = pages[i]; const c = pg.over; let cur = null;
    const pt = (e) => { const r = c.getBoundingClientRect(); return pg.vp.convertToPdfPoint(e.clientX - r.left, e.clientY - r.top); };
    c.addEventListener('pointerdown', async (e) => {
      if (tool === 'hand') return;
      e.preventDefault(); const p = pt(e);
      if (tool === 'hl' || tool === 'uline' || tool === 'strike') pageText(i);
      if (tool === 'sel') { clearSel(); await pageText(i); cur = { type: 'sel', p0: p }; c.setPointerCapture(e.pointerId); return; }
      if (DRAG.includes(tool)) { cur = { type: 'shape', kind: tool, x1: p[0], y1: p[1], x2: p[0], y2: p[1], color: tool === 'uline' || tool === 'strike' ? (color === '#E53935' && tool === 'uline' ? '#1E88E5' : color) : color, w: tool === 'uline' || tool === 'strike' ? 1.5 : penW, fill: shapeFill }; ann[i].push(cur); c.setPointerCapture(e.pointerId); return; }
      if (tool === 'note') {
        const t = await form('Sticky note', [{ key: 't', label: 'Note', type: 'textarea' }], 'Add');
        if (t && t.t.trim()) { pushUndo(); ann[i].push({ type: 'note', x: p[0], y: p[1], text: t.t.trim() }); drawAnn(i); shell.markDirty(); }
        return;
      }
      if (tool === 'stamp') { const src = await stampDialog(); if (src) placeImage(i, src, p); return; }
      if (tool === 'pen' || tool === 'hl') { cur = { type: tool, color: tool === 'hl' && color === '#E53935' ? '#FFEB3B' : color, w: tool === 'hl' ? 14 : penW, pts: [p] }; ann[i].push(cur); c.setPointerCapture(e.pointerId); }
      else if (tool === 'text') {
        const r = await form('Add text', [{ key: 't', label: 'Text', type: 'textarea' }, { key: 's', label: 'Size', type: 'select', value: 14, options: [[10, 'Small'], [14, 'Medium'], [20, 'Large'], [28, 'Extra large']] }], 'Add');
        if (r && r.t.trim()) { pushUndo(); ann[i].push({ type: 'text', x: p[0], y: p[1], text: r.t, size: +r.s, color }); drawAnn(i); shell.markDirty(); }
      } else if (tool === 'erase') {
        const hitIdx = hit(i, p); if (hitIdx >= 0) { pushUndo(); ann[i].splice(hitIdx, 1); drawAnn(i); shell.markDirty(); }
      } else if (tool === 'sign' || tool === 'image') {
        const src = tool === 'sign' ? await signatureDialog() : await pickImage();
        if (src) placeImage(i, src, p);
      }
    });
    c.addEventListener('pointermove', (e) => { if (!cur) return; e.preventDefault(); const p = pt(e);
      if (cur.type === 'sel') { const r = snapCore(i, cur.p0, p); sel = r ? { i, ...r } : null; drawAnn(i); return; }
      if (cur.type === 'shape') { cur.x2 = p[0]; cur.y2 = cur.kind === 'uline' || cur.kind === 'strike' ? cur.y1 : p[1]; drawAnn(i); return; } const l = cur.pts[cur.pts.length - 1]; if (Math.hypot(p[0] - l[0], p[1] - l[1]) > 0.8) { cur.pts.push(p); drawAnn(i); } });
    const end = () => {
      if (cur?.type === 'sel') { cur = null; if (sel) showSelBar(); else toast('No text here — this page may be a scanned image'); return; }
      if (cur?.type === 'shape' && (cur.kind === 'uline' || cur.kind === 'strike') && Math.abs(cur.x2 - cur.x1) >= 4 && snapMarkup(i, cur, [cur.x1, cur.y1], [cur.x2, cur.y2])) { undoStack.push({ page: i, added: cur }); shell.markDirty(); cur = null; drawAnn(i); return; }
      if (cur?.type === 'hl' && cur.pts.length > 1 && snapMarkup(i, cur, cur.pts[0], cur.pts[cur.pts.length - 1])) { undoStack.push({ page: i, added: cur }); shell.markDirty(); cur = null; drawAnn(i); return; }
      if (cur?.type === 'shape') { const tiny = Math.hypot(cur.x2 - cur.x1, cur.y2 - cur.y1) < 4; if (tiny) ann[i].splice(ann[i].indexOf(cur), 1); else { if (cur.kind === 'strike') { cur.y1 += 3.5; cur.y2 += 3.5; } else if (cur.kind === 'uline') { cur.y1 -= 2; cur.y2 -= 2; } undoStack.push({ page: i, added: cur }); shell.markDirty(); } cur = null; drawAnn(i); return; }
      if (cur) { if (cur.pts.length === 1) cur.pts.push([cur.pts[0][0] + 0.5, cur.pts[0][1]]); undoStack.push({ page: i, added: cur }); cur = null; drawAnn(i); shell.markDirty(); } };
    c.addEventListener('pointerup', end); c.addEventListener('pointercancel', end);
  }
  function pushUndo() { undoStack.push({ snapshot: ann.map(a => a.slice()) }); }
  function undo() {
    const u = undoStack.pop(); if (!u) return toast('Nothing to undo');
    if (u.snapshot) u.snapshot.forEach((a, i) => { ann[i] = a; }); else { const a = ann[u.page]; const k = a.indexOf(u.added); if (k >= 0) a.splice(k, 1); }
    pages.forEach((_, i) => drawAnn(i)); shell.markDirty();
  }
  // ---- text-aware markup: highlight / underline / strike snap to the text lines they cover ----
  async function pageText(i) {
    const pg = pages[i]; if (pg.text) return pg.text;
    try {
      const items = (await pg.page.getTextContent()).items;
      pg.text = items.filter(it => it.str && it.str.trim() && Math.abs(it.transform[1]) < 0.01 && Math.abs(it.transform[2]) < 0.01 && it.width > 0).map(it => {
        const hh = Math.abs(it.transform[3]) || it.height || 10;
        return { x: it.transform[4], base: it.transform[5], w: it.width, h: hh, str: it.str };
      });
    } catch { pg.text = []; }
    return pg.text;
  }
  function snapMarkup(i, a, p0, p1) {
    const r = snapCore(i, p0, p1); if (!r) return false;
    const kind = a.type === 'hl' ? 'hl' : a.kind, color = a.color;
    for (const key of Object.keys(a)) delete a[key];
    Object.assign(a, { type: 'tm', kind, color, rects: r.rects });
    return true;
  }
  function snapCore(i, p0, p1) {
    const items = pages[i].text; if (!items || !items.length) return null;
    // group items into lines (same baseline)
    const lines = [];
    for (const it of [...items].sort((A, B) => B.base - A.base || A.x - B.x)) {
      const ln = lines.find(l => Math.abs(l.base - it.base) < Math.min(l.h, it.h) * 0.45);
      if (ln) { ln.items.push(it); ln.h = Math.max(ln.h, it.h); } else lines.push({ base: it.base, h: it.h, items: [it] });
    }
    const lineAt = (pt) => lines.find(l => pt[1] >= l.base - l.h * 0.35 && pt[1] <= l.base + l.h * 1.05);
    let A = lineAt(p0), B = lineAt(p1);
    if (!A && !B) return null; A = A || B; B = B || A;
    let ia = lines.indexOf(A), ib = lines.indexOf(B), xa = p0[0], xb = p1[0];
    if (ia > ib || (ia === ib && xa > xb)) { [ia, ib] = [ib, ia]; [xa, xb] = [xb, xa]; }
    // snap an x to the nearest character edge inside an item
    const mctx = document.createElement('canvas').getContext('2d'); mctx.font = '20px Helvetica, Arial, sans-serif';
    const snapX = (l, x, end) => {
      for (const it of l.items) if (x >= it.x - 2 && x <= it.x + it.w + 2) {
        const st = it.str, sc = it.w / Math.max(1, mctx.measureText(st).width), at = (k) => it.x + mctx.measureText(st.slice(0, k)).width * sc;
        let k = 0; while (k < st.length && at(k + 1) <= x) k++;
        if (end) { while (k < st.length && st[k] !== ' ') k++; } else { while (k > 0 && st[k - 1] !== ' ') k--; }
        return at(k);
      }
      return x;
    };
    const rects = [], out = [];
    for (let k = ia; k <= ib; k++) {
      const l = lines[k], L0 = Math.min(...l.items.map(t => t.x)), R0 = Math.max(...l.items.map(t => t.x + t.w));
      let L = k === ia ? Math.max(L0, snapX(l, xa, false)) : L0, R = k === ib ? Math.min(R0, snapX(l, xb, true)) : R0;
      if (R - L < 1) continue;
      rects.push({ x: L, y: l.base - l.h * 0.22, w: R - L, h: l.h * 1.18 });
      let txt = '';
      for (const it of [...l.items].sort((P, Q) => P.x - Q.x)) {
        const st = it.str, sc = it.w / Math.max(1, mctx.measureText(st).width);
        for (let c = 0; c < st.length; c++) { const mid = it.x + (mctx.measureText(st.slice(0, c)).width + mctx.measureText(st[c]).width / 2) * sc; if (mid >= L && mid <= R) txt += st[c]; }
        if (txt && !txt.endsWith(' ')) txt += ' ';
      }
      out.push(txt.trim());
    }
    if (!rects.length) return null;
    return { rects, text: out.join('\n') };
  }
  let sel = null, selBar = null;
  function clearSel() { const j = sel?.i; sel = null; selBar?.remove(); selBar = null; if (j != null) drawAnn(j); }
  function showSelBar() {
    selBar?.remove();
    const pg = pages[sel.i], r0 = sel.rects[0], [vx, vy] = pg.vp.convertToViewportPoint(r0.x, r0.y + r0.h);
    selBar = h(`<div class="sel-bar"><button data-k="copy">${icon('copy', 'sm')} Copy</button><button data-k="hl">${icon('highlighter', 'sm')}</button><button data-k="uline">${icon('underline', 'sm')}</button><button data-k="strike">${icon('strikethrough', 'sm')}</button><button data-k="x">${icon('x', 'sm')}</button></div>`);
    selBar.style.left = Math.max(4, Math.min(vx, pg.vp.width - 230)) + 'px'; selBar.style.top = Math.max(4, vy - 50) + 'px';
    selBar.onpointerdown = (e) => e.stopPropagation();
    selBar.onclick = async (e) => {
      const k = e.target.closest('button')?.dataset.k; if (!k) return;
      if (k === 'copy') { try { await navigator.clipboard.writeText(sel.text); toast('Text copied'); } catch { prompt('Copy text', sel.text); } }
      else if (k !== 'x') { const col = k === 'hl' ? (color === '#E53935' ? '#FFEB3B' : color) : k === 'uline' && color === '#E53935' ? '#1E88E5' : color; const a = { type: 'tm', kind: k, color: col, rects: sel.rects.map(r => ({ ...r })) }; ann[sel.i].push(a); undoStack.push({ page: sel.i, added: a }); shell.markDirty(); }
      clearSel();
    };
    pg.div.appendChild(selBar);
  }
  function hit(i, [x, y]) {
    for (let k = ann[i].length - 1; k >= 0; k--) {
      const a = ann[i][k];
      if (a.type === 'tm' && a.rects.some(r => x >= r.x - 4 && x <= r.x + r.w + 4 && y >= r.y - 4 && y <= r.y + r.h + 4)) return k;
      if (a.pts && a.pts.some(([px, py]) => Math.hypot(px - x, py - y) < 10)) return k;
      if (a.type === 'text') { const lines = a.text.split('\n'); const w = Math.max(...lines.map(l => l.length)) * a.size * 0.55; if (x >= a.x - 4 && x <= a.x + w && y <= a.y + a.size && y >= a.y - a.size * 1.2 * lines.length) return k; }
      if (a.type === 'img' && x >= a.x && x <= a.x + a.w && y >= a.y && y <= a.y + a.h) return k;
      if (a.type === 'shape' && x >= Math.min(a.x1, a.x2) - 8 && x <= Math.max(a.x1, a.x2) + 8 && y >= Math.min(a.y1, a.y2) - 8 && y <= Math.max(a.y1, a.y2) + 8) return k;
      if (a.type === 'note' && x >= a.x - 4 && x <= a.x + 26 && y <= a.y + 4 && y >= a.y - 26) return k;
    }
    return -1;
  }
  async function pickImage() { const [f] = await pickFiles(ACCEPT.image); return f ? blobToDataURL(f) : null; }
  function signatureDialog() {
    const saved = localStorage.getItem('om_signature');
    return new Promise(async (resolve) => {
      if (saved) {
        const r = await sheet('Signature', [{ label: 'Use saved signature', value: 'saved', icon: 'signature' }, { label: 'Draw a new signature', value: 'new', icon: 'pen-line' }]);
        if (r === 'saved') return resolve(saved); if (!r) return resolve(null);
      }
      const body = h(`<div><canvas class="sigpad"></canvas><div style="display:flex;gap:8px;margin-top:10px;align-items:center"><span style="font-size:13px;color:var(--muted)">Ink:</span>${['#000000', '#1A237E', '#0D47A1'].map(c => `<button class="swatch" data-c="${c}" style="width:28px;background:${c}"></button>`).join('')}<label style="margin-left:auto;font-size:13px;display:flex;gap:6px;align-items:center"><input type="checkbox" checked class="keep"> Remember</label></div></div>`);
      let pad;
      const r = await dialog({
        title: 'Draw your signature', body, buttons: [{ label: 'Clear', value: 'clear' }, { label: 'Cancel', value: null }, { label: 'Use', value: 'use', kind: 'primary' }],
        onOpen: (el) => {
          const cv = el.querySelector('canvas'); const ratio = Math.max(window.devicePixelRatio || 1, 1);
          cv.width = cv.offsetWidth * ratio; cv.height = cv.offsetHeight * ratio; cv.getContext('2d').scale(ratio, ratio);
          pad = new SignaturePad(cv, { penColor: '#000', minWidth: 1, maxWidth: 3 });
          el.querySelectorAll('[data-c]').forEach(b => b.onclick = () => { pad.penColor = b.dataset.c; });
          const clearBtn = [...el.querySelectorAll('.dialog-actions .btn')][0];
          clearBtn.onclick = (e) => { e.stopPropagation(); pad.clear(); };
        },
        collect: (el, v) => v,
      });
      if (r !== 'use' || !pad || pad.isEmpty()) return resolve(null);
      // trim whitespace
      const cv = pad.canvas; const g = cv.getContext('2d'); const d = g.getImageData(0, 0, cv.width, cv.height).data;
      let x1 = cv.width, y1 = cv.height, x2 = 0, y2 = 0;
      for (let y = 0; y < cv.height; y++) for (let x = 0; x < cv.width; x++) if (d[(y * cv.width + x) * 4 + 3] > 10) { if (x < x1) x1 = x; if (x > x2) x2 = x; if (y < y1) y1 = y; if (y > y2) y2 = y; }
      const out = document.createElement('canvas'); out.width = x2 - x1 + 10; out.height = y2 - y1 + 10;
      out.getContext('2d').drawImage(cv, x1 - 5, y1 - 5, out.width, out.height, 0, 0, out.width, out.height);
      const url = out.toDataURL('image/png');
      if (body.querySelector('.keep').checked) localStorage.setItem('om_signature', url);
      resolve(url);
    });
  }
  function placeImage(i, src, p) {
    const pg = pages[i]; const img = new Image();
    img.onload = () => {
      const s = scale * fitScale;
      let w = Math.min(180, img.width) * s, hh = w * img.height / img.width;
      const [vx, vy] = pg.vp.convertToViewportPoint(p[0], p[1]);
      const pl = h(`<div class="placer"><img src="${src}"><div class="handle"></div><button class="ok">✓ Place</button></div>`);
      Object.assign(pl.style, { left: vx - w / 2 + 'px', top: vy - hh / 2 + 'px', width: w + 'px', height: hh + 'px' });
      pg.div.appendChild(pl);
      let d = null;
      pl.addEventListener('pointerdown', (e) => { if (e.target.classList.contains('ok')) return; e.preventDefault(); e.stopPropagation(); d = { x: e.clientX, y: e.clientY, l: pl.offsetLeft, t: pl.offsetTop, w: pl.offsetWidth, h: pl.offsetHeight, rs: e.target.classList.contains('handle') }; pl.setPointerCapture(e.pointerId); });
      pl.addEventListener('pointermove', (e) => { if (!d) return; const dx = e.clientX - d.x, dy = e.clientY - d.y; if (d.rs) { const nw = Math.max(30, d.w + dx); pl.style.width = nw + 'px'; pl.style.height = nw * d.h / d.w + 'px'; } else { pl.style.left = d.l + dx + 'px'; pl.style.top = d.t + dy + 'px'; } });
      pl.addEventListener('pointerup', () => { d = null; });
      pl.querySelector('.ok').onclick = (e) => {
        e.stopPropagation();
        const [ax, ay] = pg.vp.convertToPdfPoint(pl.offsetLeft, pl.offsetTop + pl.offsetHeight);
        const [bx, by] = pg.vp.convertToPdfPoint(pl.offsetLeft + pl.offsetWidth, pl.offsetTop);
        pushUndo(); ann[i].push({ type: 'img', src, x: Math.min(ax, bx), y: Math.min(ay, by), w: Math.abs(bx - ax), h: Math.abs(by - ay) });
        pl.remove(); drawAnn(i); shell.markDirty(); setTool('hand');
      };
    };
    img.src = src;
  }

  // In scroll mode a tap on a sticky note shows it.
  scroll.addEventListener('click', (e) => {
    if (tool !== 'hand') return; const div = e.target.closest('.pdf-page'); if (!div) return;
    const i = +div.dataset.i, pg = pages[i]; if (!pg?.vp) return; const r = div.getBoundingClientRect();
    const [x, y] = pg.vp.convertToPdfPoint(e.clientX - r.left, e.clientY - r.top);
    const n = ann[i].find(a => a.type === 'note' && x >= a.x - 4 && x <= a.x + 26 && y <= a.y + 4 && y >= a.y - 26);
    if (n) dialog({ title: 'Note', body: `<p style="white-space:pre-wrap">${esc(n.text)}</p>`, buttons: [{ label: 'Delete', value: 'del' }, { label: 'Close', value: null, kind: 'primary' }] }).then(v => { if (v === 'del') { pushUndo(); ann[i].splice(ann[i].indexOf(n), 1); drawAnn(i); shell.markDirty(); } });
  });
  function stampCanvas(text, col) {
    const c = document.createElement('canvas'); const g = c.getContext('2d'); const f = '700 64px Arial, "Noto Sans Devanagari", sans-serif'; g.font = f;
    const sub = new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' });
    const w = Math.max(g.measureText(text).width, 300) + 60; c.width = w; c.height = 150;
    g.strokeStyle = col; g.fillStyle = col; g.lineWidth = 7; g.beginPath(); g.roundRect ? g.roundRect(6, 6, w - 12, 138, 18) : g.rect(6, 6, w - 12, 138); g.stroke();
    g.font = f; g.textAlign = 'center'; g.textBaseline = 'middle'; g.fillText(text, w / 2, 62); g.font = '600 28px Arial'; g.fillText(sub, w / 2, 116);
    return c.toDataURL('image/png');
  }
  async function stampDialog() {
    const S = [['APPROVED', '#2E7D32'], ['REJECTED', '#C62828'], ['REVIEWED', '#1565C0'], ['RECEIVED', '#6A1B9A'], ['PAID', '#2E7D32'], ['DRAFT', '#616161'], ['CONFIDENTIAL', '#C62828'], ['FINAL', '#1565C0'], ['VOID', '#C62828'], ['COPY', '#616161']];
    const v = await sheet('Stamp', S.map(([t, c]) => ({ label: t, value: t, html: `<span style="border:2px solid ${c};color:${c};border-radius:6px;padding:1px 8px;font-weight:800;letter-spacing:1px">${t}</span>` })).concat(['-', { icon: 'check', label: '✓ Tick mark', value: '✓' }, { icon: 'x', label: '✗ Cross mark', value: '✗' }, { icon: 'calendar', label: "Today's date", value: '_d' }, { icon: 'pencil', label: 'Custom stamp…', value: '_c' }]));
    if (!v) return null;
    if (v === '✓' || v === '✗' || v === '_d') { const c = document.createElement('canvas'); const t = v === '_d' ? new Date().toLocaleDateString('en-GB') : v; const g = c.getContext('2d'); g.font = `${v === '_d' ? 48 : 96}px Arial`; c.width = g.measureText(t).width + 10; c.height = v === '_d' ? 64 : 110; g.font = `${v === '_d' ? 48 : 96}px Arial`; g.fillStyle = v === '✗' ? '#C62828' : v === '✓' ? '#2E7D32' : color; g.textBaseline = 'middle'; g.fillText(t, 5, c.height / 2); return c.toDataURL('image/png'); }
    if (v === '_c') { const t = await prompt('Stamp text', '', { placeholder: 'e.g. VERIFIED' }); if (!t || !t.trim()) return null; return stampCanvas(t.trim().toUpperCase().slice(0, 24), color); }
    return stampCanvas(v, S.find(s => s[0] === v)[1]);
  }
  async function thumbnails() {
    const grid = h('<div style="display:grid;grid-template-columns:repeat(3,1fr);gap:10px;max-height:60vh;overflow:auto;padding:2px"></div>');
    const run = dialog({ title: `Pages (${N})`, body: grid, buttons: [{ label: 'Close', value: null }], onOpen: (el, fin) => {
      for (let i = 0; i < N; i++) {
        const cell = h(`<button style="border:1px solid var(--border);border-radius:8px;background:#fff;padding:4px;display:flex;flex-direction:column;align-items:center;gap:4px"><canvas style="width:100%;height:auto"></canvas><span style="font-size:12px;color:#444">${i + 1}</span></button>`);
        cell.onclick = () => { fin(null); scroll.scrollTop = tops[i] - 8; };
        grid.appendChild(cell);
        (async () => { const p = pages[i].page; const vp = p.getViewport({ scale: 110 / p.getViewport({ scale: 1 }).width }); const cv = cell.querySelector('canvas'); cv.width = vp.width; cv.height = vp.height; await p.render({ canvasContext: cv.getContext('2d'), viewport: vp }).promise; cv.getContext('2d'); })().catch(() => {});
      }
    } });
    return run;
  }
  async function fillForm() {
    let pdf; try { pdf = await PDFDocument.load(bytes, { ignoreEncryption: true }); } catch { return toast('This PDF cannot be modified'); }
    let fields = []; try { fields = pdf.getForm().getFields(); } catch { fields = []; }
    const usable = fields.map(f => ({ f, name: f.getName(), kind: kindOf(f) })).filter(o => /PDFTextField|PDFCheckBox|PDFDropdown|PDFRadioGroup|PDFOptionList/.test(o.kind));
    if (!usable.length) { toast('No fillable fields — use the Text tool to type on the page'); shell.bar.querySelector('[data-a=draw]').click(); setTool('text'); return; }
    const cur = formVals || {};
    const spec = usable.slice(0, 60).map(({ f, name, kind }) => {
      const label = name.replace(/[._]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 50);
      if (kind === 'PDFCheckBox') return { key: name, label, type: 'checkbox', value: cur[name] ?? f.isChecked() };
      if (kind === 'PDFDropdown' || kind === 'PDFOptionList') { const opts = f.getOptions(); return { key: name, label, type: 'select', value: cur[name] ?? (f.getSelected()[0] || ''), options: [['', '—'], ...opts.map(o => [o, o])] }; }
      if (kind === 'PDFRadioGroup') { const opts = f.getOptions(); return { key: name, label, type: 'select', value: cur[name] ?? (f.getSelected() || ''), options: [['', '—'], ...opts.map(o => [o, o])] }; }
      return { key: name, label, value: cur[name] ?? (f.getText() || ''), type: f.isMultiline?.() ? 'textarea' : 'text' };
    });
    const o = await form(`Fill form (${usable.length} fields)`, spec, 'Save values');
    if (!o) return; formVals = o; shell.markDirty(); toast('Form values will be saved into the PDF');
  }
  let speaking = false;
  async function readAloud() {
    const ss = window.speechSynthesis; if (!ss) return toast('Read aloud is not supported on this device');
    if (speaking) { ss.cancel(); speaking = false; return toast('Stopped'); }
    const start = pageAt(scroll.scrollTop + scroll.clientHeight / 3);
    const paras = await withLoading('Reading text…', () => extractText(doc));
    const text = paras.slice(start).map(lines => lines.map(l => l.text).join(' ')).join(' ').trim();
    if (!text) return toast('No text found (scanned PDF)');
    const lang = /[\u0900-\u097F]/.test(text) ? 'hi-IN' : 'en-IN';
    speaking = true; (text.match(/[^.!?।]+[.!?।]*/g) || [text]).slice(0, 400).forEach((c, k, arr) => { const u = new SpeechSynthesisUtterance(c); u.lang = lang; if (k === arr.length - 1) u.onend = () => { speaking = false; }; ss.speak(u); });
    toast(`Reading from page ${start + 1} — choose Read aloud again to stop`);
  }

  /* ---------- toolbar ---------- */
  function setTool(t) {
    tool = t; clearSel();
    if (t === 'sel') toast('Drag over text to select it');
    pages.forEach((p, i) => { if (p.base) drawAnn(i); p.div.classList.toggle('drawing', t !== 'hand'); });
    scroll.style.touchAction = t === 'hand' ? '' : 'none';
    annBar.querySelectorAll('[data-t]').forEach(b => b.classList.toggle('on', b.dataset.t === t));
    if (t === 'sign') toast('Tap where the signature should go');
    if (t === 'text') toast('Tap on the page to add text');
    if (t === 'image') toast('Tap where the picture should go');
    if (t === 'note') toast('Tap on the page to add a sticky note');
    if (t === 'stamp') toast('Tap where the stamp should go');
    if (t === 'whiteout') toast('Drag over text to cover it with white');
    if (t === 'redact') toast('Drag over text to black it out — it is removed permanently when saved');
    if (['rect', 'ellipse', 'line', 'arrow', 'uline', 'strike'].includes(t)) toast('Drag on the page to draw');
  }
  function buildAnnBar() {
    annBar.innerHTML = '';
    const T = (t, ic, label) => { const b = tb(annBar, { icon: ic, label, onClick: () => setTool(t) }); b.dataset.t = t; };
    T('hand', 'hand', 'Scroll'); T('sel', 'text-cursor', 'Select'); T('pen', 'pen-line', 'Pen'); T('hl', 'highlighter', 'Highlight'); T('uline', 'underline', 'Underline'); T('strike', 'strikethrough', 'Strike'); T('text', 'type', 'Text'); T('note', 'sticky-note', 'Note');
    T('sign', 'signature', 'Sign'); T('stamp', 'stamp', 'Stamp'); T('image', 'image', 'Image');
    sep(annBar);
    T('rect', 'square', 'Box'); T('ellipse', 'circle', 'Circle'); T('line', 'minus', 'Line'); T('arrow', 'move-up-right', 'Arrow'); T('whiteout', 'rectangle-horizontal', 'Whiteout'); T('redact', 'square-x', 'Redact'); T('erase', 'eraser', 'Erase');
    sep(annBar);
    const cb = tb(annBar, { html: `<span style="width:20px;height:20px;border-radius:50%;background:${color};border:2px solid var(--border)"></span>`, onClick: async () => { const c = await pickColor('Color', false); if (c) { color = c; buildAnnBar(); setTool(tool); } } });
    tb(annBar, { label: penW < 2 ? 'Thin' : penW < 4 ? 'Medium' : 'Thick', icon: 'brush', onClick: () => { penW = penW < 2 ? 2.5 : penW < 4 ? 5 : 1.2; buildAnnBar(); setTool(tool); } });
    tb(annBar, { icon: shapeFill ? 'paint-bucket' : 'square-dashed', label: shapeFill ? 'Filled' : 'Outline', onClick: () => { shapeFill = !shapeFill; buildAnnBar(); setTool(tool); } });
    tb(annBar, { icon: 'undo-2', label: 'Undo', onClick: undo });
    tb(annBar, { icon: 'check', label: 'Done', onClick: () => { setTool('hand'); annBar.style.display = 'none'; zoomBar.style.display = ''; } });
  }
  shell.bar.querySelector('[data-a=draw]').onclick = () => {
    const showing = annBar.style.display !== 'none';
    annBar.style.display = showing ? 'none' : ''; zoomBar.style.display = showing ? '' : 'none';
    if (!showing) { buildAnnBar(); setTool('pen'); } else setTool('hand');
  };
  /* ---------- zoom ---------- */
  const clampZoom = (z) => Math.max(0.4, Math.min(4, z));
  /** The place in the document under a point of the view, as page and fraction of that page. */
  function spotAt(x, y) {
    const top = scroll.scrollTop + y, i = pageAt(top), vp = pages[i].vp, left = Math.max(0, (scroll.clientWidth - vp.width) / 2);
    return { i, fx: (scroll.scrollLeft + x - left) / vp.width, fy: (top - tops[i]) / vp.height };
  }
  /** Lay out at a new zoom and bring that place back under the point. */
  function commitZoom(z, spot, x, y) {
    sheets.style.transition = sheets.style.transform = sheets.style.willChange = '';
    scale = z; layout();
    const vp = pages[spot.i].vp, left = Math.max(0, (scroll.clientWidth - vp.width) / 2);
    scroll.scrollTop = tops[spot.i] + spot.fy * vp.height - y; scroll.scrollLeft = left + spot.fx * vp.width - x;
  }
  function stretch(k, x, y, dx = 0, dy = 0) {
    sheets.style.transform = `translate(${dx}px,${dy}px) scale(${k})`;
    sheets.style.transformOrigin = `${x}px ${y}px`;
  }
  let pinch = null, zoomEnd = null;
  function zoomTo(z, x = scroll.clientWidth / 2, y = scroll.clientHeight / 2) {
    zoomEnd?.(); z = clampZoom(z); if (Math.abs(z - scale) < 0.001) return;
    const spot = spotAt(x, y);
    if (matchMedia('(prefers-reduced-motion: reduce)').matches) return commitZoom(z, spot, x, y);
    showZoom(z); stretch(1, scroll.scrollLeft + x, scroll.scrollTop + y - GAP); void sheets.offsetWidth;
    sheets.style.transition = 'transform .2s cubic-bezier(.2,0,0,1)';
    // zooming out ends centred, so the origin only has to be right for the vertical direction
    stretch(z / scale, scroll.scrollLeft + x, scroll.scrollTop + y - GAP);
    const t = setTimeout(() => zoomEnd?.(), 210);
    zoomEnd = () => { zoomEnd = null; clearTimeout(t); if (!closed) commitZoom(z, spot, x, y); };
  }
  zoomBar.querySelectorAll('[data-z]').forEach(b => b.onclick = () => { zoomEnd?.(); const z = b.dataset.z; zoomTo(z === 'fit' ? 1 : scale * (z === '+' ? 1.25 : 0.8)); });
  // pinch: the pages follow the fingers and are drawn sharp again when the fingers lift
  const fingers = (e) => { const [a, b] = e.touches, r = scroll.getBoundingClientRect(); return { d: Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY) || 1, x: (a.clientX + b.clientX) / 2 - r.left, y: (a.clientY + b.clientY) / 2 - r.top }; };
  const onPinch = (e) => {
    if (!pinch || e.touches.length !== 2) return;
    if (e.cancelable) e.preventDefault();
    const f = fingers(e); pinch.x = f.x; pinch.y = f.y; pinch.z = clampZoom(pinch.s * f.d / pinch.d);
    pinch.raf ||= requestAnimationFrame(() => {
      if (!pinch) return; pinch.raf = 0;
      stretch(pinch.z / pinch.s, pinch.ox, pinch.oy - GAP, scroll.scrollLeft + pinch.x - pinch.ox, scroll.scrollTop + pinch.y - pinch.oy);
      showZoom(pinch.z);
    });
  };
  function endPinch() {
    if (!pinch) return; const q = pinch; pinch = null; cancelAnimationFrame(q.raf); scroll.removeEventListener('touchmove', onPinch);
    if (q.z) commitZoom(q.z, q.spot, q.x, q.y); else sheets.style.willChange = '';
    drawSoon();
  }
  let tapAt = null;
  scroll.addEventListener('touchstart', (e) => {
    if (e.touches.length !== 2 || tool !== 'hand') { if (e.touches.length > 2) endPinch(); return; }
    zoomEnd?.(); tapAt = null; const f = fingers(e);
    pinch = { ...f, s: scale, spot: spotAt(f.x, f.y), ox: scroll.scrollLeft + f.x, oy: scroll.scrollTop + f.y };
    sheets.style.willChange = 'transform';
    scroll.addEventListener('touchmove', onPinch, { passive: false });
  }, { passive: true });
  scroll.addEventListener('touchcancel', endPinch);
  scroll.addEventListener('touchend', endPinch);
  // two quick taps: closer, and back
  scroll.addEventListener('click', (e) => {
    if (tool !== 'hand' || !e.target.closest('.pdf-page')) return;
    const now = performance.now(), was = tapAt; tapAt = { t: now, x: e.clientX, y: e.clientY };
    if (!was || now - was.t > 300 || Math.hypot(e.clientX - was.x, e.clientY - was.y) > 30) return;
    tapAt = null; const r = scroll.getBoundingClientRect(); zoomTo(scale > 1.05 ? 1 : 2, e.clientX - r.left, e.clientY - r.top);
  });
  scroll.addEventListener('scroll', () => {
    const y = scroll.scrollTop, now = performance.now(); speed = Math.abs(y - lastY) / Math.max(1, now - lastT); lastY = y; lastT = now;
    const n = pageAt(y + viewH / 3) + 1;
    if (n !== curPage) { curPage = n; badge.textContent = `${n} / ${N}`; clearTimeout(saveT); saveT = setTimeout(() => saveState({ page: n }), 600); }
    if (!badge._t) badge.classList.remove('off'); else clearTimeout(badge._t);
    badge._t = setTimeout(() => { badge._t = 0; badge.classList.add('off'); }, 1500);
  }, { passive: true });

  /* ---------- search ---------- */
  let textCache = null;
  shell.bar.querySelector('[data-a=search]').onclick = () => {
    if (searchHost.firstChild) { searchHost.innerHTML = ''; clearHits(); return; }
    const bar = h(`<div class="find-bar"><input placeholder="Search in PDF"><span class="cnt" style="font-size:12px;color:var(--muted);min-width:50px"></span><button class="icon-btn" data-a="p">${icon('chevron-up')}</button><button class="icon-btn" data-a="n">${icon('chevron-down')}</button><button class="icon-btn" data-a="x">${icon('x')}</button></div>`);
    searchHost.appendChild(bar);
    const inp = bar.querySelector('input'); let results = [], k = -1;
    const go = (j) => { if (!results.length) return; k = (j + results.length) % results.length; const r = results[k]; bar.querySelector('.cnt').textContent = `${k + 1}/${results.length}`; showHit(r); };
    inp.onkeydown = async (e) => {
      if (e.key !== 'Enter' || isComposing(e)) return;
      const q = inp.value.trim().toLowerCase(); if (!q) return;
      if (!textCache) textCache = await withLoading('Indexing text…', async () => { const out = []; for (let i = 1; i <= N; i++) { const p = await doc.getPage(i); out.push((await p.getTextContent()).items); } return out; });
      results = [];
      textCache.forEach((items, pi) => items.forEach(it => { if (it.str && it.str.toLowerCase().includes(q)) results.push({ pi, it, q }); }));
      bar.querySelector('.cnt').textContent = results.length ? '' : 'No results'; go(0);
    };
    bar.querySelector('[data-a=n]').onclick = () => go(k + 1);
    bar.querySelector('[data-a=p]').onclick = () => go(k - 1);
    bar.querySelector('[data-a=x]').onclick = () => { searchHost.innerHTML = ''; clearHits(); };
    inp.focus();
  };
  function clearHits() { scroll.querySelectorAll('.hit').forEach(n => n.remove()); }
  function showHit({ pi, it, q }) {
    clearHits(); const pg = pages[pi];
    const t = it.transform; const hgt = Math.abs(t[3]) || 10;
    const idx = it.str.toLowerCase().indexOf(q); const per = it.width / Math.max(1, it.str.length);
    const x0 = t[4] + per * idx, x1 = x0 + per * q.length;
    const [ax, ay] = pg.vp.convertToViewportPoint(x0, t[5] + hgt); const [bx, by] = pg.vp.convertToViewportPoint(x1, t[5] - hgt * 0.2);
    const d = h('<div class="hit"></div>'); Object.assign(d.style, { left: Math.min(ax, bx) / pg.vp.width * 100 + '%', top: Math.min(ay, by) / pg.vp.height * 100 + '%', width: Math.abs(bx - ax) / pg.vp.width * 100 + '%', height: Math.abs(by - ay) / pg.vp.height * 100 + '%' });
    pg.div.appendChild(d);
    scroll.scrollTop = tops[pi] + Math.min(ay, by) - scroll.clientHeight / 3;
  }

  /* ---------- reading position, bookmarks, outline ---------- */
  let curPage = 1, saveT = 0;
  const SKEY = 'om_pdf_state_v1', fkey = (ctx.name || 'doc') + '|' + N;
  const allState = () => { try { return JSON.parse(localStorage.getItem(SKEY)) || {}; } catch { return {}; } };
  const myState = () => allState()[fkey] || { page: 1, marks: [] };
  function saveState(patch) {
    const all = allState(); all[fkey] = { ...myState(), ...patch, t: Date.now() };
    const keys = Object.keys(all); if (keys.length > 150) keys.sort((a, b) => (all[a].t || 0) - (all[b].t || 0)).slice(0, keys.length - 150).forEach(k => delete all[k]);
    try { localStorage.setItem(SKEY, JSON.stringify(all)); } catch {}
  }
  const jump = (i) => { i = Math.max(0, Math.min(N - 1, i)); scroll.scrollTop = tops[i] - 8; };
  async function addMark() {
    const st = myState(), marks = st.marks || [];
    if (marks.some(m => m.p === curPage)) return toast(`Page ${curPage} is already bookmarked`);
    const label = await prompt('Bookmark this page', `Page ${curPage}`, { label: 'Name', okLabel: 'Save' });
    if (label == null) return;
    marks.push({ p: curPage, label: label.trim() || `Page ${curPage}` }); marks.sort((a, b) => a.p - b.p);
    saveState({ marks }); toast(`Bookmarked page ${curPage}`);
  }
  async function outlineItems() {
    const out = [];
    const walk = async (items, depth) => {
      for (const it of items || []) {
        let pi = null;
        try { const dest = typeof it.dest === 'string' ? await doc.getDestination(it.dest) : it.dest; if (dest && dest[0]) pi = typeof dest[0] === 'number' ? dest[0] : await doc.getPageIndex(dest[0]); } catch {}
        out.push({ title: it.title || '(untitled)', depth, pi });
        if (out.length < 400) await walk(it.items, depth + 1);
      }
    };
    try { await walk(await doc.getOutline(), 0); } catch {}
    return out;
  }
  async function contents() {
    const ol = await outlineItems(), marks = myState().marks || [];
    const body = h(`<div class="pdf-toc">
      <div class="toc-h">Bookmarks</div>
      ${marks.length ? marks.map((m, k) => `<div class="toc-row"><button class="toc-go" data-p="${m.p - 1}">${icon('bookmark', 'sm')}<span>${esc(m.label)}</span><small>p. ${m.p}</small></button><button class="icon-btn" data-del="${k}">${icon('x', 'sm')}</button></div>`).join('') : `<p class="toc-empty">No bookmarks yet.</p>`}
      <button class="btn tonal block" data-add style="margin:6px 0 4px">${icon('bookmark-plus', 'sm')} Bookmark page ${curPage}</button>
      <div class="toc-h">Contents</div>
      ${ol.length ? ol.map(o => `<button class="toc-go${o.pi == null ? ' dis' : ''}" data-p="${o.pi ?? ''}" style="padding-left:${8 + Math.min(o.depth, 5) * 16}px"><span>${esc(o.title)}</span>${o.pi != null ? `<small>${o.pi + 1}</small>` : ''}</button>`).join('') : `<p class="toc-empty">This PDF has no table of contents.</p>`}
    </div>`);
    const r = await dialog({ title: 'Contents & bookmarks', body, buttons: [{ label: 'Close', value: null, kind: 'primary' }],
      onOpen: (el, fin) => {
        el.querySelectorAll('.toc-go').forEach(b => b.onclick = () => { if (b.dataset.p !== '') fin('p:' + b.dataset.p); });
        el.querySelectorAll('[data-del]').forEach(b => b.onclick = () => fin('d:' + b.dataset.del));
        el.querySelector('[data-add]').onclick = () => fin('add');
      } });
    if (!r) return;
    if (r.startsWith('p:')) jump(+r.slice(2));
    else if (r.startsWith('d:')) { const m = myState().marks || []; m.splice(+r.slice(2), 1); saveState({ marks: m }); toast('Bookmark removed'); contents(); }
    else if (r === 'add') { await addMark(); contents(); }
  }
  async function goToPage() {
    const n = await prompt('Go to page', '', { type: 'number', label: `1 – ${N}` });
    const i = Math.max(1, Math.min(N, +n || 1)) - 1; scroll.scrollTop = tops[i] - 8;
  }
  async function info() {
    const m = await doc.getMetadata().catch(() => ({ info: {} }));
    const I = m.info || {};
    dialog({ title: 'Document info', body: `<table style="width:100%;line-height:1.9;font-size:14px">${[['Pages', N], ['Title', I.Title], ['Author', I.Author], ['Subject', I.Subject], ['Creator', I.Creator], ['Producer', I.Producer], ['PDF version', I.PDFFormatVersion], ['File size', (opts.file.size / 1024).toFixed(0) + ' KB']].filter(r => r[1]).map(([k, v]) => `<tr><td style="color:var(--muted)">${k}</td><td align=right>${esc(v)}</td></tr>`).join('')}</table>` });
  }
  async function toWord() {
    const paras = await withLoading('Extracting text…', () => extractText(doc));
    const html = paras.map((lines, i) => lines.map(l => `<p>${esc(l.text)}</p>`).join('') + (i < paras.length - 1 ? '<hr class="pagebreak">' : '')).join('');
    if (!html.replace(/<[^>]+>/g, '').trim()) return toast('No text found. This PDF may be scanned images.');
    ctx.openEditor('word', { template: { html: () => html }, name: baseName(ctx.name) + '.docx' });
  }

  /* ---------- save ---------- */
  async function buildPdf() {
    if (!ann.some(a => a.length) && !formVals) return new Blob([bytes], { type: 'application/pdf' });
    let pdf;
    try { pdf = await PDFDocument.load(bytes, { ignoreEncryption: true }); }
    catch (e) { throw new Error('This PDF cannot be modified (it may be encrypted).'); }
    const font = await pdf.embedFont(StandardFonts.Helvetica);
    if (formVals) {
      try {
        const fm = pdf.getForm();
        for (const [name, v] of Object.entries(formVals)) {
          const f = fm.getFieldMaybe ? fm.getFieldMaybe(name) : fm.getField(name); if (!f) continue; const k = kindOf(f);
          try { if (k === 'PDFCheckBox') (v ? f.check() : f.uncheck()); else if (k === 'PDFTextField') f.setText(String(v)); else if (v && (k === 'PDFDropdown' || k === 'PDFOptionList' || k === 'PDFRadioGroup')) f.select(String(v)); } catch { /* bad value */ }
        }
        try { fm.updateFieldAppearances(font); } catch { /* non-Latin text keeps the viewer's appearance */ }
      } catch (e) { console.warn('form', e); }
    }
    let pp = pdf.getPages();
    // Redaction: pages with redact boxes are rebuilt as images so the hidden text is really gone.
    for (let i = 0; i < N; i++) {
      const boxes = ann[i].filter(a => a.type === 'shape' && a.kind === 'redact'); if (!boxes.length) continue;
      const pg = await doc.getPage(i + 1); const vp = pg.getViewport({ scale: 2.5 });
      const cv = document.createElement('canvas'); cv.width = Math.floor(vp.width); cv.height = Math.floor(vp.height); const g = cv.getContext('2d');
      await pg.render({ canvasContext: g, viewport: vp }).promise; g.fillStyle = '#000';
      for (const b of boxes) { const [ax, ay] = vp.convertToViewportPoint(b.x1, b.y1), [bx, by] = vp.convertToViewportPoint(b.x2, b.y2); g.fillRect(Math.min(ax, bx), Math.min(ay, by), Math.abs(bx - ax), Math.abs(by - ay)); }
      const jpg = await pdf.embedJpg(cv.toDataURL('image/jpeg', 0.9)); const old = pp[i]; const { width, height } = old.getSize(); const view = pg.getViewport({ scale: 1 });
      const np = pdf.insertPage(i, [view.width, view.height]); np.drawImage(jpg, { x: 0, y: 0, width: view.width, height: view.height }); pdf.removePage(i + 1); pp = pdf.getPages();
      void width; void height;
    }
    for (let i = 0; i < N; i++) {
      const page = pp[i];
      for (const a of ann[i]) {
        if (a.type === 'tm') {
          const col = hexRgb(a.color);
          for (const r of a.rects) {
            if (a.kind === 'hl') page.drawRectangle({ x: r.x, y: r.y, width: r.w, height: r.h, color: col, opacity: 0.38, blendMode: BlendMode.Multiply });
            else { const yy = a.kind === 'strike' ? r.y + r.h * 0.45 : r.y + 0.5; page.drawLine({ start: { x: r.x, y: yy }, end: { x: r.x + r.w, y: yy }, thickness: Math.max(0.8, r.h * 0.08), color: col }); }
          }
        } else if (a.type === 'pen' || a.type === 'hl') {
          for (let k = 1; k < a.pts.length; k++) page.drawLine({ start: { x: a.pts[k - 1][0], y: a.pts[k - 1][1] }, end: { x: a.pts[k][0], y: a.pts[k][1] }, thickness: a.w, color: hexRgb(a.color), opacity: a.type === 'hl' ? 0.35 : 1, lineCap: a.type === 'hl' ? 0 : 1 });
        } else if (a.type === 'text') {
          const lines = a.text.split('\n');
          const ascii = lines.every(l => /^[\x20-\x7E -ÿ]*$/.test(l));
          if (ascii) lines.forEach((l, k) => page.drawText(l, { x: a.x, y: a.y - k * a.size * 1.2, size: a.size, font, color: hexRgb(a.color) }));
          else { // non-Latin text (Hindi, Marathi…): rasterize
            const c = document.createElement('canvas'); const sc = 4; const g = c.getContext('2d'); g.font = `${a.size * sc}px sans-serif`;
            const w = Math.max(...lines.map(l => g.measureText(l).width)) + 4; c.width = w; c.height = lines.length * a.size * 1.2 * sc + a.size * sc * 0.4;
            g.font = `${a.size * sc}px sans-serif`; g.fillStyle = a.color; lines.forEach((l, k) => g.fillText(l, 0, (k + 1) * a.size * 1.2 * sc - a.size * sc * 0.2));
            const png = await pdf.embedPng(c.toDataURL('image/png'));
            page.drawImage(png, { x: a.x, y: a.y - (lines.length - 1) * a.size * 1.2 - a.size * 0.4, width: w / sc, height: c.height / sc });
          }
        } else if (a.type === 'shape') {
          if (a.kind === 'redact') continue;
          const L = Math.min(a.x1, a.x2), B = Math.min(a.y1, a.y2), W = Math.abs(a.x2 - a.x1), H = Math.abs(a.y2 - a.y1), col = hexRgb(a.color);
          if (a.kind === 'whiteout') page.drawRectangle({ x: L, y: B, width: W, height: H, color: rgb(1, 1, 1) });
          else if (a.kind === 'rect') page.drawRectangle({ x: L, y: B, width: W, height: H, borderColor: col, borderWidth: a.w, ...(a.fill ? { color: col, opacity: 0.25, borderOpacity: 1 } : {}) });
          else if (a.kind === 'ellipse') page.drawEllipse({ x: L + W / 2, y: B + H / 2, xScale: W / 2, yScale: H / 2, borderColor: col, borderWidth: a.w, ...(a.fill ? { color: col, opacity: 0.25, borderOpacity: 1 } : {}) });
          else {
            page.drawLine({ start: { x: a.x1, y: a.y1 }, end: { x: a.x2, y: a.y2 }, thickness: a.w, color: col, lineCap: 1 });
            if (a.kind === 'arrow') { const an = Math.atan2(a.y2 - a.y1, a.x2 - a.x1), hl = Math.max(10, a.w * 4); for (const d of [-0.45, 0.45]) page.drawLine({ start: { x: a.x2, y: a.y2 }, end: { x: a.x2 - hl * Math.cos(an + d), y: a.y2 - hl * Math.sin(an + d) }, thickness: a.w, color: col, lineCap: 1 }); }
          }
        } else if (a.type === 'note') {
          // a real PDF comment (sticky note) that other readers show too
          const annot = pdf.context.obj({ Type: 'Annot', Subtype: 'Text', Rect: [a.x, a.y - 22, a.x + 22, a.y], Contents: PDFHexString.fromText(a.text), Name: 'Comment', C: [1, 0.84, 0.31], T: PDFHexString.fromText('OfficeMate'), M: PDFString.fromDate(new Date()), F: 4 });
          const ref = pdf.context.register(annot); const ex = page.node.lookup(PDFName.of('Annots'));
          if (ex && ex.push) ex.push(ref); else page.node.set(PDFName.of('Annots'), pdf.context.obj([ref]));
        } else if (a.type === 'img') {
          const isPng = a.src.startsWith('data:image/png');
          let src = a.src;
          if (!isPng && !a.src.startsWith('data:image/jp')) { const im = await new Promise(r => { const x = new Image(); x.onload = () => r(x); x.src = a.src; }); const c = document.createElement('canvas'); c.width = im.width; c.height = im.height; c.getContext('2d').drawImage(im, 0, 0); src = c.toDataURL('image/png'); }
          const emb = src.startsWith('data:image/png') ? await pdf.embedPng(src) : await pdf.embedJpg(src);
          page.drawImage(emb, { x: a.x, y: a.y, width: a.w, height: a.h });
        }
      }
    }
    pdf.setModificationDate(new Date()); pdf.setProducer('OfficeMate');
    return new Blob([await pdf.save()], { type: 'application/pdf' });
  }

  computeFit(); await build();
  const ro = new ResizeObserver(() => { viewH = scroll.clientHeight; const old = fitScale; computeFit(); if (Math.abs(old - fitScale) > 0.01) layout(); }); ro.observe(scroll);
  if (!opts.id) ctx.keep();
  shell.setDirty(false); shell.status(`${N} page${N > 1 ? 's' : ''}`);
  { const last = myState().page; if (last > 1 && last <= N && opts.mode !== 'sign') { requestAnimationFrame(() => jump(last - 1)); toast(`Continued from page ${last}`, 5000, { label: 'Start over', run: () => jump(0) }); } }
  if (opts.mode === 'sign') { shell.bar.querySelector('[data-a=draw]').click(); setTool('sign'); }

  return {
    save: (...a) => shell.save(...a), isDirty: shell.isDirty,
    onBack: () => { if (searchHost.firstChild) { searchHost.innerHTML = ''; clearHits(); return true; } if (annBar.style.display !== 'none') { annBar.style.display = 'none'; zoomBar.style.display = ''; setTool('hand'); return true; } return false; },
    destroy() { closed = true; clearTimeout(drawT); drawing?.cancel(); shell.destroy(); io?.disconnect(); ro.disconnect(); doc.destroy(); },
  };
}
