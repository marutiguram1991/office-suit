// Photo / image editor: crop, rotate, flip, adjustments, filters, draw, text, resize; saves JPG/PNG/PDF.
// Layers: `base` (the photo, gets adjustments + filter) and `ink` (drawings + text, drawn on top unfiltered).
import { icon, h, esc, toast, pickColor, prompt, dialog, withLoading } from '../core/ui.js';
import { createShell, tb, sep } from './shell.js';
import { baseName, extOf } from '../core/io.js';

const MAX = 3000; // longest side kept in memory (phone photos are larger; this keeps editing smooth)

const FILTERS = [
  ['none', 'Original', {}],
  ['vivid', 'Vivid', { sat: 40, con: 15 }],
  ['bw', 'B & W', { gray: 100, con: 10 }],
  ['sepia', 'Sepia', { sepia: 80 }],
  ['warm', 'Warm', { warm: 35, sat: 10 }],
  ['cool', 'Cool', { warm: -35, sat: 5 }],
  ['fade', 'Fade', { con: -25, bri: 10, sat: -20 }],
  ['drama', 'Drama', { con: 45, sat: -10, vig: 50 }],
  ['vintage', 'Vintage', { sepia: 35, con: -10, warm: 20, vig: 35 }],
  ['noir', 'Noir', { gray: 100, con: 50, vig: 40 }],
];
const ADJ = [
  ['bri', 'Brightness', 'sun', -100, 100],
  ['con', 'Contrast', 'contrast', -100, 100],
  ['sat', 'Saturation', 'droplet', -100, 100],
  ['warm', 'Warmth', 'thermometer', -100, 100],
  ['vig', 'Vignette', 'circle-dot', 0, 100],
  ['blur', 'Blur', 'droplets', 0, 20],
];
const CROPS = [['free', 'Free', null], ['orig', 'Original', 'orig'], ['1:1', '1:1', 1], ['4:3', '4:3', 4 / 3], ['3:4', '3:4', 3 / 4], ['16:9', '16:9', 16 / 9], ['9:16', '9:16', 9 / 16], ['pass', 'Passport', 35 / 45]];

const newCanvas = (w, hgt) => { const c = document.createElement('canvas'); c.width = Math.max(1, Math.round(w)); c.height = Math.max(1, Math.round(hgt)); return c; };
const blobOf = (c, type = 'image/png', q) => new Promise((res, rej) => c.toBlob(b => (b ? res(b) : rej(new Error('Could not create image'))), type, q));

async function loadImage(file) {
  let src;
  try { src = await createImageBitmap(file, { imageOrientation: 'from-image' }); }
  catch {
    src = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = () => rej(new Error('This image could not be opened')); i.src = URL.createObjectURL(file); });
  }
  const w0 = src.width || src.naturalWidth, h0 = src.height || src.naturalHeight;
  const k = Math.min(1, MAX / Math.max(w0, h0));
  const c = newCanvas(w0 * k, h0 * k);
  const g = c.getContext('2d'); g.imageSmoothingQuality = 'high'; g.drawImage(src, 0, 0, c.width, c.height);
  src.close?.();
  return { canvas: c, scaled: k < 1, w0, h0 };
}

export async function mount(container, ctx, opts) {
  if (!opts.file) throw new Error('No image selected');
  const loaded = await loadImage(opts.file);
  let base = loaded.canvas;
  let ink = newCanvas(base.width, base.height);
  const srcExt = extOf(opts.file.name);
  let outType = srcExt === 'png' || srcExt === 'webp' ? 'png' : 'jpg';
  let quality = 0.92;
  if (!/\.(jpe?g|png)$/i.test(ctx.name)) ctx.setName(baseName(ctx.name || 'Photo') + '.' + outType);

  let filter = 'none';
  let adj = { bri: 0, con: 0, sat: 0, warm: 0, vig: 0, blur: 0 };
  let mode = 'view';
  let curAdj = 'bri';
  let pen = { tool: 'pen', color: '#E5383B', size: 6 };
  let textStyle = { color: '#FFFFFF', size: 7, bold: true, box: false, outline: true };
  let crop = null, cropAspect = null;
  let activeText = null;

  /* ---------- undo / redo ---------- */
  const undoStack = [], redoStack = [];
  const paramsState = () => ({ filter, adj: { ...adj } });
  // Snapshot synchronously (canvas copy), encode to PNG in the background: the caller can change the
  // layers right after this returns without racing a slow toBlob.
  const snap = (c) => { const k = newCanvas(c.width, c.height); k.getContext('2d').drawImage(c, 0, 0); return blobOf(k); };
  const rasterState = () => ({ filter, adj: { ...adj }, base: snap(base), ink: snap(ink) });
  let restoring = false;
  async function restore(s) {
    filter = s.filter; adj = { ...s.adj };
    if (s.base) {
      const [bb, ib] = await Promise.all([s.base, s.ink]);
      const [b, i] = await Promise.all([createImageBitmap(bb), createImageBitmap(ib)]);
      base = newCanvas(b.width, b.height); base.getContext('2d').drawImage(b, 0, 0);
      ink = newCanvas(i.width, i.height); ink.getContext('2d').drawImage(i, 0, 0);
    }
    layout(); show(); shell.markDirty();
  }
  function pushUndo(raster) { undoStack.push(raster ? rasterState() : paramsState()); if (undoStack.length > 12) undoStack.shift(); redoStack.length = 0; }
  async function undo() {
    if (!undoStack.length) return toast('Nothing to undo');
    if (restoring) return; restoring = true;
    try { if (activeText) commitText(); const s = undoStack.pop(); redoStack.push(s.base ? rasterState() : paramsState()); await restore(s); } finally { restoring = false; }
  }
  async function redo() {
    if (!redoStack.length) return;
    if (restoring) return; restoring = true;
    try { const s = redoStack.pop(); undoStack.push(s.base ? rasterState() : paramsState()); await restore(s); } finally { restoring = false; }
  }

  /* ---------- rendering ---------- */
  const eff = () => { const p = FILTERS.find(f => f[0] === filter)[2]; const e = { bri: 0, con: 0, sat: 0, warm: 0, vig: 0, blur: 0, gray: 0, sepia: 0 }; for (const k in e) e[k] = (p[k] || 0) + (adj[k] || 0); return e; };
  function paint(g, W, H, { withInk = true } = {}) {
    const e = eff();
    g.save(); g.clearRect(0, 0, W, H);
    g.filter = `brightness(${Math.max(0, 1 + e.bri / 100)}) contrast(${Math.max(0, 1 + e.con / 100)}) saturate(${Math.max(0, 1 + e.sat / 100)}) grayscale(${Math.min(1, e.gray / 100)}) sepia(${Math.min(1, e.sepia / 100)})${e.blur ? ` blur(${(e.blur * W / 1000).toFixed(2)}px)` : ''}`;
    g.imageSmoothingQuality = 'high';
    g.drawImage(base, 0, 0, W, H);
    g.filter = 'none';
    if (e.warm) {
      g.globalCompositeOperation = 'soft-light';
      g.fillStyle = e.warm > 0 ? `rgba(255,150,40,${Math.min(1, e.warm / 100) * 0.65})` : `rgba(40,130,255,${Math.min(1, -e.warm / 100) * 0.65})`;
      g.fillRect(0, 0, W, H);
      g.globalCompositeOperation = 'source-over';
    }
    if (e.vig > 0) {
      const r = Math.hypot(W, H) / 2;
      const gr = g.createRadialGradient(W / 2, H / 2, r * 0.35, W / 2, H / 2, r);
      gr.addColorStop(0, 'rgba(0,0,0,0)'); gr.addColorStop(1, `rgba(0,0,0,${Math.min(1, e.vig / 100) * 0.85})`);
      g.fillStyle = gr; g.fillRect(0, 0, W, H);
    }
    if (withInk) g.drawImage(ink, 0, 0, W, H);
    g.restore();
  }

  /* ---------- layout ---------- */
  const stageEl = h(`<div class="img-stage"><div class="img-wrap"><canvas class="img-view"></canvas><canvas class="img-live"></canvas><div class="img-over"></div></div></div>`);
  const wrap = stageEl.querySelector('.img-wrap'), view = stageEl.querySelector('.img-view'), live = stageEl.querySelector('.img-live'), over = stageEl.querySelector('.img-over');
  const info = h('<div class="statusbar"><span class="dim"></span><span class="hintx"></span></div>');
  let disp = { w: 1, h: 1, k: 1 };
  function layout() {
    const aw = Math.max(50, stageEl.clientWidth - 24), ah = Math.max(50, stageEl.clientHeight - 24);
    const k = Math.min(aw / base.width, ah / base.height, 4);
    disp = { w: Math.round(base.width * k), h: Math.round(base.height * k), k };
    const dpr = Math.min(window.devicePixelRatio || 1, 2.5);
    wrap.style.width = disp.w + 'px'; wrap.style.height = disp.h + 'px';
    for (const c of [view, live]) { c.width = Math.round(disp.w * dpr); c.height = Math.round(disp.h * dpr); c.style.width = disp.w + 'px'; c.style.height = disp.h + 'px'; }
    info.querySelector('.dim').textContent = `${base.width} × ${base.height} px`;
    draw();
    if (mode === 'crop') drawCrop();
    if (activeText) placeText();
  }
  let raf = 0;
  function draw() { cancelAnimationFrame(raf); raf = requestAnimationFrame(() => paint(view.getContext('2d'), view.width, view.height)); }
  const ro = new ResizeObserver(() => layout());

  /* ---------- geometry ops (apply to both layers) ---------- */
  async function transform(fn) {
    pushUndo(true);
    const nb = fn(base), ni = fn(ink);
    base = nb; ink = ni;
    crop = null; layout(); shell.markDirty();
  }
  const rotate = (deg) => transform((src) => {
    const c = deg % 180 ? newCanvas(src.height, src.width) : newCanvas(src.width, src.height);
    const g = c.getContext('2d'); g.translate(c.width / 2, c.height / 2); g.rotate(deg * Math.PI / 180); g.drawImage(src, -src.width / 2, -src.height / 2); g.setTransform(1, 0, 0, 1, 0, 0); return c;
  });
  const flip = (hor) => transform((src) => {
    const c = newCanvas(src.width, src.height), g = c.getContext('2d');
    if (hor) { g.translate(c.width, 0); g.scale(-1, 1); } else { g.translate(0, c.height); g.scale(1, -1); }
    g.drawImage(src, 0, 0); g.setTransform(1, 0, 0, 1, 0, 0); return c;
  });
  const resizeTo = (w, hgt) => transform((src) => { const c = newCanvas(w, hgt), g = c.getContext('2d'); g.imageSmoothingQuality = 'high'; g.drawImage(src, 0, 0, c.width, c.height); return c; });

  /* ---------- crop ---------- */
  function startCrop() {
    if (!crop) { crop = { x: 0, y: 0, w: base.width, h: base.height }; if (cropAspect) setAspect(cropAspect); }
    drawCrop();
  }
  function setAspect(a) {
    cropAspect = a;
    if (!a) { drawCrop(); return; }
    const r = a === 'orig' ? loaded.w0 / loaded.h0 : a;
    const W = base.width, H = base.height;
    let w = W, hh = W / r; if (hh > H) { hh = H; w = H * r; }
    crop = { x: (W - w) / 2, y: (H - hh) / 2, w, h: hh };
    drawCrop();
  }
  function clampCrop(c) {
    const W = base.width, H = base.height;
    c.w = Math.min(c.w, W); c.h = Math.min(c.h, H);
    c.x = Math.min(Math.max(0, c.x), W - c.w); c.y = Math.min(Math.max(0, c.y), H - c.h);
    return c;
  }
  function drawCrop() {
    if (mode !== 'crop' || !crop) return;
    const k = disp.k;
    let box = over.querySelector('.crop-box');
    if (!box) {
      over.innerHTML = `<div class="crop-box"><i class="g1"></i><i class="g2"></i><i class="g3"></i><i class="g4"></i>
        ${['nw', 'ne', 'sw', 'se', 'n', 's', 'e', 'w'].map(d => `<b class="hd ${d}" data-d="${d}"></b>`).join('')}</div>`;
      box = over.querySelector('.crop-box');
    }
    Object.assign(box.style, { left: crop.x * k + 'px', top: crop.y * k + 'px', width: crop.w * k + 'px', height: crop.h * k + 'px' });
    info.querySelector('.hintx').textContent = `Crop ${Math.round(crop.w)} × ${Math.round(crop.h)}`;
  }
  let cdrag = null;
  over.addEventListener('pointerdown', (e) => {
    if (mode !== 'crop' || !crop) return;
    const d = e.target.dataset.d || (e.target.closest('.crop-box') ? 'move' : null);
    if (!d) return;
    e.preventDefault(); over.setPointerCapture(e.pointerId);
    cdrag = { d, x: e.clientX, y: e.clientY, c: { ...crop } };
  });
  over.addEventListener('pointermove', (e) => {
    if (!cdrag) return;
    const k = disp.k, dx = (e.clientX - cdrag.x) / k, dy = (e.clientY - cdrag.y) / k, o = cdrag.c, W = base.width, H = base.height, MIN = 20;
    let { x, y, w, h: hh } = o;
    if (cdrag.d === 'move') { crop = clampCrop({ x: o.x + dx, y: o.y + dy, w, h: hh }); drawCrop(); return; }
    const d = cdrag.d;
    if (d.includes('w')) { x = Math.min(o.x + o.w - MIN, Math.max(0, o.x + dx)); w = o.x + o.w - x; }
    if (d.includes('e')) { w = Math.max(MIN, Math.min(W - o.x, o.w + dx)); }
    if (d.includes('n')) { y = Math.min(o.y + o.h - MIN, Math.max(0, o.y + dy)); hh = o.y + o.h - y; }
    if (d.includes('s')) { hh = Math.max(MIN, Math.min(H - o.y, o.h + dy)); }
    if (cropAspect) {
      const r = cropAspect === 'orig' ? loaded.w0 / loaded.h0 : cropAspect;
      if (d === 'n' || d === 's') w = hh * r; else hh = w / r;
      if (x + w > W) { w = W - x; hh = w / r; }
      if (y + hh > H) { hh = H - y; w = hh * r; }
      if (d.includes('n')) y = o.y + o.h - hh;
      if (d.includes('w')) x = o.x + o.w - w;
    }
    crop = clampCrop({ x, y, w, h: hh }); drawCrop();
  });
  const endC = () => { cdrag = null; };
  over.addEventListener('pointerup', endC); over.addEventListener('pointercancel', endC);
  async function applyCrop() {
    if (!crop) return;
    const c = { ...crop };
    if (Math.round(c.w) >= base.width && Math.round(c.h) >= base.height) { toast('Drag the corners to choose an area first'); return; }
    await transform((src) => { const n = newCanvas(c.w, c.h); n.getContext('2d').drawImage(src, c.x, c.y, c.w, c.h, 0, 0, n.width, n.height); return n; });
    toast('Cropped');
    startCrop();
  }

  /* ---------- draw ---------- */
  let stroke = null;
  const toImg = (e) => { const r = live.getBoundingClientRect(); return { x: (e.clientX - r.left) / r.width * base.width, y: (e.clientY - r.top) / r.height * base.height }; };
  function strokeStyle(g, scale) {
    g.lineCap = 'round'; g.lineJoin = 'round';
    g.lineWidth = pen.size * (pen.tool === 'hl' ? 3 : pen.tool === 'eraser' ? 3 : 1) * scale;
    g.strokeStyle = pen.tool === 'eraser' ? 'rgba(255,255,255,.85)' : pen.color;
    g.globalAlpha = pen.tool === 'hl' ? 0.38 : 1;
  }
  function tracePath(g, pts, s) {
    g.beginPath(); g.moveTo(pts[0].x * s, pts[0].y * s);
    if (pts.length === 1) g.lineTo(pts[0].x * s + 0.01, pts[0].y * s);
    for (let i = 1; i < pts.length - 1; i++) { const mx = (pts[i].x + pts[i + 1].x) / 2, my = (pts[i].y + pts[i + 1].y) / 2; g.quadraticCurveTo(pts[i].x * s, pts[i].y * s, mx * s, my * s); }
    if (pts.length > 1) g.lineTo(pts[pts.length - 1].x * s, pts[pts.length - 1].y * s);
  }
  live.addEventListener('pointerdown', (e) => {
    if (mode !== 'draw') return;
    e.preventDefault(); live.setPointerCapture(e.pointerId);
    stroke = { pts: [toImg(e)], id: e.pointerId };
    renderLive();
  });
  live.addEventListener('pointermove', (e) => {
    if (!stroke || e.pointerId !== stroke.id) return;
    const evs = e.getCoalescedEvents ? e.getCoalescedEvents() : [e];
    for (const ev of evs) stroke.pts.push(toImg(ev));
    renderLive();
  });
  function renderLive() {
    const g = live.getContext('2d'); g.clearRect(0, 0, live.width, live.height);
    if (!stroke) return;
    const s = live.width / base.width; // image px → live canvas px
    g.save(); strokeStyle(g, (1 / disp.k) * s); if (pen.tool === 'eraser') g.setLineDash([6, 6]); tracePath(g, stroke.pts, s); g.stroke(); g.restore();
  }
  async function endStroke(e) {
    if (!stroke || (e && e.pointerId !== stroke.id)) return;
    const st = stroke; stroke = null;
    pushUndo(true);
    const g = ink.getContext('2d'); g.save();
    strokeStyle(g, 1 / disp.k);
    if (pen.tool === 'eraser') { g.globalCompositeOperation = 'destination-out'; g.strokeStyle = '#000'; g.globalAlpha = 1; }
    tracePath(g, st.pts, 1); g.stroke(); g.restore();
    renderLive(); draw(); shell.markDirty();
  }
  live.addEventListener('pointerup', endStroke); live.addEventListener('pointercancel', endStroke);

  /* ---------- text ---------- */
  const fontPx = () => base.width * textStyle.size / 100;
  const fontCss = (px) => `${textStyle.bold ? 700 : 500} ${px}px system-ui, 'Noto Sans Devanagari', 'Noto Sans', sans-serif`;
  async function addText() {
    const t = await prompt('Add text', '', { placeholder: 'Type here (any language)' });
    if (!t || !t.trim()) return;
    if (activeText) await commitText();
    activeText = { text: t, x: base.width / 2, y: base.height / 2 };
    placeText();
  }
  function placeText() {
    if (!activeText) { over.innerHTML = ''; return; }
    const k = disp.k, px = fontPx() * k;
    const lines = activeText.text.split('\n').map(esc).join('<br>');
    over.innerHTML = `<div class="txt-item" style="left:${activeText.x * k}px;top:${activeText.y * k}px;font:${fontCss(px)};color:${textStyle.color};${textStyle.box ? `background:${textStyle.color === '#FFFFFF' ? 'rgba(0,0,0,.6)' : 'rgba(255,255,255,.85)'};` : ''}${textStyle.outline && !textStyle.box ? `text-shadow:0 0 ${Math.max(1, px / 12)}px #000,0 0 ${Math.max(1, px / 12)}px #000;` : ''}">${lines}</div>
      <div class="txt-tip">Drag to move · tap ✓ Apply text when done</div>`;
  }
  let tdrag = null;
  over.addEventListener('pointerdown', (e) => {
    if (mode !== 'text' || !activeText) return;
    const el = e.target.closest('.txt-item');
    if (!el) { const p = toImg(e); activeText.x = p.x; activeText.y = p.y; placeText(); return; }
    e.preventDefault(); over.setPointerCapture(e.pointerId);
    tdrag = { x: e.clientX, y: e.clientY, o: { x: activeText.x, y: activeText.y }, moved: false };
  });
  over.addEventListener('pointermove', (e) => {
    if (!tdrag) return;
    const dx = (e.clientX - tdrag.x) / disp.k, dy = (e.clientY - tdrag.y) / disp.k;
    if (Math.hypot(dx * disp.k, dy * disp.k) > 4) tdrag.moved = true;
    activeText.x = Math.min(base.width, Math.max(0, tdrag.o.x + dx)); activeText.y = Math.min(base.height, Math.max(0, tdrag.o.y + dy));
    const el = over.querySelector('.txt-item'); el.style.left = activeText.x * disp.k + 'px'; el.style.top = activeText.y * disp.k + 'px';
  });
  over.addEventListener('pointerup', async () => {
    if (!tdrag) return; const moved = tdrag.moved; tdrag = null;
    if (!moved) { const t = await prompt('Edit text', activeText.text); if (t != null && t.trim()) { activeText.text = t; placeText(); } }
  });
  async function commitText() {
    if (!activeText) return;
    pushUndo(true);
    const g = ink.getContext('2d'), px = fontPx(), lines = activeText.text.split('\n'), lh = px * 1.25;
    g.save(); g.font = fontCss(px); g.textAlign = 'center'; g.textBaseline = 'middle';
    const wmax = Math.max(...lines.map(l => g.measureText(l).width)), top = activeText.y - lh * lines.length / 2;
    if (textStyle.box) {
      const pad = px * 0.35; g.fillStyle = textStyle.color === '#FFFFFF' ? 'rgba(0,0,0,.6)' : 'rgba(255,255,255,.85)';
      g.beginPath(); g.roundRect ? g.roundRect(activeText.x - wmax / 2 - pad, top - pad / 2, wmax + pad * 2, lh * lines.length + pad, px * 0.25) : g.rect(activeText.x - wmax / 2 - pad, top - pad / 2, wmax + pad * 2, lh * lines.length + pad); g.fill();
    }
    lines.forEach((l, i) => {
      const y = top + lh * (i + 0.5);
      if (textStyle.outline && !textStyle.box) { g.lineJoin = 'round'; g.lineWidth = Math.max(2, px / 8); g.strokeStyle = 'rgba(0,0,0,.85)'; g.strokeText(l, activeText.x, y); }
      g.fillStyle = textStyle.color; g.fillText(l, activeText.x, y);
    });
    g.restore();
    activeText = null; over.innerHTML = ''; draw(); shell.markDirty();
  }

  /* ---------- auto enhance ---------- */
  async function autoEnhance() {
    const s = newCanvas(64, 64 * base.height / base.width); const g = s.getContext('2d'); g.drawImage(base, 0, 0, s.width, s.height);
    const d = g.getImageData(0, 0, s.width, s.height).data; const lum = [];
    let satSum = 0;
    for (let i = 0; i < d.length; i += 4) { const r = d[i], gg = d[i + 1], b = d[i + 2]; lum.push(0.299 * r + 0.587 * gg + 0.114 * b); const mx = Math.max(r, gg, b), mn = Math.min(r, gg, b); satSum += mx ? (mx - mn) / mx : 0; }
    lum.sort((a, b) => a - b);
    const lo = lum[Math.floor(lum.length * 0.02)], hi = lum[Math.floor(lum.length * 0.98)], mid = lum[Math.floor(lum.length / 2)];
    pushUndo(false);
    adj.con = Math.round(Math.max(0, Math.min(45, (255 / Math.max(40, hi - lo) - 1) * 50)));
    adj.bri = Math.round(Math.max(-25, Math.min(35, (128 - mid) / 3)));
    const sat = satSum / (d.length / 4); adj.sat = sat < 0.35 ? Math.round(Math.min(30, (0.35 - sat) * 120)) : 0;
    draw(); show(); shell.markDirty(); toast('Auto enhanced');
  }

  /* ---------- export ---------- */
  function renderFull() { const c = newCanvas(base.width, base.height); paint(c.getContext('2d'), c.width, c.height); return c; }
  async function encode(type) {
    if (activeText) await commitText();
    const c = renderFull();
    if (type === 'png') return blobOf(c, 'image/png');
    const j = newCanvas(c.width, c.height), g = j.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, j.width, j.height); g.drawImage(c, 0, 0);
    return blobOf(j, 'image/jpeg', quality);
  }
  async function toPdf() {
    const { PDFDocument } = await import('pdf-lib');
    const jpg = await encode('jpg');
    const doc = await PDFDocument.create(); const im = await doc.embedJpg(await jpg.arrayBuffer());
    const A4 = [595.28, 841.89], land = im.width > im.height, [pw, ph] = land ? [A4[1], A4[0]] : A4;
    const k = Math.min((pw - 40) / im.width, (ph - 40) / im.height);
    const page = doc.addPage([pw, ph]); page.drawImage(im, { x: (pw - im.width * k) / 2, y: (ph - im.height * k) / 2, width: im.width * k, height: im.height * k });
    return new Blob([await doc.save()], { type: 'application/pdf' });
  }

  /* ---------- shell ---------- */
  function setMode(m) {
    if (m === mode) return;
    if (mode === 'text' && m !== 'text' && activeText) commitText();
    mode = m;
    stageEl.dataset.mode = m;
    if (m !== 'crop' && m !== 'text') over.innerHTML = '';
    if (m === 'crop') startCrop();
    if (m === 'text') placeText();
    if (m !== 'crop') info.querySelector('.hintx').textContent = m === 'draw' ? 'Draw with your finger' : m === 'text' ? 'Tap “Add text”' : '';
  }
  let ribbonTab = 'Crop';
  const tabs = {
    Crop(r) {
      ribbonTab = 'Crop'; setMode('crop');
      CROPS.forEach(([id, l, a]) => tb(r, { label: l, on: (cropAspect || null) === a || (!cropAspect && id === 'free'), onClick: () => { setAspect(a); show(); } }));
      sep(r);
      tb(r, { icon: 'rotate-ccw', label: 'Left', onClick: () => rotate(-90) });
      tb(r, { icon: 'rotate-cw', label: 'Right', onClick: () => rotate(90) });
      tb(r, { icon: 'flip-horizontal-2', label: 'Flip H', onClick: () => flip(true) });
      tb(r, { icon: 'flip-vertical-2', label: 'Flip V', onClick: () => flip(false) });
      sep(r);
      tb(r, { icon: 'check', label: 'Apply crop', cls: 'accent', onClick: applyCrop });
      tb(r, { icon: 'maximize', label: 'Reset', onClick: () => { crop = { x: 0, y: 0, w: base.width, h: base.height }; cropAspect = null; show(); } });
    },
    Adjust(r) {
      ribbonTab = 'Adjust'; setMode('view');
      tb(r, { icon: 'wand-sparkles', label: 'Auto', onClick: autoEnhance });
      const [key, label, , mn, mx] = ADJ.find(a => a[0] === curAdj);
      const box = h(`<div class="slider-box"><span>${label}</span><input type="range" min="${mn}" max="${mx}" step="1" value="${adj[key]}"><b>${adj[key]}</b></div>`);
      const rng = box.querySelector('input'), val = box.querySelector('b');
      let pushed = false;
      rng.addEventListener('pointerdown', () => { if (!pushed) { pushUndo(false); pushed = true; } });
      rng.oninput = () => { if (!pushed) { pushUndo(false); pushed = true; } adj[key] = +rng.value; val.textContent = rng.value; draw(); shell.markDirty(); };
      rng.onchange = () => { pushed = false; };
      val.onclick = () => { pushUndo(false); adj[key] = 0; rng.value = 0; val.textContent = 0; draw(); };
      r.appendChild(box);
      ADJ.forEach(([k2, l2, ic]) => tb(r, { icon: ic, label: l2 + (adj[k2] ? ' •' : ''), on: k2 === curAdj, onClick: () => { curAdj = k2; show(); } }));
      tb(r, { icon: 'rotate-ccw', label: 'Reset all', onClick: () => { pushUndo(false); adj = { bri: 0, con: 0, sat: 0, warm: 0, vig: 0, blur: 0 }; draw(); show(); } });
    },
    Filters(r) {
      ribbonTab = 'Filters'; setMode('view');
      const tw = 52, th = Math.round(52 * Math.min(1.4, base.height / base.width)) || 52;
      const small = newCanvas(tw * 2, th * 2); small.getContext('2d').drawImage(base, 0, 0, small.width, small.height);
      FILTERS.forEach(([id, l, p]) => {
        const c = newCanvas(tw * 2, th * 2);
        const saveB = base, saveF = filter, saveA = adj; base = small; filter = id; adj = { bri: 0, con: 0, sat: 0, warm: 0, vig: 0, blur: 0 };
        paint(c.getContext('2d'), c.width, c.height, { withInk: false });
        base = saveB; filter = saveF; adj = saveA;
        const b = tb(r, { label: l, cls: 'filter-btn' + (filter === id ? ' on' : ''), onClick: async () => { pushUndo(false); filter = id; draw(); show(); shell.markDirty(); } });
        c.className = 'fthumb'; c.style.width = tw + 'px'; c.style.height = th + 'px'; b.prepend(c);
      });
    },
    Draw(r) {
      ribbonTab = 'Draw'; setMode('draw');
      [['pen', 'pen-line', 'Pen'], ['hl', 'highlighter', 'Marker'], ['eraser', 'eraser', 'Eraser']].forEach(([t, ic, l]) => tb(r, { icon: ic, label: l, on: pen.tool === t, onClick: () => { pen.tool = t; show(); } }));
      sep(r);
      ['#E5383B', '#F5A524', '#FFD60A', '#13A35A', '#2F6BFF', '#8B5CF6', '#000000', '#FFFFFF'].forEach(c => tb(r, { html: `<span class="dot" style="background:${c}"></span>`, on: pen.color === c, onClick: () => { pen.color = c; if (pen.tool === 'eraser') pen.tool = 'pen'; show(); } }));
      tb(r, { icon: 'palette', label: 'More', onClick: async () => { const c = await pickColor('Pen colour', false); if (c) { pen.color = c; show(); } } });
      sep(r);
      [[3, 'Thin'], [6, 'Medium'], [12, 'Thick'], [22, 'Bold']].forEach(([s, l]) => tb(r, { html: `<span class="sz" style="width:${Math.min(22, s + 2)}px;height:${Math.min(22, s + 2)}px"></span>`, label: l, on: pen.size === s, onClick: () => { pen.size = s; show(); } }));
    },
    Text(r) {
      ribbonTab = 'Text'; setMode('text');
      tb(r, { icon: 'type', label: 'Add text', onClick: async () => { await addText(); show(); } });
      if (activeText) tb(r, { icon: 'check', label: 'Apply text', cls: 'accent', onClick: async () => { await commitText(); show(); } });
      sep(r);
      ['#FFFFFF', '#000000', '#E5383B', '#FFD60A', '#13A35A', '#2F6BFF'].forEach(c => tb(r, { html: `<span class="dot" style="background:${c}"></span>`, on: textStyle.color === c, onClick: () => { textStyle.color = c; placeText(); show(); } }));
      tb(r, { icon: 'palette', label: 'More', onClick: async () => { const c = await pickColor('Text colour', false); if (c) { textStyle.color = c; placeText(); show(); } } });
      sep(r);
      tb(r, { icon: 'a-arrow-down', label: 'Smaller', onClick: () => { textStyle.size = Math.max(2, textStyle.size - 1); placeText(); } });
      tb(r, { icon: 'a-arrow-up', label: 'Bigger', onClick: () => { textStyle.size = Math.min(30, textStyle.size + 1); placeText(); } });
      tb(r, { icon: 'bold', label: 'Bold', on: textStyle.bold, onClick: () => { textStyle.bold = !textStyle.bold; placeText(); show(); } });
      tb(r, { icon: 'square', label: 'Box', on: textStyle.box, onClick: () => { textStyle.box = !textStyle.box; placeText(); show(); } });
      tb(r, { icon: 'circle-dashed', label: 'Outline', on: textStyle.outline, onClick: () => { textStyle.outline = !textStyle.outline; placeText(); show(); } });
    },
    Resize(r) {
      ribbonTab = 'Resize'; setMode('view');
      const W = base.width, H = base.height;
      [[0.75, '75%'], [0.5, '50%'], [0.25, '25%']].forEach(([f, l]) => tb(r, { icon: 'scaling', label: l, onClick: () => resizeTo(W * f, H * f) }));
      [[1080, 'Fit 1080'], [1600, 'Fit 1600']].forEach(([m, l]) => tb(r, { icon: 'minimize-2', label: l, onClick: () => { const k = m / Math.max(W, H); if (k >= 1) return toast('Image is already smaller'); resizeTo(W * k, H * k); } }));
      tb(r, { icon: 'ruler', label: 'Custom', onClick: async () => {
        const v = await prompt('Width in pixels', String(W), { placeholder: 'e.g. 800' });
        const w = parseInt(v, 10); if (!w || w < 10 || w > 6000) return v != null && toast('Enter a width between 10 and 6000');
        resizeTo(w, Math.round(w * H / W));
      } });
      sep(r);
      tb(r, { label: 'JPG', on: outType === 'jpg', onClick: () => { outType = 'jpg'; ctx.setName(baseName(ctx.name) + '.jpg'); shell.showName(); show(); } });
      tb(r, { label: 'PNG', on: outType === 'png', onClick: () => { outType = 'png'; ctx.setName(baseName(ctx.name) + '.png'); shell.showName(); show(); } });
      if (outType === 'jpg') [[0.95, 'Best'], [0.85, 'High'], [0.7, 'Small file']].forEach(([q, l]) => tb(r, { label: l, on: quality === q, onClick: () => { quality = q; show(); } }));
    },
  };
  const show = () => { const rb = shell.ribbon; if (!rb) return; rb.innerHTML = ''; tabs[ribbonTab](rb); };

  const shell = createShell(container, {
    kind: 'image', ctx,
    undo: () => undo(), redo: () => redo(),
    tabs,
    build: async () => ({ blob: await encode(outType), ext: outType }),
    exports: [
      { label: 'Save as JPG', icon: 'image', run: async () => shell.exportFile(await withLoading('Preparing…', () => encode('jpg')), baseName(ctx.name) + '.jpg') },
      { label: 'Save as PNG', icon: 'image', run: async () => shell.exportFile(await withLoading('Preparing…', () => encode('png')), baseName(ctx.name) + '.png') },
      { label: 'Convert to PDF', icon: 'file-type', run: async () => shell.exportFile(await withLoading('Creating PDF…', toPdf), baseName(ctx.name) + '.pdf') },
    ],
  });
  container.appendChild(stageEl);
  container.appendChild(info);
  ro.observe(stageEl);
  layout();
  if (loaded.scaled) toast(`Large photo reduced to ${base.width} × ${base.height} for editing`);
  if (!opts.id) { shell.markDirty(); }

  return {
    save: (silent) => shell.save(silent),
    isDirty: () => shell.isDirty(),
    onBack: () => { if (activeText) { activeText = null; over.innerHTML = ''; return true; } return false; },
    destroy() { shell.destroy(); ro.disconnect(); },
  };
}
