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
  ['exp', 'Exposure', 'aperture', -100, 100],
  ['hi', 'Highlights', 'sun-dim', -100, 100],
  ['sh', 'Shadows', 'moon', -100, 100],
  ['hue', 'Hue', 'rainbow', -180, 180],
  ['tint', 'Tint', 'pipette', -100, 100],
  ['fade', 'Fade', 'cloud-fog', 0, 100],
  ['grain', 'Grain', 'sparkles', 0, 100],
  ['sharp', 'Sharpen', 'scan-search', 0, 100],
];
const ZERO = () => Object.fromEntries(ADJ.map(a => [a[0], 0]));
const STICKERS = '😀 😂 😍 🥰 😎 🤩 😜 🥳 😇 🤔 😢 😡 👍 👏 🙏 💪 👌 ✌️ ❤️ 💖 💯 🔥 ✨ ⭐ 🌟 🎉 🎂 🎁 🌸 🌹 🌻 🍀 🌈 ☀️ 🌙 ⚡ 🎵 📌 ✅ ❌ ⚠️ ➡️ ⬅️ ⬆️ ⬇️ 👉 👈 🇮🇳 🪔 🕉️ 🙌 🤝 💐 🎈'.split(' ');
const FONTS = [['sans', 'Sans', "system-ui, 'Noto Sans Devanagari', 'Noto Sans', sans-serif"], ['serif', 'Serif', "Georgia, 'Times New Roman', 'Noto Serif Devanagari', serif"], ['hand', 'Hand', "'Comic Sans MS', 'Segoe Print', 'Bradley Hand', cursive"], ['mono', 'Mono', "'Courier New', monospace"], ['impact', 'Impact', "Impact, 'Arial Black', sans-serif"]];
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
  let adj = ZERO();
  let mode = 'view';
  let curAdj = 'bri';
  let pen = { tool: 'pen', color: '#E5383B', size: 6, fill: false };
  let textStyle = { color: '#FFFFFF', size: 7, bold: true, box: false, outline: true, font: 'sans', shadow: false };
  let straight = 0, compare = false;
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
  const eff = () => { const p = FILTERS.find(f => f[0] === filter)[2]; const e = { ...ZERO(), gray: 0, sepia: 0 }; for (const k in e) e[k] = (p[k] || 0) + (adj[k] || 0); return e; };
  function paint(g, W, H, { withInk = true } = {}) {
    const e = compare ? { ...ZERO(), gray: 0, sepia: 0 } : eff();
    g.save(); g.clearRect(0, 0, W, H);
    g.filter = `brightness(${Math.max(0, 1 + e.bri / 100)}) contrast(${Math.max(0, 1 + e.con / 100)}) saturate(${Math.max(0, 1 + e.sat / 100)}) grayscale(${Math.min(1, e.gray / 100)}) sepia(${Math.min(1, e.sepia / 100)})${e.hue ? ` hue-rotate(${e.hue}deg)` : ''}${e.blur ? ` blur(${(e.blur * W / 1000).toFixed(2)}px)` : ''}`;
    g.imageSmoothingQuality = 'high';
    g.drawImage(base, 0, 0, W, H);
    g.filter = 'none';
    if (e.exp || e.hi || e.sh || e.tint || e.fade || e.grain || e.sharp) pixelFx(g, W, H, e);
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

  // Per-pixel tone work the canvas filters cannot do: exposure, highlights/shadows, tint, fade, grain, sharpen.
  function pixelFx(g, W, H, e) {
    const im = g.getImageData(0, 0, W, H), d = im.data;
    if (e.sharp) {
      const src = new Uint8ClampedArray(d), a = e.sharp / 100 * 1.6, w4 = W * 4;
      for (let y = 1; y < H - 1; y++) for (let x = 1; x < W - 1; x++) { const i = y * w4 + x * 4; for (let c = 0; c < 3; c++) { const v = src[i + c]; d[i + c] = v + a * (4 * v - src[i + c - 4] - src[i + c + 4] - src[i + c - w4] - src[i + c + w4]); } }
    }
    const ex = Math.pow(2, e.exp / 100), hi = e.hi / 100, sh = e.sh / 100, tint = e.tint / 100, fade = e.fade / 100, grain = e.grain / 100 * 38;
    for (let i = 0, p = 0; i < d.length; i += 4, p++) {
      let r = d[i] * ex, gg = d[i + 1] * ex, b = d[i + 2] * ex;
      if (hi || sh) { const L = (0.299 * r + 0.587 * gg + 0.114 * b) / 255, k = (hi * L * L + sh * (1 - L) * (1 - L)) * 90; r += k; gg += k; b += k; }
      if (tint) { r += tint * 18; gg -= tint * 30; b += tint * 18; }
      if (fade) { r = r * (1 - fade * 0.28) + fade * 62; gg = gg * (1 - fade * 0.28) + fade * 62; b = b * (1 - fade * 0.28) + fade * 66; }
      if (grain) { const n = (((p * 1103515245 + 12345) >>> 0) % 1000 / 1000 - 0.5) * grain; r += n; gg += n; b += n; }
      d[i] = r; d[i + 1] = gg; d[i + 2] = b;
    }
    g.putImageData(im, 0, 0);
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
  const SHAPES = ['line', 'arrow', 'rect', 'circle'];
  function shapePath(g, a, b, s, kind) {
    g.beginPath();
    if (kind === 'rect') g.rect(Math.min(a.x, b.x) * s, Math.min(a.y, b.y) * s, Math.abs(b.x - a.x) * s, Math.abs(b.y - a.y) * s);
    else if (kind === 'circle') g.ellipse((a.x + b.x) / 2 * s, (a.y + b.y) / 2 * s, Math.abs(b.x - a.x) / 2 * s, Math.abs(b.y - a.y) / 2 * s, 0, 0, Math.PI * 2);
    else { g.moveTo(a.x * s, a.y * s); g.lineTo(b.x * s, b.y * s); if (kind === 'arrow') { const an = Math.atan2(b.y - a.y, b.x - a.x), hl = Math.max(14 / disp.k, pen.size * 4 / disp.k) * s; g.moveTo(b.x * s, b.y * s); g.lineTo(b.x * s - hl * Math.cos(an - 0.45), b.y * s - hl * Math.sin(an - 0.45)); g.moveTo(b.x * s, b.y * s); g.lineTo(b.x * s - hl * Math.cos(an + 0.45), b.y * s - hl * Math.sin(an + 0.45)); } }
  }
  // Pixelate / blur brush: paint over faces, number plates, addresses.
  function hideArea(pts) {
    const W = base.width, H = base.height, mask = newCanvas(W, H), mg = mask.getContext('2d');
    mg.lineCap = mg.lineJoin = 'round'; mg.lineWidth = pen.size * 5 / disp.k; mg.strokeStyle = '#000'; tracePath(mg, pts, 1); mg.stroke();
    const fx = newCanvas(W, H), fg = fx.getContext('2d');
    if (pen.tool === 'pixel') { const blk = Math.max(6, Math.round(Math.max(W, H) / 70)); const sm = newCanvas(W / blk, H / blk); sm.getContext('2d').drawImage(base, 0, 0, sm.width, sm.height); fg.imageSmoothingEnabled = false; fg.drawImage(sm, 0, 0, W, H); }
    else { fg.filter = `blur(${Math.max(6, Math.max(W, H) / 90)}px)`; fg.drawImage(base, 0, 0); fg.filter = 'none'; }
    fg.globalCompositeOperation = 'destination-in'; fg.drawImage(mask, 0, 0);
    base.getContext('2d').drawImage(fx, 0, 0);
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
    g.save(); strokeStyle(g, (1 / disp.k) * s);
    if (SHAPES.includes(pen.tool)) { shapePath(g, stroke.pts[0], stroke.pts[stroke.pts.length - 1], s, pen.tool); if (pen.fill && (pen.tool === 'rect' || pen.tool === 'circle')) { g.fillStyle = pen.color; g.globalAlpha = 0.35; g.fill(); g.globalAlpha = 1; } g.stroke(); g.restore(); return; }
    if (pen.tool === 'pixel' || pen.tool === 'blurb') { g.lineWidth = pen.size * 5 / disp.k * s; g.strokeStyle = 'rgba(47,107,255,.35)'; }
    if (pen.tool === 'eraser') g.setLineDash([6, 6]); tracePath(g, stroke.pts, s); g.stroke(); g.restore();
  }
  async function endStroke(e) {
    if (!stroke || (e && e.pointerId !== stroke.id)) return;
    const st = stroke; stroke = null;
    pushUndo(true);
    if (pen.tool === 'pixel' || pen.tool === 'blurb') { hideArea(st.pts); renderLive(); draw(); shell.markDirty(); return; }
    const g = ink.getContext('2d'); g.save();
    strokeStyle(g, 1 / disp.k);
    if (SHAPES.includes(pen.tool)) { const a = st.pts[0], b = st.pts[st.pts.length - 1]; if (Math.hypot(b.x - a.x, b.y - a.y) < 3) { g.restore(); undoStack.pop(); renderLive(); return; } shapePath(g, a, b, 1, pen.tool); if (pen.fill && (pen.tool === 'rect' || pen.tool === 'circle')) { g.fillStyle = pen.color; g.globalAlpha = 0.35; g.fill(); g.globalAlpha = 1; } g.stroke(); g.restore(); renderLive(); draw(); shell.markDirty(); return; }
    if (pen.tool === 'eraser') { g.globalCompositeOperation = 'destination-out'; g.strokeStyle = '#000'; g.globalAlpha = 1; }
    tracePath(g, st.pts, 1); g.stroke(); g.restore();
    renderLive(); draw(); shell.markDirty();
  }
  live.addEventListener('pointerup', endStroke); live.addEventListener('pointercancel', endStroke);

  /* ---------- text ---------- */
  const fontPx = () => base.width * textStyle.size / 100;
  const fontCss = (px) => `${textStyle.bold ? 700 : 500} ${px}px ${(FONTS.find(f => f[0] === textStyle.font) || FONTS[0])[2]}`;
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
    over.innerHTML = `<div class="txt-item" style="left:${activeText.x * k}px;top:${activeText.y * k}px;font:${fontCss(px)};color:${textStyle.color};${textStyle.box ? `background:${textStyle.color === '#FFFFFF' ? 'rgba(0,0,0,.6)' : 'rgba(255,255,255,.85)'};` : ''}${textStyle.outline && !textStyle.box ? `text-shadow:0 0 ${Math.max(1, px / 12)}px #000,0 0 ${Math.max(1, px / 12)}px #000;` : textStyle.shadow ? `text-shadow:${px / 14}px ${px / 14}px ${px / 8}px rgba(0,0,0,.7);` : ''}">${lines}</div>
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
      if (textStyle.shadow && !(textStyle.outline && !textStyle.box)) { g.shadowColor = 'rgba(0,0,0,.7)'; g.shadowBlur = px / 8; g.shadowOffsetX = g.shadowOffsetY = px / 14; }
      g.fillStyle = textStyle.color; g.fillText(l, activeText.x, y); g.shadowColor = 'transparent';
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

  /* ---------- compare / straighten / frames / compress ---------- */
  function compareBtn(r) {
    const b = tb(r, { icon: 'split', label: 'Hold: before' });
    const on = (e) => { e.preventDefault(); compare = true; draw(); b.classList.add('on'); };
    const off = () => { if (!compare) return; compare = false; draw(); b.classList.remove('on'); };
    b.addEventListener('pointerdown', on); b.addEventListener('pointerup', off); b.addEventListener('pointerleave', off); b.addEventListener('pointercancel', off);
    b.onclick = (e) => e.preventDefault();
  }
  // Rotating by an angle needs a zoom so no empty corners show (like phone photo apps).
  const fillScale = (w, hh, rad) => { const c = Math.abs(Math.cos(rad)), s = Math.abs(Math.sin(rad)); return Math.max((w * c + hh * s) / w, (w * s + hh * c) / hh); };
  function previewStraight() { const rad = straight * Math.PI / 180; const k = fillScale(base.width, base.height, rad); wrap.style.overflow = 'hidden'; for (const c of [view, live]) c.style.transform = straight ? `rotate(${straight}deg) scale(${k})` : ''; over.style.display = straight ? 'none' : ''; info.querySelector('.hintx').textContent = straight ? `Straighten ${straight}° — tap Apply angle` : ''; }
  async function applyStraight() {
    const rad = straight * Math.PI / 180;
    await transform((src) => { const c = newCanvas(src.width, src.height), g = c.getContext('2d'), k = fillScale(src.width, src.height, rad); g.imageSmoothingQuality = 'high'; g.translate(c.width / 2, c.height / 2); g.rotate(rad); g.scale(k, k); g.drawImage(src, -src.width / 2, -src.height / 2); g.setTransform(1, 0, 0, 1, 0, 0); return c; });
    straight = 0; previewStraight(); show(); toast('Straightened');
  }
  async function addFrame(col, f, polaroid) {
    if (activeText) await commitText();
    const pad = Math.round(Math.max(base.width, base.height) * f), bottom = polaroid ? pad * 4 : pad;
    pushUndo(true);
    const fb = newCanvas(base.width + pad * 2, base.height + pad + bottom), g = fb.getContext('2d'); g.fillStyle = col; g.fillRect(0, 0, fb.width, fb.height);
    // the photo's adjustments are baked into the framed picture so the frame itself is not tinted
    const ph = renderFull(); g.drawImage(ph, pad, pad);
    filter = 'none'; adj = ZERO();
    base = fb; ink = newCanvas(fb.width, fb.height); crop = null; layout(); show(); shell.markDirty(); toast('Frame added');
  }
  /* ---------- Background eraser: tap a colour (or auto from the edges) and it turns transparent ---------- */
  let bgTol = 28, bgWhere = 'touch', bgDown = null;
  function eraseColor(seeds, { global = false } = {}) {
    const c = renderFull(), W = c.width, H = c.height, g = c.getContext('2d'), im = g.getImageData(0, 0, W, H), d = im.data;
    const tol2 = (bgTol * 4.4) ** 2, mask = new Uint8Array(W * H);
    const ref = seeds.map(([x, y]) => { const i = (y * W + x) * 4; return [d[i], d[i + 1], d[i + 2]]; });
    const near = (i, r) => { const dr = d[i] - r[0], dg = d[i + 1] - r[1], db = d[i + 2] - r[2]; return dr * dr + dg * dg + db * db <= tol2 && d[i + 3] > 0; };
    if (global) { for (let p = 0; p < W * H; p++) if (ref.some(r => near(p * 4, r))) mask[p] = 1; }
    else {
      const st = new Int32Array(W * H); let sp = 0;
      seeds.forEach(([x, y], k) => {
        const r = ref[k], p0 = y * W + x; if (mask[p0] || !near(p0 * 4, r)) return; mask[p0] = 1; st[sp++] = p0;
        while (sp) { const p = st[--sp], x1 = p % W, y1 = (p - x1) / W;
          if (x1 > 0 && !mask[p - 1] && near((p - 1) * 4, r)) { mask[p - 1] = 1; st[sp++] = p - 1; }
          if (x1 < W - 1 && !mask[p + 1] && near((p + 1) * 4, r)) { mask[p + 1] = 1; st[sp++] = p + 1; }
          if (y1 > 0 && !mask[p - W] && near((p - W) * 4, r)) { mask[p - W] = 1; st[sp++] = p - W; }
          if (y1 < H - 1 && !mask[p + W] && near((p + W) * 4, r)) { mask[p + W] = 1; st[sp++] = p + W; } }
      });
    }
    let n = 0;
    for (let p = 0; p < W * H; p++) {
      if (mask[p]) { d[p * 4 + 3] = 0; n++; continue; }
      const x = p % W, y = (p - x) / W; // soften the cut edge so it does not look jagged
      const e = (x > 0 && mask[p - 1]) + (x < W - 1 && mask[p + 1]) + (y > 0 && mask[p - W]) + (y < H - 1 && mask[p + W]);
      if (e) d[p * 4 + 3] = Math.round(d[p * 4 + 3] * (1 - e * 0.18));
    }
    if (!n) return 0;
    pushUndo(true); g.putImageData(im, 0, 0);
    filter = 'none'; adj = ZERO(); base = c; ink = newCanvas(W, H); outType = 'png'; ctx.setName(baseName(ctx.name) + '.png'); shell.showName(); layout(); show(); shell.markDirty();
    return n / (W * H);
  }
  function autoBg() { // seeds: border pixels that share the most common border colour
    const c = renderFull(), W = c.width, H = c.height, d = c.getContext('2d').getImageData(0, 0, W, H).data, pts = [], hist = new Map();
    const step = Math.max(1, Math.round((W + H) / 400));
    for (let x = 0; x < W; x += step) pts.push([x, 0], [x, H - 1]);
    for (let y = 0; y < H; y += step) pts.push([0, y], [W - 1, y]);
    const key = ([x, y]) => { const i = (y * W + x) * 4; return (d[i] >> 4) << 8 | (d[i + 1] >> 4) << 4 | d[i + 2] >> 4; };
    pts.forEach(p => { const k = key(p); hist.set(k, (hist.get(k) || 0) + 1); });
    const top = [...hist.entries()].sort((a, b) => b[1] - a[1])[0][0];
    const i0 = (pt) => (pt[1] * W + pt[0]) * 4, t = pts.find(p => key(p) === top), r0 = [d[i0(t)], d[i0(t) + 1], d[i0(t) + 2]], tol2 = (bgTol * 4.4) ** 2;
    const seeds = pts.filter(p => { const i = i0(p); return (d[i] - r0[0]) ** 2 + (d[i + 1] - r0[1]) ** 2 + (d[i + 2] - r0[2]) ** 2 <= tol2; });
    const f = eraseColor(seeds); toast(f ? `Background removed (${Math.round(f * 100)}% of the photo)` : 'Could not find a plain background: tap it instead');
  }
  async function bgFill(col) {
    if (col === 'pick') { col = await pickColor('Background colour', false); if (!col) return; }
    pushUndo(true); const c = renderFull(), o = newCanvas(c.width, c.height), g = o.getContext('2d');
    g.fillStyle = col; g.fillRect(0, 0, o.width, o.height); g.drawImage(c, 0, 0);
    filter = 'none'; adj = ZERO(); base = o; ink = newCanvas(o.width, o.height); outType = 'jpg'; ctx.setName(baseName(ctx.name) + '.jpg'); shell.showName(); layout(); show(); shell.markDirty(); toast('Background filled');
  }
  live.addEventListener('pointerdown', (e) => { if (mode === 'bg') bgDown = [e.clientX, e.clientY]; });
  live.addEventListener('pointerup', (e) => {
    if (mode !== 'bg' || !bgDown) return; const moved = Math.hypot(e.clientX - bgDown[0], e.clientY - bgDown[1]); bgDown = null; if (moved > 12) return;
    const p = toImg(e), x = Math.max(0, Math.min(base.width - 1, Math.round(p.x))), y = Math.max(0, Math.min(base.height - 1, Math.round(p.y)));
    const f = eraseColor([[x, y]], { global: bgWhere === 'all' }); if (!f) toast('Nothing to remove there');
  });
  async function roundCorners() {
    if (activeText) await commitText();
    pushUndo(true);
    const ph = renderFull(), c = newCanvas(ph.width, ph.height), g = c.getContext('2d'), rr = Math.min(c.width, c.height) * 0.08;
    g.beginPath(); g.roundRect ? g.roundRect(0, 0, c.width, c.height, rr) : g.rect(0, 0, c.width, c.height); g.clip(); g.drawImage(ph, 0, 0);
    filter = 'none'; adj = ZERO(); base = c; ink = newCanvas(c.width, c.height); outType = 'png'; ctx.setName(baseName(ctx.name) + '.png'); shell.showName(); layout(); show(); shell.markDirty(); toast('Rounded corners (saved as PNG)');
  }
  async function compressToKb() {
    const v = await prompt('Target file size (KB)', '100', { type: 'number', label: 'For forms, IDs, email — e.g. 50, 100, 200' });
    const kb = +v; if (!kb || kb < 5) return;
    const blob = await withLoading('Compressing…', async () => {
      if (activeText) await commitText();
      let c = renderFull(); let best = null;
      for (let round = 0; round < 6 && !best; round++) {
        const j = newCanvas(c.width, c.height), g = j.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, j.width, j.height); g.drawImage(c, 0, 0);
        let lo = 0.3, hi = 0.95;
        for (let i = 0; i < 7; i++) { const q = (lo + hi) / 2; const b = await blobOf(j, 'image/jpeg', q); if (b.size <= kb * 1024) { best = b; lo = q; } else hi = q; }
        if (!best) { const s = newCanvas(c.width * 0.8, c.height * 0.8); s.getContext('2d').drawImage(c, 0, 0, s.width, s.height); c = s; }
      }
      return best;
    });
    if (!blob) return toast('Could not reach that size — try a bigger number');
    toast(`${Math.round(blob.size / 1024)} KB`);
    await shell.exportFile(blob, baseName(ctx.name) + '.jpg');
  }

  /* ---------- shell ---------- */
  function setMode(m) {
    if (m === mode) return;
    if (mode === 'text' && m !== 'text' && activeText) commitText();
    const leavingCrop = mode === 'crop' && m !== 'crop';
    mode = m;
    if (leavingCrop && straight) applyStraight();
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
      const sb = h(`<div class="slider-box"><span>Straighten</span><input type="range" min="-45" max="45" step="0.5" value="${straight}"><b>${straight}°</b></div>`);
      const sr = sb.querySelector('input');
      sr.oninput = () => { straight = +sr.value; sb.querySelector('b').textContent = straight + '°'; previewStraight(); };
      r.appendChild(sb);
      tb(r, { icon: 'check', label: 'Apply angle', cls: 'accent', onClick: () => (straight ? applyStraight() : toast('Move the Straighten slider first')) });
      sep(r);
      tb(r, { icon: 'check', label: 'Apply crop', cls: 'accent', onClick: applyCrop });
      tb(r, { icon: 'maximize', label: 'Reset', onClick: () => { crop = { x: 0, y: 0, w: base.width, h: base.height }; cropAspect = null; show(); } });
    },
    Adjust(r) {
      ribbonTab = 'Adjust'; setMode('view');
      tb(r, { icon: 'wand-sparkles', label: 'Auto', onClick: autoEnhance });
      compareBtn(r);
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
      tb(r, { icon: 'rotate-ccw', label: 'Reset all', onClick: () => { pushUndo(false); adj = ZERO(); draw(); show(); } });
    },
    Filters(r) {
      ribbonTab = 'Filters'; setMode('view');
      compareBtn(r);
      const tw = 52, th = Math.round(52 * Math.min(1.4, base.height / base.width)) || 52;
      const small = newCanvas(tw * 2, th * 2); small.getContext('2d').drawImage(base, 0, 0, small.width, small.height);
      FILTERS.forEach(([id, l, p]) => {
        const c = newCanvas(tw * 2, th * 2);
        const saveB = base, saveF = filter, saveA = adj; base = small; filter = id; adj = ZERO();
        paint(c.getContext('2d'), c.width, c.height, { withInk: false });
        base = saveB; filter = saveF; adj = saveA;
        const b = tb(r, { label: l, cls: 'filter-btn' + (filter === id ? ' on' : ''), onClick: async () => { pushUndo(false); filter = id; draw(); show(); shell.markDirty(); } });
        c.className = 'fthumb'; c.style.width = tw + 'px'; c.style.height = th + 'px'; b.prepend(c);
      });
    },
    Draw(r) {
      ribbonTab = 'Draw'; setMode('draw');
      [['pen', 'pen-line', 'Pen'], ['hl', 'highlighter', 'Marker'], ['eraser', 'eraser', 'Eraser'], ['line', 'minus', 'Line'], ['arrow', 'move-up-right', 'Arrow'], ['rect', 'square', 'Box'], ['circle', 'circle', 'Circle'], ['pixel', 'grid-3x3', 'Pixelate'], ['blurb', 'droplets', 'Blur brush']].forEach(([t, ic, l]) => tb(r, { icon: ic, label: l, on: pen.tool === t, onClick: () => { pen.tool = t; if (t === 'pixel' || t === 'blurb') toast('Paint over the area to hide it'); show(); } }));
      if (pen.tool === 'rect' || pen.tool === 'circle') tb(r, { icon: pen.fill ? 'paint-bucket' : 'square-dashed', label: pen.fill ? 'Filled' : 'Outline', onClick: () => { pen.fill = !pen.fill; show(); } });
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
      tb(r, { icon: 'layers-2', label: 'Shadow', on: textStyle.shadow, onClick: () => { textStyle.shadow = !textStyle.shadow; if (textStyle.shadow) textStyle.outline = false; placeText(); show(); } });
      sep(r);
      FONTS.forEach(([id, l, css]) => tb(r, { html: `<b style="font-family:${css.replace(/"/g, "'")};font-size:16px">Aa</b>`, label: l, on: textStyle.font === id, onClick: () => { textStyle.font = id; placeText(); show(); } }));
    },
    Stickers(r) {
      ribbonTab = 'Stickers'; setMode('text');
      if (activeText) tb(r, { icon: 'check', label: 'Apply', cls: 'accent', onClick: async () => { await commitText(); show(); } });
      tb(r, { icon: 'a-arrow-down', label: 'Smaller', onClick: () => { textStyle.size = Math.max(3, textStyle.size - 2); placeText(); } });
      tb(r, { icon: 'a-arrow-up', label: 'Bigger', onClick: () => { textStyle.size = Math.min(40, textStyle.size + 2); placeText(); } });
      sep(r);
      STICKERS.forEach(s => tb(r, { html: `<span style="font-size:26px;line-height:1">${s}</span>`, onClick: async () => { if (activeText) await commitText(); Object.assign(textStyle, { size: Math.max(textStyle.size, 14), outline: false, box: false, shadow: false }); activeText = { text: s, x: base.width / 2, y: base.height / 2 }; placeText(); show(); } }));
    },
    'Erase BG'(r) {
      ribbonTab = 'Erase BG'; setMode('bg');
      info.querySelector('.hintx').textContent = 'Tap the background to remove it';
      tb(r, { icon: 'wand-sparkles', label: 'Auto remove', cls: 'accent', onClick: autoBg });
      tb(r, { icon: 'pointer', label: 'Tap area', on: bgWhere === 'touch', onClick: () => { bgWhere = 'touch'; show(); } });
      tb(r, { icon: 'pipette', label: 'Same colour everywhere', on: bgWhere === 'all', onClick: () => { bgWhere = 'all'; show(); } });
      const sb = h(`<div class="slider-box"><span>Strength</span><input type="range" min="5" max="80" step="1" value="${bgTol}"><b>${bgTol}</b></div>`);
      const sr = sb.querySelector('input'); sr.oninput = () => { bgTol = +sr.value; sb.querySelector('b').textContent = bgTol; }; r.appendChild(sb);
      sep(r);
      [['#FFFFFF', 'White'], ['#2D6CDF', 'Passport blue'], ['#E8EEF6', 'Light grey']].forEach(([c, l]) => tb(r, { html: `<span class="dot" style="background:${c}"></span>`, label: l, onClick: () => bgFill(c) }));
      tb(r, { icon: 'palette', label: 'Colour fill', onClick: () => bgFill('pick') });
    },
    Frame(r) {
      ribbonTab = 'Frame'; setMode('view');
      [['white', 'White', '#FFFFFF', 0.04], ['thick', 'Thick white', '#FFFFFF', 0.09], ['black', 'Black', '#000000', 0.04], ['polaroid', 'Polaroid', '#FFFFFF', 0.05], ['cream', 'Cream', '#F4ECD8', 0.06], ['color', 'Colour…', null, 0.05]].forEach(([id, l, col, f]) =>
        tb(r, { html: `<span style="display:inline-block;width:22px;height:22px;border:${id === 'thick' ? 6 : 4}px solid ${col || 'var(--accent)'};${id === 'polaroid' ? 'border-bottom-width:9px;' : ''}border-radius:2px;background:#9aa"></span>`, label: l, onClick: async () => { let c = col; if (!c) { c = await pickColor('Frame colour', false); if (!c) return; } addFrame(c, f, id === 'polaroid'); } }));
      tb(r, { icon: 'square-round-corner', label: 'Round corners', onClick: () => roundCorners() });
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
      sep(r);
      tb(r, { icon: 'file-down', label: 'Compress to KB', onClick: compressToKb });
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
