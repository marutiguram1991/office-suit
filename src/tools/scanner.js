// Document scanner: drag 4 corners to the page edges, straighten (perspective warp),
// rotate, and clean up with Enhance / Grayscale / B&W filters. Returns a new JPEG File.
import { icon, h, esc, toast } from '../core/ui.js';

const MAX = 2400;
const loadImg = (file) => new Promise((res, rej) => { const u = URL.createObjectURL(file); const i = new Image(); i.onload = () => { URL.revokeObjectURL(u); res(i); }; i.onerror = () => { URL.revokeObjectURL(u); rej(new Error('Cannot read this image')); }; i.src = u; });

function toCanvas(img, rot = 0) {
  const s = Math.min(1, MAX / Math.max(img.width, img.height));
  const w = Math.round(img.width * s), hh = Math.round(img.height * s);
  const c = document.createElement('canvas'); const sw = rot % 180 ? hh : w, sh = rot % 180 ? w : hh;
  c.width = sw; c.height = sh; const g = c.getContext('2d');
  g.translate(sw / 2, sh / 2); g.rotate(rot * Math.PI / 180); g.drawImage(img, -w / 2, -hh / 2, w, hh);
  return c;
}

// Solve the 3x3 homography that maps (0,0)-(1,0)-(1,1)-(0,1) of the output to the 4 source corners.
function homography(q) {
  const [p0, p1, p2, p3] = q;
  const dx1 = p1.x - p2.x, dx2 = p3.x - p2.x, dy1 = p1.y - p2.y, dy2 = p3.y - p2.y;
  const sx = p0.x - p1.x + p2.x - p3.x, sy = p0.y - p1.y + p2.y - p3.y;
  let g = 0, hh = 0;
  if (Math.abs(sx) > 1e-9 || Math.abs(sy) > 1e-9) { const den = dx1 * dy2 - dx2 * dy1; g = (sx * dy2 - dx2 * sy) / den; hh = (dx1 * sy - sx * dy1) / den; }
  return { a: p1.x - p0.x + g * p1.x, b: p3.x - p0.x + hh * p3.x, c: p0.x, d: p1.y - p0.y + g * p1.y, e: p3.y - p0.y + hh * p3.y, f: p0.y, g, h: hh };
}

export function warp(src, q) {
  const dist = (a, b) => Math.hypot(a.x - b.x, a.y - b.y);
  let W = Math.round(Math.max(dist(q[0], q[1]), dist(q[3], q[2]))), H = Math.round(Math.max(dist(q[0], q[3]), dist(q[1], q[2])));
  const s = Math.min(1, MAX / Math.max(W, H)); W = Math.max(8, Math.round(W * s)); H = Math.max(8, Math.round(H * s));
  const sd = src.getContext('2d').getImageData(0, 0, src.width, src.height).data, SW = src.width, SH = src.height;
  const out = document.createElement('canvas'); out.width = W; out.height = H;
  const od = out.getContext('2d').createImageData(W, H), o = od.data;
  const M = homography(q);
  for (let y = 0; y < H; y++) {
    const v = (y + 0.5) / H;
    for (let x = 0; x < W; x++) {
      const u = (x + 0.5) / W, den = M.g * u + M.h * v + 1;
      let fx = (M.a * u + M.b * v + M.c) / den - 0.5, fy = (M.d * u + M.e * v + M.f) / den - 0.5;
      fx = Math.max(0, Math.min(SW - 1.001, fx)); fy = Math.max(0, Math.min(SH - 1.001, fy));
      const x0 = fx | 0, y0 = fy | 0, ax = fx - x0, ay = fy - y0, i00 = (y0 * SW + x0) * 4, i10 = i00 + 4, i01 = i00 + SW * 4, i11 = i01 + 4, k = (y * W + x) * 4;
      for (let ch = 0; ch < 3; ch++) o[k + ch] = (sd[i00 + ch] * (1 - ax) + sd[i10 + ch] * ax) * (1 - ay) + (sd[i01 + ch] * (1 - ax) + sd[i11 + ch] * ax) * ay;
      o[k + 3] = 255;
    }
  }
  out.getContext('2d').putImageData(od, 0, 0);
  return out;
}

export function applyFilter(c, kind) {
  if (!kind || kind === 'orig') return c;
  const g = c.getContext('2d'), im = g.getImageData(0, 0, c.width, c.height), d = im.data, n = c.width * c.height;
  if (kind === 'enhance') {
    // per-channel auto levels (1%–99%) + a little extra contrast
    for (let ch = 0; ch < 3; ch++) {
      const hist = new Uint32Array(256); for (let i = ch; i < d.length; i += 4) hist[d[i]]++;
      let lo = 0, hi = 255, acc = 0; while (acc + hist[lo] < n * 0.01 && lo < 254) acc += hist[lo++]; acc = 0; while (acc + hist[hi] < n * 0.01 && hi > lo + 1) acc += hist[hi--];
      const lut = new Uint8ClampedArray(256); for (let v = 0; v < 256; v++) { const t = (v - lo) / (hi - lo); lut[v] = 255 * Math.min(1, Math.max(0, (t - 0.5) * 1.15 + 0.55)); }
      for (let i = ch; i < d.length; i += 4) d[i] = lut[d[i]];
    }
  } else {
    const L = new Float32Array(n); for (let p = 0, i = 0; p < n; p++, i += 4) L[p] = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
    if (kind === 'gray') { for (let p = 0, i = 0; p < n; p++, i += 4) d[i] = d[i + 1] = d[i + 2] = L[p]; }
    else { // adaptive threshold (local mean) — crisp black text on white paper
      const W = c.width, H = c.height, S = new Float64Array((W + 1) * (H + 1));
      for (let y = 0; y < H; y++) { let row = 0; for (let x = 0; x < W; x++) { row += L[y * W + x]; S[(y + 1) * (W + 1) + x + 1] = S[y * (W + 1) + x + 1] + row; } }
      const r = Math.max(8, Math.round(Math.max(W, H) / 40));
      for (let y = 0; y < H; y++) {
        const y1 = Math.max(0, y - r), y2 = Math.min(H, y + r + 1);
        for (let x = 0; x < W; x++) {
          const x1 = Math.max(0, x - r), x2 = Math.min(W, x + r + 1), cnt = (x2 - x1) * (y2 - y1);
          const sum = S[y2 * (W + 1) + x2] - S[y1 * (W + 1) + x2] - S[y2 * (W + 1) + x1] + S[y1 * (W + 1) + x1];
          const v = L[y * W + x] < sum / cnt * 0.88 ? 0 : 255, i = (y * W + x) * 4; d[i] = d[i + 1] = d[i + 2] = v;
        }
      }
    }
  }
  g.putImageData(im, 0, 0);
  return c;
}

// Auto-detect the page: Otsu threshold on a small copy, keep the biggest bright blob
// (paper is usually lighter than the table), then take its 4 extreme corners.
export function detectQuad(src) {
  const S = 220 / Math.max(src.width, src.height), w = Math.max(8, Math.round(src.width * S)), hh = Math.max(8, Math.round(src.height * S));
  const c = document.createElement('canvas'); c.width = w; c.height = hh; const g = c.getContext('2d'); g.drawImage(src, 0, 0, w, hh);
  const d = g.getImageData(0, 0, w, hh).data, n = w * hh, L = new Uint8Array(n);
  for (let p = 0, i = 0; p < n; p++, i += 4) { const mx = Math.max(d[i], d[i + 1], d[i + 2]), mn = Math.min(d[i], d[i + 1], d[i + 2]); L[p] = Math.max(0, (0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2]) - (mx - mn) * 0.5); }
  const hist = new Float64Array(256); for (let p = 0; p < n; p++) hist[L[p]]++;
  let sum = 0; for (let v = 0; v < 256; v++) sum += v * hist[v];
  let sB = 0, wB = 0, best = 0, th = 128;
  for (let v = 0; v < 256; v++) { wB += hist[v]; if (!wB) continue; const wF = n - wB; if (!wF) break; sB += v * hist[v]; const mB = sB / wB, mF = (sum - sB) / wF, b = wB * wF * (mB - mF) ** 2; if (b > best) { best = b; th = v; } }
  const lab = new Int32Array(n).fill(-1), stack = []; let bestId = -1, bestSize = 0, id = 0, pts = null, bestPts = null;
  for (let s0 = 0; s0 < n; s0++) {
    if (lab[s0] !== -1 || L[s0] <= th) continue;
    let size = 0; pts = []; stack.push(s0); lab[s0] = id;
    while (stack.length) { const p = stack.pop(), x = p % w, y = (p / w) | 0; size++; pts.push(p);
      if (x > 0 && lab[p - 1] === -1 && L[p - 1] > th) { lab[p - 1] = id; stack.push(p - 1); }
      if (x < w - 1 && lab[p + 1] === -1 && L[p + 1] > th) { lab[p + 1] = id; stack.push(p + 1); }
      if (y > 0 && lab[p - w] === -1 && L[p - w] > th) { lab[p - w] = id; stack.push(p - w); }
      if (y < hh - 1 && lab[p + w] === -1 && L[p + w] > th) { lab[p + w] = id; stack.push(p + w); } }
    if (size > bestSize) { bestSize = size; bestId = id; bestPts = pts; } id++;
  }
  if (!bestPts || bestSize < n * 0.12 || bestSize > n * 0.97) return null;
  let tl, tr, br, bl, a1 = Infinity, a2 = -Infinity, a3 = -Infinity, a4 = Infinity;
  for (const p of bestPts) { const x = p % w, y = (p / w) | 0;
    if (x + y < a1) { a1 = x + y; tl = [x, y]; } if (x + y > a2) { a2 = x + y; br = [x, y]; }
    if (x - y > a3) { a3 = x - y; tr = [x, y]; } if (x - y < a4) { a4 = x - y; bl = [x, y]; } }
  const q = [tl, tr, br, bl].map(([x, y]) => ({ x: (x + 0.5) / S, y: (y + 0.5) / S }));
  // sanity: a convex quad covering a reasonable area
  const area = Math.abs(q.reduce((a, p, i) => { const o = q[(i + 1) % 4]; return a + p.x * o.y - o.x * p.y; }, 0)) / 2;
  if (area < src.width * src.height * 0.1) return null;
  for (let i = 0; i < 4; i++) { const A = q[i], B = q[(i + 1) % 4], C = q[(i + 2) % 4]; if ((B.x - A.x) * (C.y - B.y) - (B.y - A.y) * (C.x - B.x) <= 0) return null; }
  return q;
}

const FILTERS = [['orig', 'Original'], ['enhance', 'Enhance'], ['gray', 'Grayscale'], ['bw', 'B & W']];

/** Opens the scanner editor. Resolves to a new File (JPEG) or null if cancelled. */
export function scanEdit(file) {
  return new Promise(async (resolve) => {
    let img; try { img = await loadImg(file); } catch (e) { toast(e.message); return resolve(null); }
    let rot = 0, src = toCanvas(img, 0), filter = 'enhance';
    const inset = () => { const w = src.width, hh = src.height, m = 0.04; return [{ x: w * m, y: hh * m }, { x: w * (1 - m), y: hh * m }, { x: w * (1 - m), y: hh * (1 - m) }, { x: w * m, y: hh * (1 - m) }]; };
    const auto = () => { try { return detectQuad(src); } catch { return null; } };
    let q = auto() || inset();
    const ov = h(`<div class="scanner"><div class="sc-bar"><button class="icon-btn" data-a="x">${icon('x')}</button><b>Adjust scan</b><span style="flex:1"></span><button class="icon-btn" data-a="auto" title="Auto detect">${icon('scan')}</button><button class="icon-btn" data-a="full" title="Whole photo">${icon('maximize')}</button><button class="icon-btn" data-a="rot" title="Rotate">${icon('rotate-cw')}</button></div>
      <div class="sc-stage"><div class="sc-box"><canvas class="sc-img"></canvas><svg class="sc-svg"><polygon></polygon></svg>${[0, 1, 2, 3].map(i => `<span class="sc-h" data-i="${i}"></span>`).join('')}</div></div>
      <p class="sc-hint">Drag the corners to the edges of the page</p>
      <div class="sc-filters">${FILTERS.map(([k, l]) => `<button data-f="${k}" class="${k === filter ? 'on' : ''}">${esc(l)}</button>`).join('')}</div>
      <div class="sc-actions"><button class="btn tonal" data-a="x">Cancel</button><button class="btn primary" data-a="ok">${icon('check', 'sm')} Done</button></div></div>`);
    document.body.appendChild(ov);
    const cv = ov.querySelector('.sc-img'), box = ov.querySelector('.sc-box'), poly = ov.querySelector('polygon'), hs = [...ov.querySelectorAll('.sc-h')], stage = ov.querySelector('.sc-stage');
    let k = 1;
    const layout = () => {
      const r = stage.getBoundingClientRect(); k = Math.min((r.width - 24) / src.width, (r.height - 24) / src.height);
      const w = Math.round(src.width * k), hh = Math.round(src.height * k);
      box.style.width = w + 'px'; box.style.height = hh + 'px';
      cv.width = w; cv.height = hh; cv.getContext('2d').drawImage(src, 0, 0, w, hh);
      ov.querySelector('svg').setAttribute('viewBox', `0 0 ${w} ${hh}`); draw();
    };
    const draw = () => { poly.setAttribute('points', q.map(p => `${p.x * k},${p.y * k}`).join(' ')); hs.forEach((e, i) => { e.style.left = q[i].x * k + 'px'; e.style.top = q[i].y * k + 'px'; }); };
    let drag = -1;
    box.addEventListener('pointerdown', (e) => {
      const r = box.getBoundingClientRect(), x = (e.clientX - r.left) / k, y = (e.clientY - r.top) / k;
      let best = -1, bd = 60 / k; q.forEach((p, i) => { const dd = Math.hypot(p.x - x, p.y - y); if (dd < bd) { bd = dd; best = i; } });
      if (best < 0) return; drag = best; box.setPointerCapture(e.pointerId); hs[best].classList.add('on'); e.preventDefault();
    });
    box.addEventListener('pointermove', (e) => { if (drag < 0) return; const r = box.getBoundingClientRect(); q[drag] = { x: Math.max(0, Math.min(src.width, (e.clientX - r.left) / k)), y: Math.max(0, Math.min(src.height, (e.clientY - r.top) / k)) }; draw(); });
    const up = () => { if (drag >= 0) hs[drag].classList.remove('on'); drag = -1; };
    box.addEventListener('pointerup', up); box.addEventListener('pointercancel', up);
    const close = (v) => { removeEventListener('resize', layout); ov.remove(); resolve(v); };
    ov.querySelectorAll('[data-a=x]').forEach(b => b.onclick = () => close(null));
    ov.querySelector('[data-a=rot]').onclick = () => { rot = (rot + 90) % 360; src = toCanvas(img, rot); q = auto() || inset(); layout(); };
    ov.querySelector('[data-a=auto]').onclick = () => { const r = auto(); if (r) { q = r; draw(); toast('Page edges detected'); } else toast('Could not find the page — drag the corners'); };
    ov.querySelector('[data-a=full]').onclick = () => { const w = src.width, hh = src.height; q = [{ x: 0, y: 0 }, { x: w, y: 0 }, { x: w, y: hh }, { x: 0, y: hh }]; draw(); };
    ov.querySelectorAll('[data-f]').forEach(b => b.onclick = () => { filter = b.dataset.f; ov.querySelectorAll('[data-f]').forEach(x => x.classList.toggle('on', x === b)); });
    ov.querySelector('[data-a=ok]').onclick = async () => {
      ov.querySelector('[data-a=ok]').disabled = true; ov.classList.add('busy');
      await new Promise(r => setTimeout(r, 30));
      const outC = applyFilter(warp(src, q), filter);
      const blob = await new Promise(r => outC.toBlob(r, 'image/jpeg', 0.9));
      const name = (file.name || 'Scan').replace(/\.[^.]+$/, '') + '.jpg';
      close(new File([blob], name, { type: 'image/jpeg' }));
    };
    addEventListener('resize', layout);
    requestAnimationFrame(layout);
  });
}
