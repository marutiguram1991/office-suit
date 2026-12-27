// Everyday utilities: QR maker (incl. UPI), QR/barcode scanner, passport photos,
// photo collage, GST calculator and EMI / loan calculator. Everything runs on the phone.
import { icon, h, esc, toast, haptic } from '../core/ui.js';
import { pickFiles, ACCEPT, saveToDevice, shareFile, fmtSize } from '../core/io.js';
import { checkSvg, countUp } from '../core/motion.js';

const app = () => document.getElementById('app');
const inr = (v) => '₹' + (Math.round(v * 100) / 100).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const toBlob = (c, type = 'image/png', q = 0.92) => new Promise(r => c.toBlob(r, type, q));
const loadImg = (file) => new Promise((res, rej) => { const u = URL.createObjectURL(file); const i = new Image(); i.onload = () => res(i); i.onerror = () => rej(new Error('Cannot read this image')); i.src = u; });

function page(title, desc) {
  const root = h(`<div class="editor util"><div class="appbar"><button class="icon-btn back">${icon('arrow-left')}</button><div class="title">${esc(title)}</div></div><div class="screen"><div class="tool-screen"><p class="hint">${esc(desc)}</p><div class="u-body"></div><div class="result"></div></div></div></div>`);
  app().innerHTML = ''; app().appendChild(root);
  root.querySelector('.back').onclick = () => window.__om.renderShell();
  return { root, body: root.querySelector('.u-body'), result: root.querySelector('.result') };
}
function resultCard(host, blob, name, preview) {
  host.innerHTML = '';
  const c = h(`<div class="result-card">${preview ? `<img class="u-prev" src="${preview}">` : `<div class="rc-check">${checkSvg(58)}</div>`}<div style="font-weight:700;margin-top:8px;word-break:break-word">${esc(name)}</div><div style="color:var(--muted);font-size:13px;margin-top:4px">${fmtSize(blob.size)}</div><div class="row"></div></div>`);
  const row = c.querySelector('.row');
  const btn = (label, ic, fn, k = 'tonal') => { const b = h(`<button class="btn ${k}">${icon(ic, 'sm')} ${label}</button>`); b.onclick = () => fn().catch(e => toast(e.message)); row.appendChild(b); };
  btn('Save to phone', 'download', async () => { const s = await saveToDevice(blob, name); toast(`Saved to ${s.where}/${s.name}`); }, 'primary');
  btn('Share', 'share-2', () => shareFile(blob, name));
  host.appendChild(c); c.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
}
const field = (label, inner) => `<label class="field"><span>${esc(label)}</span>${inner}</label>`;
const seg = (name, opts, val) => `<div class="u-seg" data-seg="${name}">${opts.map(([v, l]) => `<button data-v="${esc(v)}" class="${String(v) === String(val) ? 'on' : ''}">${esc(l)}</button>`).join('')}</div>`;
function bindSeg(root, name, onChange) {
  const el = root.querySelector(`[data-seg="${name}"]`);
  el.querySelectorAll('button').forEach(b => b.onclick = () => { el.querySelectorAll('button').forEach(x => x.classList.toggle('on', x === b)); onChange(b.dataset.v); });
}

/* ---------------- QR code maker ---------------- */
async function qrMaker() {
  const QR = (await import('qrcode')).default;
  const { body, result } = page('QR code maker', 'Make a QR code for a link, text, WiFi, contact or a UPI payment. Anyone can scan it with their phone camera.');
  let type = 'url';
  const forms = {
    url: field('Link or text', '<textarea rows="3" data-k="text" placeholder="https://…"></textarea>'),
    wifi: field('WiFi name (SSID)', '<input data-k="ssid">') + field('Password', '<input data-k="pass">') + field('Security', '<select data-k="sec"><option>WPA</option><option>WEP</option><option value="nopass">None</option></select>'),
    contact: field('Name', '<input data-k="name">') + field('Phone', '<input data-k="tel" type="tel">') + field('Email', '<input data-k="email" type="email">') + field('Company', '<input data-k="org">'),
    upi: field('UPI ID', '<input data-k="pa" placeholder="name@bank">') + field('Payee name', '<input data-k="pn">') + field('Amount (optional)', '<input data-k="am" type="number" min="0" step="0.01">') + field('Note (optional)', '<input data-k="tn">'),
  };
  body.innerHTML = `${seg('type', [['url', 'Link / Text'], ['upi', 'UPI pay'], ['wifi', 'WiFi'], ['contact', 'Contact']], type)}<div class="u-form"></div>
    <div class="u-row">${field('Color', '<input type="color" data-k="fg" value="#111111">')}${field('Size', '<select data-k="size"><option value="512">Small</option><option value="1024" selected>Medium</option><option value="2048">Large</option></select>')}</div>
    <div class="u-qr"><canvas></canvas><div class="u-qr-empty">${icon('qr-code')}<span>Fill the details to see your QR code</span></div></div>
    <button class="btn primary block" data-a="go">${icon('download', 'sm')} Save QR code</button>`;
  const fm = body.querySelector('.u-form'), cv = body.querySelector('.u-qr canvas'), empty = body.querySelector('.u-qr-empty');
  const val = (k) => (body.querySelector(`[data-k="${k}"]`)?.value || '').trim();
  const esc2 = (s) => s.replace(/([\\;,:"])/g, '\\$1');
  const payload = () => {
    if (type === 'url') return val('text');
    if (type === 'wifi') return val('ssid') ? `WIFI:T:${val('sec')};S:${esc2(val('ssid'))};P:${esc2(val('pass'))};;` : '';
    if (type === 'contact') return val('name') || val('tel') ? `BEGIN:VCARD\nVERSION:3.0\nFN:${val('name')}\nTEL:${val('tel')}\nEMAIL:${val('email')}\nORG:${val('org')}\nEND:VCARD` : '';
    if (type === 'upi') { if (!/^[\w.\-]+@[\w.\-]+$/.test(val('pa'))) return ''; const q = new URLSearchParams({ pa: val('pa'), pn: val('pn') || val('pa'), cu: 'INR' }); if (+val('am') > 0) q.set('am', (+val('am')).toFixed(2)); if (val('tn')) q.set('tn', val('tn')); return 'upi://pay?' + q.toString(); }
    return '';
  };
  let t;
  const draw = () => { clearTimeout(t); t = setTimeout(async () => {
    const p = payload(); empty.style.display = p ? 'none' : ''; cv.style.display = p ? '' : 'none'; if (!p) return;
    await QR.toCanvas(cv, p, { width: 260, margin: 2, errorCorrectionLevel: 'M', color: { dark: val('fg') || '#111111', light: '#ffffff' } });
  }, 150); };
  const showForm = () => { fm.innerHTML = forms[type]; fm.querySelectorAll('input,textarea,select').forEach(i => i.oninput = draw); draw(); };
  bindSeg(body, 'type', (v) => { type = v; showForm(); });
  body.querySelectorAll('.u-row [data-k]').forEach(i => i.oninput = draw);
  showForm();
  body.querySelector('[data-a=go]').onclick = async () => {
    const p = payload(); if (!p) return toast(type === 'upi' ? 'Enter a valid UPI ID, like name@bank' : 'Fill the details first');
    const big = document.createElement('canvas'), size = +val('size') || 1024;
    await QR.toCanvas(big, p, { width: size, margin: 3, errorCorrectionLevel: 'M', color: { dark: val('fg') || '#111111', light: '#ffffff' } });
    let out = big;
    if (type === 'upi') { // add a caption with the payee for a printable payment card
      out = document.createElement('canvas'); out.width = size; out.height = size + Math.round(size * 0.16);
      const g = out.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, out.width, out.height); g.drawImage(big, 0, 0);
      g.fillStyle = '#111'; g.textAlign = 'center'; g.font = `700 ${Math.round(size * 0.05)}px sans-serif`; g.fillText(val('pn') || val('pa'), size / 2, size + size * 0.06);
      g.font = `${Math.round(size * 0.035)}px sans-serif`; g.fillStyle = '#555'; g.fillText(`${val('pa')}${+val('am') > 0 ? '  ·  ' + inr(+val('am')) : ''}`, size / 2, size + size * 0.12);
    }
    const blob = await toBlob(out); resultCard(result, blob, `QR-${type}-${Date.now() % 100000}.png`, out.toDataURL());
  };
}

/* ---------------- QR / barcode scanner ---------------- */
async function qrScan() {
  const { body, result } = page('Scan QR / Barcode', 'Take a photo of a QR code or barcode, or pick a picture from your gallery.');
  body.innerHTML = `<div class="u-two"><button class="btn primary" data-a="cam">${icon('camera', 'sm')} Take photo</button><button class="btn tonal" data-a="pick">${icon('image', 'sm')} From gallery</button></div>`;
  const decode = async (file) => {
    const img = await loadImg(file);
    const s = Math.min(1, 1600 / Math.max(img.width, img.height)), c = document.createElement('canvas');
    c.width = Math.round(img.width * s); c.height = Math.round(img.height * s); const g = c.getContext('2d', { willReadFrequently: true }); g.drawImage(img, 0, 0, c.width, c.height);
    let text = null, fmt = 'QR code';
    if ('BarcodeDetector' in window) { try { const d = new window.BarcodeDetector(); const r = await d.detect(c); if (r[0]) { text = r[0].rawValue; fmt = r[0].format.replace(/_/g, ' ').toUpperCase(); } } catch { /* fall back */ } }
    if (!text) { const jsQR = (await import('jsqr')).default; const id = g.getImageData(0, 0, c.width, c.height); const r = jsQR(id.data, c.width, c.height, { inversionAttempts: 'attemptBoth' }); if (r) text = r.data; }
    show(text, fmt, c.toDataURL('image/jpeg', 0.7));
  };
  const show = (text, fmt, prev) => {
    result.innerHTML = '';
    if (text == null) { result.appendChild(h(`<div class="result-card"><img class="u-prev" src="${prev}"><p style="margin:10px 0 0"><b>No code found.</b><br><span style="color:var(--muted);font-size:13px">Move closer, keep the code flat and well lit, and try again.</span></p></div>`)); return; }
    const isUrl = /^https?:\/\//i.test(text), isUpi = /^upi:\/\//i.test(text), isWifi = /^WIFI:/i.test(text), isTel = /^tel:/i.test(text);
    let pretty = esc(text);
    if (isUpi) { try { const q = new URL(text.replace(/^upi:/i, 'http:')).searchParams; pretty = `<b>${esc(q.get('pn') || '')}</b><br>${esc(q.get('pa') || '')}${q.get('am') ? `<br>Amount: ${inr(+q.get('am'))}` : ''}`; } catch {} }
    if (isWifi) { const m = (k) => (new RegExp(k + ':((?:\\\\.|[^;])*)').exec(text) || [])[1] || ''; pretty = `WiFi: <b>${esc(m('S'))}</b><br>Password: <b>${esc(m('P') || '—')}</b>`; }
    const c = h(`<div class="result-card u-scan"><div class="u-scan-k">${esc(fmt)}${isUpi ? ' · UPI payment' : isWifi ? ' · WiFi' : isUrl ? ' · Link' : ''}</div><div class="u-scan-v">${pretty}</div><div class="row"></div></div>`);
    const row = c.querySelector('.row');
    const btn = (l, ic, fn, k = 'tonal') => { const b = h(`<button class="btn ${k}">${icon(ic, 'sm')} ${l}</button>`); b.onclick = fn; row.appendChild(b); };
    if (isUrl || isUpi || isTel) btn(isUpi ? 'Pay with UPI app' : 'Open', 'external-link', () => window.open(text, '_system'), 'primary');
    btn('Copy', 'copy', async () => { const v = isWifi ? ((/P:((?:\\.|[^;])*)/.exec(text) || [])[1] || text) : text; try { await navigator.clipboard.writeText(v); toast('Copied'); } catch { toast(v); } });
    btn('Share', 'share-2', () => navigator.share ? navigator.share({ text }).catch(() => {}) : toast('Sharing is not available'));
    result.appendChild(c);
  };
  const run = (f) => f && decode(f).catch(e => toast(e.message));
  body.querySelector('[data-a=cam]').onclick = () => { const i = document.createElement('input'); i.type = 'file'; i.accept = 'image/*'; i.capture = 'environment'; i.onchange = () => run(i.files[0]); i.click(); };
  body.querySelector('[data-a=pick]').onclick = async () => run((await pickFiles(ACCEPT.image))[0]);
}

/* ---------------- Passport photo maker ---------------- */
const PHOTO_SIZES = { in: ['India passport / visa (35×45 mm)', 35, 45], pan: ['PAN card (25×35 mm)', 25, 35], stamp: ['Stamp size (20×25 mm)', 20, 25], us: ['US / OCI (2×2 in)', 50.8, 50.8], sq: ['Square (35×35 mm)', 35, 35] };
const SHEETS = { '4x6': ['4×6 in photo paper', 152.4, 101.6], a4: ['A4 paper', 210, 297] };
async function passport() {
  const { body, result } = page('Passport photo maker', 'Pick a photo with your face clearly visible on a plain background. Drag and pinch to fit the face in the frame, then print the sheet at any photo studio or at home.');
  body.innerHTML = `<button class="btn primary block" data-a="pick">${icon('image', 'sm')} Choose photo</button>
    <div class="u-pp" hidden><div class="u-pp-stage"><img><div class="u-pp-guide"><i></i></div></div><p class="hint" style="text-align:center;margin:6px 0">Drag to move · Pinch or use the slider to zoom</p>
    <input type="range" min="1" max="4" step="0.01" value="1" data-k="zoom">
    ${field('Photo size', `<select data-k="size">${Object.entries(PHOTO_SIZES).map(([k, [l]]) => `<option value="${k}">${l}</option>`).join('')}</select>`)}
    <div class="u-row">${field('Paper', `<select data-k="sheet">${Object.entries(SHEETS).map(([k, [l]]) => `<option value="${k}">${l}</option>`).join('')}</select>`)}${field('Border', '<select data-k="border"><option value="1">Thin cut line</option><option value="0">None</option></select>')}</div>
    <button class="btn primary block" data-a="go">${icon('printer', 'sm')} Make photo sheet</button></div>`;
  const pp = body.querySelector('.u-pp'), stage = body.querySelector('.u-pp-stage'), im = stage.querySelector('img'), zoomEl = body.querySelector('[data-k=zoom]');
  let img = null, z = 1, ox = 0, oy = 0;
  const dims = () => PHOTO_SIZES[body.querySelector('[data-k=size]').value];
  const fit = () => { const [, w, hh] = dims(); const W = stage.clientWidth; stage.style.height = Math.round(W * hh / w) + 'px'; place(); };
  const base = () => { const W = stage.clientWidth, H = stage.clientHeight; return Math.max(W / img.width, H / img.height); };
  const clamp = () => { const W = stage.clientWidth, H = stage.clientHeight, s = base() * z; ox = Math.min(0, Math.max(W - img.width * s, ox)); oy = Math.min(0, Math.max(H - img.height * s, oy)); };
  const place = () => { if (!img) return; clamp(); const s = base() * z; im.style.width = img.width * s + 'px'; im.style.transform = `translate(${ox}px,${oy}px)`; };
  const pts = new Map(); let pinch = null;
  stage.addEventListener('pointerdown', (e) => { stage.setPointerCapture(e.pointerId); pts.set(e.pointerId, [e.clientX, e.clientY]); if (pts.size === 2) { const [a, b] = [...pts.values()]; pinch = { d: Math.hypot(a[0] - b[0], a[1] - b[1]), z }; } });
  stage.addEventListener('pointermove', (e) => {
    const p = pts.get(e.pointerId); if (!p) return;
    if (pts.size === 2 && pinch) { pts.set(e.pointerId, [e.clientX, e.clientY]); const [a, b] = [...pts.values()]; const nz = Math.max(1, Math.min(4, pinch.z * Math.hypot(a[0] - b[0], a[1] - b[1]) / pinch.d)); const W = stage.clientWidth / 2, H = stage.clientHeight / 2; ox = W - (W - ox) * nz / z; oy = H - (H - oy) * nz / z; z = nz; zoomEl.value = z; place(); return; }
    ox += e.clientX - p[0]; oy += e.clientY - p[1]; pts.set(e.pointerId, [e.clientX, e.clientY]); place();
  });
  const up = (e) => { pts.delete(e.pointerId); if (pts.size < 2) pinch = null; };
  stage.addEventListener('pointerup', up); stage.addEventListener('pointercancel', up);
  zoomEl.oninput = () => { const nz = +zoomEl.value, W = stage.clientWidth / 2, H = stage.clientHeight / 2; ox = W - (W - ox) * nz / z; oy = H - (H - oy) * nz / z; z = nz; place(); };
  body.querySelector('[data-k=size]').onchange = fit;
  body.querySelector('[data-a=pick]').onclick = async () => {
    const [f] = await pickFiles(ACCEPT.image); if (!f) return;
    img = await loadImg(f); im.src = img.src; pp.hidden = false; z = 1; zoomEl.value = 1;
    requestAnimationFrame(() => { fit(); const W = stage.clientWidth, H = stage.clientHeight, s = base(); ox = (W - img.width * s) / 2; oy = (H - img.height * s) / 2; place(); });
  };
  body.querySelector('[data-a=go]').onclick = async () => {
    if (!img) return toast('Choose a photo first');
    const [, mw, mh] = dims(), [sname, sw, sh] = SHEETS[body.querySelector('[data-k=sheet]').value], border = body.querySelector('[data-k=border]').value === '1';
    const DPI = 300, mm = (v) => Math.round(v / 25.4 * DPI);
    // the crop shown in the frame → a 300-dpi photo
    const pw = mm(mw), ph = mm(mh), s = base() * z, W = stage.clientWidth;
    const one = document.createElement('canvas'); one.width = pw; one.height = ph; const g1 = one.getContext('2d');
    const k = pw / W; g1.fillStyle = '#fff'; g1.fillRect(0, 0, pw, ph); g1.imageSmoothingQuality = 'high'; g1.drawImage(img, ox * k, oy * k, img.width * s * k, img.height * s * k);
    const gap = mm(2), margin = mm(2.5), fitN = (W, H) => [Math.floor((W - 2 * margin + gap) / (pw + gap)), Math.floor((H - 2 * margin + gap) / (ph + gap))];
    // use the paper the way round that fits more photos
    const [aw, ah] = [mm(sw), mm(sh)], A = fitN(aw, ah), B = fitN(ah, aw), useB = B[0] * B[1] > A[0] * A[1];
    const sheet = document.createElement('canvas'); sheet.width = useB ? ah : aw; sheet.height = useB ? aw : ah;
    const g = sheet.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, sheet.width, sheet.height);
    const [cols, rows] = useB ? B : A;
    const x0 = (sheet.width - (cols * pw + (cols - 1) * gap)) / 2, y0 = (sheet.height - (rows * ph + (rows - 1) * gap)) / 2;
    for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) { const x = x0 + c * (pw + gap), y = y0 + r * (ph + gap); g.drawImage(one, x, y); if (border) { g.strokeStyle = '#bbb'; g.lineWidth = 2; g.strokeRect(x - 1, y - 1, pw + 2, ph + 2); } }
    const blob = await toBlob(sheet, 'image/jpeg', 0.95);
    resultCard(result, blob, `Passport-photos-${cols * rows}.jpg`, sheet.toDataURL('image/jpeg', 0.6));
    toast(`${cols * rows} photos on ${sname}`);
  };
}

/* ---------------- Photo collage ---------------- */
const LAYOUTS = { auto: 'Auto grid', row: 'Side by side', col: 'One above another', big: 'One big + small' };
async function collage() {
  const { body, result } = page('Photo collage', 'Put 2 to 9 photos together in one picture — great for WhatsApp, Instagram or before/after.');
  let photos = [];
  body.innerHTML = `<button class="btn primary block" data-a="pick">${icon('images', 'sm')} Choose photos</button><div class="u-thumbs"></div>
    <div class="u-cl" hidden>${seg('layout', Object.entries(LAYOUTS), 'auto')}
    <div class="u-row">${field('Shape', '<select data-k="ratio"><option value="1">Square 1:1</option><option value="0.8">Portrait 4:5</option><option value="0.5625">Story 9:16</option><option value="1.7778">Wide 16:9</option></select>')}${field('Spacing', '<input type="range" min="0" max="40" value="12" data-k="gap">')}</div>
    <div class="u-row">${field('Background', '<input type="color" value="#ffffff" data-k="bg">')}${field('Corners', '<input type="range" min="0" max="60" value="16" data-k="rad">')}</div>
    <canvas class="u-cv"></canvas><button class="btn primary block" data-a="go">${icon('download', 'sm')} Save collage</button></div>`;
  let layout = 'auto';
  const v = (k) => body.querySelector(`[data-k="${k}"]`).value;
  const cells = (n, W, H, g) => {
    const R = (x, y, w, hh) => ({ x, y, w, h: hh });
    if (layout === 'row') { const w = (W - g * (n + 1)) / n; return Array.from({ length: n }, (_, i) => R(g + i * (w + g), g, w, H - 2 * g)); }
    if (layout === 'col') { const hh = (H - g * (n + 1)) / n; return Array.from({ length: n }, (_, i) => R(g, g + i * (hh + g), W - 2 * g, hh)); }
    if (layout === 'big' && n > 1) { const bigH = (H - 3 * g) * 0.62, m = n - 1, w = (W - g * (m + 1)) / m, sh = H - 3 * g - bigH; return [R(g, g, W - 2 * g, bigH), ...Array.from({ length: m }, (_, i) => R(g + i * (w + g), 2 * g + bigH, w, sh))]; }
    const cols = Math.ceil(Math.sqrt(n)), rows = Math.ceil(n / cols), out = [];
    const ch = (H - g * (rows + 1)) / rows;
    for (let r = 0; r < rows; r++) { const inRow = r === rows - 1 ? n - cols * (rows - 1) : cols, cw = (W - g * (inRow + 1)) / inRow; for (let c = 0; c < inRow; c++) out.push(R(g + c * (cw + g), g + r * (ch + g), cw, ch)); }
    return out;
  };
  const render = (cv, W) => {
    const H = Math.round(W / +v('ratio')), g = +v('gap') * W / 1000, rad = +v('rad') * W / 1000;
    cv.width = W; cv.height = H; const x = cv.getContext('2d'); x.fillStyle = v('bg'); x.fillRect(0, 0, W, H);
    cells(photos.length, W, H, g).forEach((c, i) => {
      const im = photos[i], s = Math.max(c.w / im.width, c.h / im.height), sw = c.w / s, sh = c.h / s;
      x.save(); x.beginPath(); x.roundRect ? x.roundRect(c.x, c.y, c.w, c.h, rad) : x.rect(c.x, c.y, c.w, c.h); x.clip();
      x.drawImage(im, (im.width - sw) / 2, (im.height - sh) / 2, sw, sh, c.x, c.y, c.w, c.h); x.restore();
    });
  };
  const cv = body.querySelector('.u-cv'), draw = () => photos.length && render(cv, 700);
  bindSeg(body, 'layout', (l) => { layout = l; draw(); });
  body.querySelectorAll('.u-cl [data-k]').forEach(i => i.oninput = draw);
  body.querySelector('[data-a=pick]').onclick = async () => {
    const fs = await pickFiles(ACCEPT.image, true); if (!fs.length) return;
    const before = photos.length;
    photos = photos.concat(await Promise.all(fs.map(loadImg))).slice(0, 9);
    if (before + fs.length > 9) toast('Up to 9 photos');
    thumbs();
  };
  const thumbs = () => {
    body.querySelector('.u-thumbs').innerHTML = photos.map((p, i) => `<span><img src="${p.src}"><button data-rm="${i}">${icon('x', 'sm')}</button></span>`).join('');
    body.querySelectorAll('[data-rm]').forEach(b => b.onclick = () => { photos.splice(+b.dataset.rm, 1); thumbs(); });
    body.querySelector('.u-cl').hidden = photos.length < 1;
    body.querySelector('[data-a=pick]').innerHTML = `${icon(photos.length ? 'plus' : 'images', 'sm')} ${photos.length ? 'Add more photos' : 'Choose photos'}`;
    draw();
  };
  body.querySelector('[data-a=go]').onclick = async () => {
    if (photos.length < 2) return toast('Choose at least 2 photos');
    const out = document.createElement('canvas'); render(out, 2160);
    resultCard(result, await toBlob(out, 'image/jpeg', 0.92), `Collage-${Date.now() % 100000}.jpg`, out.toDataURL('image/jpeg', 0.5));
  };
}

/* ---------------- GST calculator ---------------- */
async function gst() {
  const { body } = page('GST calculator', 'Add GST to a price, or find the GST inside a price that already includes it.');
  body.innerHTML = `${field('Amount (₹)', '<input type="number" inputmode="decimal" data-k="amt" placeholder="0.00">')}
    <div class="field"><span>GST rate</span>${seg('rate', [[0, '0%'], [3, '3%'], [5, '5%'], [12, '12%'], [18, '18%'], [28, '28%']], 18)}</div>
    <div class="field"><span>The amount is</span>${seg('mode', [['ex', 'Without GST'], ['inc', 'With GST included']], 'ex')}</div>
    <div class="field"><span>Supply</span>${seg('sup', [['intra', 'Same state (CGST + SGST)'], ['inter', 'Other state (IGST)']], 'intra')}</div>
    <div class="u-calc"></div><div class="u-two"><button class="btn tonal" data-a="copy">${icon('copy', 'sm')} Copy</button><button class="btn tonal" data-a="share">${icon('share-2', 'sm')} Share</button></div>`;
  let rate = 18, mode = 'ex', sup = 'intra', text = '';
  const out = body.querySelector('.u-calc');
  const calc = () => {
    const a = +body.querySelector('[data-k=amt]').value || 0;
    const base = mode === 'ex' ? a : a * 100 / (100 + rate), tax = base * rate / 100, total = base + tax;
    const rows = [['Amount before GST', inr(base)], ...(sup === 'intra' ? [[`CGST (${rate / 2}%)`, inr(tax / 2)], [`SGST (${rate / 2}%)`, inr(tax / 2)]] : [[`IGST (${rate}%)`, inr(tax)]]), ['Total GST', inr(tax)]];
    out.innerHTML = `<div class="u-total"><span>Total amount</span><b>${inr(total)}</b></div>${rows.map(([k, v]) => `<div class="u-line"><span>${k}</span><b>${v}</b></div>`).join('')}`;
    text = rows.concat([['Total amount', inr(total)]]).map(r => r.join(': ')).join('\n');
  };
  body.querySelector('[data-k=amt]').oninput = calc;
  bindSeg(body, 'rate', (v) => { rate = +v; calc(); }); bindSeg(body, 'mode', (v) => { mode = v; calc(); }); bindSeg(body, 'sup', (v) => { sup = v; calc(); });
  body.querySelector('[data-a=copy]').onclick = async () => { try { await navigator.clipboard.writeText(text); toast('Copied'); } catch { toast(text); } };
  body.querySelector('[data-a=share]').onclick = () => navigator.share ? navigator.share({ text }).catch(() => {}) : toast('Sharing is not available');
  calc(); setTimeout(() => body.querySelector('[data-k=amt]').focus(), 300);
}

/* ---------------- EMI / loan calculator ---------------- */
async function emi() {
  const { body } = page('EMI / Loan calculator', 'Find your monthly EMI, total interest, and the full repayment schedule. Open the schedule in Excel to keep or share it.');
  body.innerHTML = `${field('Loan amount (₹)', '<input type="number" inputmode="decimal" data-k="p" value="500000">')}
    <div class="u-row">${field('Interest rate (% per year)', '<input type="number" inputmode="decimal" step="0.05" data-k="r" value="9.5">')}${field('Tenure', '<input type="number" inputmode="numeric" data-k="n" value="5">')}</div>
    ${seg('unit', [['y', 'Years'], ['m', 'Months']], 'y')}
    <div class="u-calc"></div><div class="u-donut"></div>
    <button class="btn primary block" data-a="xl">${icon('table', 'sm')} Open schedule in Excel</button>`;
  let unit = 'y', last = null;
  const out = body.querySelector('.u-calc'), donut = body.querySelector('.u-donut');
  const calc = () => {
    const P = +body.querySelector('[data-k=p]').value || 0, R = (+body.querySelector('[data-k=r]').value || 0) / 1200, N = Math.round((+body.querySelector('[data-k=n]').value || 0) * (unit === 'y' ? 12 : 1));
    if (!P || !N) { out.innerHTML = ''; donut.innerHTML = ''; last = null; return; }
    const E = R ? P * R * (1 + R) ** N / ((1 + R) ** N - 1) : P / N, total = E * N, int = total - P;
    last = { P, R, N, E };
    out.innerHTML = `<div class="u-total"><span>Monthly EMI</span><b>${inr(E)}</b></div><div class="u-line"><span>Principal</span><b>${inr(P)}</b></div><div class="u-line"><span>Total interest</span><b>${inr(int)}</b></div><div class="u-line"><span>Total payment (${N} months)</span><b>${inr(total)}</b></div>`;
    const pct = total ? P / total : 1, C = 2 * Math.PI * 42;
    donut.innerHTML = `<svg viewBox="0 0 100 100" width="132" height="132"><circle cx="50" cy="50" r="42" fill="none" stroke="#F59E0B" stroke-width="14"/><circle cx="50" cy="50" r="42" fill="none" stroke="var(--brand)" stroke-width="14" stroke-dasharray="${C * pct} ${C}" transform="rotate(-90 50 50)" style="transition:stroke-dasharray .5s"/></svg><div><p><i style="background:var(--brand)"></i>Principal ${Math.round(pct * 100)}%</p><p><i style="background:#F59E0B"></i>Interest ${100 - Math.round(pct * 100)}%</p></div>`;
  };
  body.querySelectorAll('[data-k]').forEach(i => i.oninput = calc);
  bindSeg(body, 'unit', (v) => { unit = v; calc(); });
  body.querySelector('[data-a=xl]').onclick = () => {
    if (!last) return toast('Enter the loan details first');
    const { P, R, N, E } = last; let bal = P; const rows = [['Loan repayment schedule'], ['Loan amount', P], ['Interest rate (% / year)', R * 1200], ['Months', N], ['Monthly EMI', Math.round(E * 100) / 100], [], ['Month', 'EMI', 'Principal', 'Interest', 'Balance']];
    for (let m = 1; m <= N; m++) { const i = bal * R, pr = E - i; bal = Math.max(0, bal - pr); rows.push([m, Math.round(E * 100) / 100, Math.round(pr * 100) / 100, Math.round(i * 100) / 100, Math.round(bal * 100) / 100]); }
    rows.push([], ['Total', `=SUM(B8:B${7 + N})`, `=SUM(C8:C${7 + N})`, `=SUM(D8:D${7 + N})`]);
    window.__om.openEditor('excel', { template: { rows, bold: [0, 6, 8 + N], fmt: { B: 'inr', C: 'inr', D: 'inr', E: 'inr' }, widths: { A: 170, B: 110, C: 110, D: 110, E: 120 } }, name: `Loan schedule ${Math.round(P / 1000)}k.xlsx` });
  };
  calc();
}

/* ---------------- Image resize & compress ---------------- */
const fmtKB = (b) => b < 1024 * 1024 ? Math.max(1, Math.round(b / 1024)) + ' KB' : (b / 1048576).toFixed(2) + ' MB';
async function encodeTo(img, w, h, type, q) {
  const c = document.createElement('canvas'); c.width = Math.max(1, Math.round(w)); c.height = Math.max(1, Math.round(h));
  const x = c.getContext('2d'); if (type === 'image/jpeg') { x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); }
  x.imageSmoothingQuality = 'high'; x.drawImage(img, 0, 0, c.width, c.height);
  return toBlob(c, type, q);
}
/** Smallest change that fits under `limit` bytes: first lower the quality, then the size. */
async function fitUnder(img, limit, type) {
  let w = img.naturalWidth, hh = img.naturalHeight, best = null;
  for (let pass = 0; pass < 12; pass++) {
    let lo = 0.3, hi = 0.95, ok = null;
    for (let i = 0; i < 7; i++) { const q = (lo + hi) / 2, b = await encodeTo(img, w, hh, type, q); if (b.size <= limit) { ok = b; lo = q; } else hi = q; }
    if (ok) return { blob: ok, w, h: hh };
    best = await encodeTo(img, w, hh, type, 0.3);
    const k = Math.max(0.5, Math.min(0.9, Math.sqrt(limit / best.size) * 0.95)); w *= k; hh *= k;
    if (w < 40 || hh < 40) break;
  }
  return { blob: best, w, h: hh };
}
async function imgResize() {
  const { body, result } = page('Resize & compress photo', 'Make photos smaller for forms and WhatsApp: set a size in KB (like under 50 KB), exact pixels, or a percentage. Several photos at once.');
  let mode = 'kb', fmt = 'image/jpeg', files = [];
  body.innerHTML = `<button class="btn tonal block" data-a="pick">${icon('images', 'sm')} Choose photos</button><div class="u-picked hint" style="margin:8px 0 4px"></div>
    ${seg('mode', [['kb', 'Size in KB'], ['px', 'Pixels'], ['pct', 'Percent']], mode)}
    <div class="u-mode"></div>
    ${seg('fmt', [['image/jpeg', 'JPG'], ['image/webp', 'WebP'], ['image/png', 'PNG']], fmt)}
    <button class="btn primary block" data-a="go" style="margin-top:12px">${icon('minimize-2', 'sm')} Resize</button>`;
  const modes = {
    kb: `<div class="u-chips">${[20, 50, 100, 200, 500].map(k => `<button data-kb="${k}">${k} KB</button>`).join('')}</div>${field('Maximum size (KB)', '<input type="number" inputmode="numeric" data-k="kb" value="100">')}`,
    px: `<div class="u-row">${field('Width (px)', '<input type="number" inputmode="numeric" data-k="w" placeholder="auto">')}${field('Height (px)', '<input type="number" inputmode="numeric" data-k="h" placeholder="auto">')}</div><p class="hint" style="margin:0">Leave one empty to keep the shape.</p>`,
    pct: field('Scale', '<input type="range" min="10" max="100" value="50" data-k="pct" style="width:100%">') + '<div class="u-pctv hint" style="margin:0">50%</div>',
  };
  const host = body.querySelector('.u-mode');
  const setMode = (m) => {
    mode = m; host.innerHTML = modes[m];
    host.querySelectorAll('[data-kb]').forEach(b => b.onclick = () => { host.querySelector('[data-k=kb]').value = b.dataset.kb; haptic(); });
    const r = host.querySelector('[data-k=pct]'); if (r) r.oninput = () => host.querySelector('.u-pctv').textContent = r.value + '%';
  };
  setMode(mode); bindSeg(body, 'mode', setMode); bindSeg(body, 'fmt', (v) => { fmt = v; });
  body.querySelector('[data-a=pick]').onclick = async () => {
    const got = await pickFiles(ACCEPT.image, true); if (!got?.length) return;
    files = got; body.querySelector('.u-picked').textContent = `${files.length} photo${files.length > 1 ? 's' : ''} · ${fmtKB(files.reduce((a, f) => a + f.size, 0))}`;
  };
  body.querySelector('[data-a=go]').onclick = async () => {
    if (!files.length) return toast('Choose photos first');
    const v = (k) => +(host.querySelector(`[data-k=${k}]`)?.value || 0);
    if (mode === 'kb' && !(v('kb') > 0)) return toast('Enter a size in KB');
    const type = mode === 'kb' && fmt === 'image/png' ? 'image/jpeg' : fmt, ext = { 'image/jpeg': 'jpg', 'image/webp': 'webp', 'image/png': 'png' }[type];
    result.innerHTML = `<div class="u-progress"><i></i></div>`; const bar = result.querySelector('.u-progress i');
    const out = [];
    for (let i = 0; i < files.length; i++) {
      const f = files[i], img = await loadImg(f), W = img.naturalWidth, H = img.naturalHeight; let r;
      if (mode === 'kb') r = await fitUnder(img, v('kb') * 1024, type);
      else {
        let w = W, hh = H;
        if (mode === 'pct') { w = W * v('pct') / 100; hh = H * v('pct') / 100; }
        else if (v('w') && v('h')) { w = v('w'); hh = v('h'); } else if (v('w')) { w = v('w'); hh = H * w / W; } else if (v('h')) { hh = v('h'); w = W * hh / H; }
        r = { blob: await encodeTo(img, w, hh, type, 0.88), w, h: hh };
      }
      out.push({ name: f.name.replace(/\.[^.]+$/, '') + '-small.' + ext, before: f.size, ...r, url: URL.createObjectURL(r.blob) });
      bar.style.width = ((i + 1) / files.length * 100) + '%';
    }
    if (mode === 'kb' && fmt === 'image/png') toast('PNG cannot be squeezed to a KB size, saved as JPG');
    if (out.length === 1) { const o = out[0]; resultCard(result, o.blob, o.name, o.url); result.querySelector('.result-card').insertAdjacentHTML('afterbegin', `<div class="u-save">${fmtKB(o.before)} → <b>${fmtKB(o.blob.size)}</b> · ${Math.round(o.w)}×${Math.round(o.h)}</div>`); haptic(12); return; }
    result.innerHTML = `<div class="u-list">${out.map((o, i) => `<div class="u-li"><img src="${o.url}"><div class="grow"><div class="u-nm">${esc(o.name)}</div><div class="hint" style="margin:0">${fmtKB(o.before)} → <b>${fmtKB(o.blob.size)}</b> · ${Math.round(o.w)}×${Math.round(o.h)}</div></div><button class="icon-btn" data-sh="${i}">${icon('share-2', 'sm')}</button></div>`).join('')}</div><button class="btn primary block" data-a="all">${icon('download', 'sm')} Save all ${out.length}</button>`;
    result.querySelectorAll('[data-sh]').forEach(b => b.onclick = () => { const o = out[+b.dataset.sh]; shareFile(o.blob, o.name).catch(e => toast(e.message)); });
    result.querySelector('[data-a=all]').onclick = async () => { try { for (const o of out) await saveToDevice(o.blob, o.name); toast(`Saved ${out.length} photos`); haptic(12); } catch (e) { toast(e.message); } };
    haptic(12);
  };
}

/* ---------------- Unit converter ---------------- */
const UNITS = {
  length: ['Length', 'ruler', { mm: ['Millimetre', 0.001], cm: ['Centimetre', 0.01], m: ['Metre', 1], km: ['Kilometre', 1000], in: ['Inch', 0.0254], ft: ['Foot', 0.3048], yd: ['Yard', 0.9144], mi: ['Mile', 1609.344] }, ['ft', 'm']],
  area: ['Area / Land', 'land-plot', { sqft: ['Square foot', 0.09290304], sqm: ['Square metre', 1], sqyd: ['Square yard (gaj)', 0.83612736], guntha: ['Guntha', 101.17141056], cent: ['Cent', 40.468564224], acre: ['Acre', 4046.8564224], ha: ['Hectare', 10000], sqkm: ['Square km', 1e6] }, ['guntha', 'sqft']],
  weight: ['Weight', 'weight', { mg: ['Milligram', 1e-6], g: ['Gram', 0.001], tola: ['Tola', 0.0116638], kg: ['Kilogram', 1], quintal: ['Quintal', 100], t: ['Tonne', 1000], oz: ['Ounce', 0.028349523125], lb: ['Pound', 0.45359237] }, ['tola', 'g']],
  volume: ['Volume', 'beaker', { ml: ['Millilitre', 0.001], l: ['Litre', 1], m3: ['Cubic metre', 1000], gal: ['Gallon (US)', 3.785411784], cup: ['Cup (US)', 0.2365882365], floz: ['Fluid ounce', 0.0295735295625] }, ['l', 'ml']],
  temp: ['Temperature', 'thermometer', { c: ['Celsius'], f: ['Fahrenheit'], k: ['Kelvin'] }, ['c', 'f']],
  speed: ['Speed', 'gauge', { kmh: ['km per hour', 1 / 3.6], ms: ['metre per second', 1], mph: ['miles per hour', 0.44704], kn: ['Knot', 0.514444] }, ['kmh', 'mph']],
  data: ['Data', 'hard-drive', { b: ['Byte', 1], kb: ['KB', 1024], mb: ['MB', 1048576], gb: ['GB', 1073741824], tb: ['TB', 1099511627776] }, ['mb', 'gb']],
  time: ['Time', 'clock', { s: ['Second', 1], min: ['Minute', 60], h: ['Hour', 3600], d: ['Day', 86400], wk: ['Week', 604800], yr: ['Year (365 d)', 31536000] }, ['h', 'min']],
};
const tempTo = (v, a, b) => { const c = a === 'c' ? v : a === 'f' ? (v - 32) * 5 / 9 : v - 273.15; return b === 'c' ? c : b === 'f' ? c * 9 / 5 + 32 : c + 273.15; };
const nice = (x) => !isFinite(x) ? '' : Math.abs(x) >= 1e9 || (Math.abs(x) < 1e-6 && x !== 0) ? x.toExponential(4) : (+x.toPrecision(10)).toLocaleString('en-IN', { maximumFractionDigits: 8 });
async function unitConv() {
  const { body } = page('Unit converter', 'Length, land area (guntha, acre, hectare), weight (tola, quintal), temperature and more. Type in either box.');
  let cat = 'length';
  body.innerHTML = `<div class="u-cats">${Object.entries(UNITS).map(([k, [l, ic]]) => `<button data-c="${k}" class="${k === cat ? 'on' : ''}">${icon(ic, 'sm')}<span>${l}</span></button>`).join('')}</div>
    <div class="u-conv"><div class="u-cvr"><input type="text" inputmode="decimal" data-s="a"><select data-u="a"></select></div>
    <button class="u-swap" aria-label="Swap">${icon('arrow-down-up')}</button>
    <div class="u-cvr"><input type="text" inputmode="decimal" data-s="b"><select data-u="b"></select></div></div><div class="u-calc u-all"></div>`;
  const ia = body.querySelector('[data-s=a]'), ib = body.querySelector('[data-s=b]'), ua = body.querySelector('[data-u=a]'), ub = body.querySelector('[data-u=b]'), all = body.querySelector('.u-all');
  const conv = (v, a, b) => cat === 'temp' ? tempTo(v, a, b) : v * UNITS[cat][2][a][1] / UNITS[cat][2][b][1];
  const num = (s) => parseFloat(String(s).replace(/,/g, ''));
  const run = (from) => {
    const [src, dst, us, ud] = from === 'a' ? [ia, ib, ua, ub] : [ib, ia, ub, ua];
    const v = num(src.value); dst.value = isNaN(v) ? '' : nice(conv(v, us.value, ud.value));
    const base = num(ia.value);
    all.innerHTML = isNaN(base) ? '' : Object.entries(UNITS[cat][2]).filter(([k]) => k !== ua.value).map(([k, [l]]) => `<div class="u-line"><span>${l}</span><b>${nice(conv(base, ua.value, k))}</b></div>`).join('');
  };
  const setCat = (c) => {
    cat = c; const u = UNITS[c][2], [d1, d2] = UNITS[c][3];
    const opts = Object.entries(u).map(([k, [l]]) => `<option value="${k}">${l}</option>`).join('');
    ua.innerHTML = opts; ub.innerHTML = opts; ua.value = d1; ub.value = d2; ia.value = '1'; run('a');
    body.querySelectorAll('[data-c]').forEach(b => b.classList.toggle('on', b.dataset.c === c));
  };
  body.querySelectorAll('[data-c]').forEach(b => b.onclick = () => { haptic(); setCat(b.dataset.c); });
  ia.oninput = () => run('a'); ib.oninput = () => run('b'); ua.onchange = () => run('a'); ub.onchange = () => run('a');
  const sw = body.querySelector('.u-swap');
  sw.onclick = () => { haptic(); const t = ua.value; ua.value = ub.value; ub.value = t; ia.value = ib.value; run('a'); sw.classList.remove('spin'); void sw.offsetWidth; sw.classList.add('spin'); };
  setCat(cat);
}

/* ---------------- Age & date calculator ---------------- */
const DAYN = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const iso = (d) => new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10);
const parseD = (s) => { const [y, m, d] = s.split('-').map(Number); return y ? new Date(y, m - 1, d) : null; };
function ymd(a, b) {
  let y = b.getFullYear() - a.getFullYear(), m = b.getMonth() - a.getMonth(), d = b.getDate() - a.getDate();
  if (d < 0) { m--; d += new Date(b.getFullYear(), b.getMonth(), 0).getDate(); }
  if (m < 0) { y--; m += 12; }
  return [y, m, d];
}
async function ageCalc() {
  const { body } = page('Age & date calculator', 'Exact age for forms, days between two dates, or a date after some days.');
  let mode = 'age';
  body.innerHTML = `${seg('mode', [['age', 'Age'], ['diff', 'Between dates'], ['add', 'Add days']], mode)}<div class="u-form"></div><div class="u-calc"></div>`;
  const fm = body.querySelector('.u-form'), out = body.querySelector('.u-calc'), today = iso(new Date());
  const forms = {
    age: field('Date of birth', `<input type="date" data-k="a" value="2000-01-01" max="${today}">`) + field('Age on', `<input type="date" data-k="b" value="${today}">`),
    diff: field('From', `<input type="date" data-k="a" value="${today}">`) + field('To', `<input type="date" data-k="b" value="${iso(new Date(Date.now() + 30 * 864e5))}">`),
    add: field('Start date', `<input type="date" data-k="a" value="${today}">`) + `<div class="u-row">${field('Days', '<input type="number" inputmode="numeric" data-k="n" value="90">')}${field('Add or subtract', '<select data-k="op"><option value="1">Add</option><option value="-1">Subtract</option></select>')}</div>`,
  };
  const v = (k) => fm.querySelector(`[data-k=${k}]`)?.value || '';
  const calc = () => {
    const a = parseD(v('a')); if (!a) { out.innerHTML = ''; return; }
    if (mode === 'add') { const n = +v('n') || 0, d = new Date(a); d.setDate(d.getDate() + n * +v('op')); out.innerHTML = `<div class="u-total"><span>Result date</span><b>${d.toLocaleDateString('en-IN', { day: 'numeric', month: 'long', year: 'numeric' })}</b></div><div class="u-line"><span>Day</span><b>${DAYN[d.getDay()]}</b></div>`; return; }
    let b = parseD(v('b')); if (!b) { out.innerHTML = ''; return; }
    const neg = b < a; const [p, q] = neg ? [b, a] : [a, b]; const [y, m, d] = ymd(p, q), days = Math.round((q - p) / 864e5);
    let html = `<div class="u-total"><span>${mode === 'age' ? 'Age' : 'Difference'}</span><b><em data-n="${y}">0</em> y <em data-n="${m}">0</em> m <em data-n="${d}">0</em> d</b></div>
      <div class="u-line"><span>Total months</span><b>${(y * 12 + m).toLocaleString('en-IN')}</b></div><div class="u-line"><span>Total weeks</span><b>${Math.floor(days / 7).toLocaleString('en-IN')} weeks ${days % 7} days</b></div><div class="u-line"><span>Total days</span><b>${days.toLocaleString('en-IN')}</b></div>`;
    if (mode === 'age' && !neg) {
      let nb = new Date(b.getFullYear(), a.getMonth(), a.getDate()); if (nb < b) nb = new Date(b.getFullYear() + 1, a.getMonth(), a.getDate());
      const left = Math.round((nb - b) / 864e5);
      html += `<div class="u-line"><span>Born on</span><b>${DAYN[a.getDay()]}</b></div><div class="u-line"><span>Next birthday</span><b>${left === 0 ? 'Today! 🎂' : `in ${left} days (${DAYN[nb.getDay()]})`}</b></div>`;
    }
    out.innerHTML = html; out.querySelectorAll('em[data-n]').forEach(e => countUp(e, +e.dataset.n, (x) => Math.round(x), 500));
  };
  const setMode = (m) => { mode = m; fm.innerHTML = forms[m]; fm.querySelectorAll('input,select').forEach(i => { i.oninput = calc; i.onchange = calc; }); calc(); };
  bindSeg(body, 'mode', setMode); setMode(mode);
}

/* ---------------- Percentage calculator ---------------- */
async function percentCalc() {
  const { body } = page('Percentage calculator', 'Percent of a number, marks percentage, increase or decrease, and discount price.');
  let mode = 'of';
  const M = {
    of: ['% of', [['x', 'Percent (%)', 15], ['y', 'Of number', 2000]], (x, y) => [['Result', nice(x * y / 100)], ['Remaining', nice(y - x * y / 100)]]],
    what: ['Marks %', [['x', 'Marks got / part', 412], ['y', 'Out of / total', 500]], (x, y) => [['Percentage', y ? nice(x / y * 100) + '%' : '']]],
    chg: ['Change', [['x', 'Old value', 80], ['y', 'New value', 100]], (x, y) => [[y >= x ? 'Increase' : 'Decrease', x ? nice(Math.abs(y - x) / x * 100) + '%' : ''], ['Difference', nice(y - x)]]],
    disc: ['Discount', [['x', 'Price (₹)', 1999], ['y', 'Discount (%)', 30]], (x, y) => [['You pay', inr(x * (1 - y / 100))], ['You save', inr(x * y / 100)]]],
  };
  body.innerHTML = `${seg('mode', Object.entries(M).map(([k, [l]]) => [k, l]), mode)}<div class="u-form"></div><div class="u-calc"></div>`;
  const fm = body.querySelector('.u-form'), out = body.querySelector('.u-calc');
  const calc = () => {
    const x = parseFloat(fm.querySelector('[data-k=x]').value), y = parseFloat(fm.querySelector('[data-k=y]').value);
    if (isNaN(x) || isNaN(y)) { out.innerHTML = ''; return; }
    const rows = M[mode][2](x, y); out.innerHTML = `<div class="u-total"><span>${rows[0][0]}</span><b>${rows[0][1]}</b></div>` + rows.slice(1).map(([k, v]) => `<div class="u-line"><span>${k}</span><b>${v}</b></div>`).join('');
  };
  const setMode = (m) => { mode = m; fm.innerHTML = `<div class="u-row">${M[m][1].map(([k, l, d]) => field(l, `<input type="number" inputmode="decimal" data-k="${k}" value="${d}">`)).join('')}</div>`; fm.querySelectorAll('input').forEach(i => i.oninput = calc); calc(); };
  bindSeg(body, 'mode', setMode); setMode(mode);
}

/* ---------------- Signature maker ---------------- */
async function signMaker() {
  const { body, result } = page('Signature maker', 'Sign with your finger and save a clean signature image with a transparent background, ready for forms and documents.');
  let color = '#111111', width = 3, strokes = [], cur = null;
  body.innerHTML = `<div class="u-sign"><canvas></canvas><div class="u-sign-line"></div><div class="u-sign-ph">Sign here</div></div>
    <div class="u-row" style="align-items:center">${seg('color', [['#111111', 'Black'], ['#1D3FBF', 'Blue'], ['#B91C1C', 'Red']], color)}${seg('w', [['2', 'Thin'], ['3', 'Medium'], ['5', 'Bold']], '3')}</div>
    <div class="u-row"><button class="btn tonal block" data-a="undo">${icon('undo-2', 'sm')} Undo</button><button class="btn tonal block" data-a="clear">${icon('eraser', 'sm')} Clear</button></div>
    <div class="u-row"><button class="btn primary block" data-a="png">${icon('download', 'sm')} Save PNG</button><button class="btn tonal block" data-a="jpg">${icon('image', 'sm')} White JPG</button></div>`;
  const box = body.querySelector('.u-sign'), cv = box.querySelector('canvas'), ph = box.querySelector('.u-sign-ph'), x = cv.getContext('2d');
  const dpr = Math.min(3, devicePixelRatio || 1);
  const size = () => { const r = box.getBoundingClientRect(); cv.width = r.width * dpr; cv.height = r.height * dpr; redraw(); };
  const seg2 = (ctx, s, k = 1) => { // smooth curve through the points, thinner when the finger moves fast
    ctx.strokeStyle = s.c; ctx.fillStyle = s.c; ctx.lineCap = 'round'; ctx.lineJoin = 'round'; const p = s.p;
    if (p.length === 1) { ctx.beginPath(); ctx.arc(p[0][0] * k, p[0][1] * k, s.w * k / 2, 0, 7); ctx.fill(); return; }
    for (let i = 1; i < p.length; i++) {
      const a = p[i - 1], b = p[i], m0 = i > 1 ? [(p[i - 2][0] + a[0]) / 2, (p[i - 2][1] + a[1]) / 2] : a, m1 = [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2];
      ctx.lineWidth = s.w * k * b[2]; ctx.beginPath(); ctx.moveTo(m0[0] * k, m0[1] * k); ctx.quadraticCurveTo(a[0] * k, a[1] * k, m1[0] * k, m1[1] * k); ctx.stroke();
    }
  };
  const redraw = () => { x.clearRect(0, 0, cv.width, cv.height); strokes.forEach(s => seg2(x, s, dpr)); ph.style.opacity = strokes.length ? 0 : 1; };
  const pt = (e) => { const r = cv.getBoundingClientRect(); return [e.clientX - r.left, e.clientY - r.top]; };
  cv.onpointerdown = (e) => { cv.setPointerCapture(e.pointerId); cur = { c: color, w: width, p: [[...pt(e), 1]], t: performance.now() }; strokes.push(cur); redraw(); };
  cv.onpointermove = (e) => {
    if (!cur) return; const [px, py] = pt(e), l = cur.p[cur.p.length - 1], d = Math.hypot(px - l[0], py - l[1]); if (d < 1.5) return;
    const now = performance.now(), sp = d / Math.max(1, now - cur.t); cur.t = now;
    const pr = e.pressure && e.pointerType === 'pen' ? 0.5 + e.pressure : Math.max(0.55, Math.min(1.25, 1.3 - sp * 0.35));
    cur.p.push([px, py, l[2] * 0.6 + pr * 0.4]); redraw();
  };
  cv.onpointerup = cv.onpointercancel = () => { cur = null; };
  bindSeg(body, 'color', (v) => color = v); bindSeg(body, 'w', (v) => width = +v);
  body.querySelector('[data-a=undo]').onclick = () => { strokes.pop(); redraw(); haptic(); };
  body.querySelector('[data-a=clear]').onclick = () => { strokes = []; redraw(); haptic(); };
  const exportSig = async (jpg) => {
    if (!strokes.length) return toast('Sign first');
    const all = strokes.flatMap(s => s.p), pad = 14, k = 3;
    const minX = Math.min(...all.map(p => p[0])) - pad, minY = Math.min(...all.map(p => p[1])) - pad, maxX = Math.max(...all.map(p => p[0])) + pad, maxY = Math.max(...all.map(p => p[1])) + pad;
    const c = document.createElement('canvas'); c.width = (maxX - minX) * k; c.height = (maxY - minY) * k; const cx = c.getContext('2d');
    if (jpg) { cx.fillStyle = '#fff'; cx.fillRect(0, 0, c.width, c.height); }
    cx.translate(-minX * k, -minY * k); strokes.forEach(s => seg2(cx, s, k));
    const blob = await toBlob(c, jpg ? 'image/jpeg' : 'image/png', 0.95), name = `signature.${jpg ? 'jpg' : 'png'}`;
    resultCard(result, blob, name, URL.createObjectURL(blob)); result.querySelector('.u-prev')?.classList.add('u-sig-prev'); haptic(12);
  };
  body.querySelector('[data-a=png]').onclick = () => exportSig(false);
  body.querySelector('[data-a=jpg]').onclick = () => exportSig(true);
  new ResizeObserver(size).observe(box);
}

export const UTILS = {
  qr: ['QR code maker', 'qr-code', '#0F766E', qrMaker],
  qrscan: ['Scan QR / Barcode', 'scan-qr-code', '#1D4ED8', qrScan],
  passport: ['Passport photo', 'contact', '#BE185D', passport],
  collage: ['Photo collage', 'layout-dashboard', '#7C3AED', collage],
  gst: ['GST calculator', 'percent', '#B45309', gst],
  emi: ['EMI calculator', 'landmark', '#047857', emi],
  imgsize: ['Resize photo (KB)', 'minimize-2', '#0E7490', imgResize],
  unit: ['Unit converter', 'ruler', '#9333EA', unitConv],
  age: ['Age calculator', 'cake', '#DB2777', ageCalc],
  pct: ['Percentage', 'percent-circle', '#2563EB', percentCalc],
  signmk: ['Signature maker', 'signature', '#334155', signMaker],
};
export function runUtil(id) { return UTILS[id][3]().catch(e => { console.error(e); toast(e.message || String(e)); }); }

export { page, resultCard, field, seg, bindSeg, inr, toBlob, nice };
