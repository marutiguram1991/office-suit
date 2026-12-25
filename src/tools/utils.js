// Everyday utilities: QR maker (incl. UPI), QR/barcode scanner, passport photos,
// photo collage, GST calculator and EMI / loan calculator. Everything runs on the phone.
import { icon, h, esc, toast } from '../core/ui.js';
import { pickFiles, ACCEPT, saveToDevice, shareFile, fmtSize } from '../core/io.js';
import { checkSvg } from '../core/motion.js';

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

export const UTILS = {
  qr: ['QR code maker', 'qr-code', '#0F766E', qrMaker],
  qrscan: ['Scan QR / Barcode', 'scan-qr-code', '#1D4ED8', qrScan],
  passport: ['Passport photo', 'contact', '#BE185D', passport],
  collage: ['Photo collage', 'layout-dashboard', '#7C3AED', collage],
  gst: ['GST calculator', 'percent', '#B45309', gst],
  emi: ['EMI calculator', 'landmark', '#047857', emi],
};
export function runUtil(id) { return UTILS[id][3]().catch(e => { console.error(e); toast(e.message || String(e)); }); }
