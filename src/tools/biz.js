// Business & money tools: GST invoice / bill maker, SIP · FD · RD investment calculator, text tools.
// Everything runs on the phone.
import { icon, h, esc, toast, haptic } from '../core/ui.js';
import { countUp } from '../core/motion.js';
import { numberToWords } from '../core/words.js';
import { page, resultCard, field, seg, bindSeg } from './utils.js';

const LS = { get: (k, d) => { try { return JSON.parse(localStorage.getItem(k)) ?? d; } catch { return d; } }, set: (k, v) => localStorage.setItem(k, JSON.stringify(v)) };
const todayISO = () => { const d = new Date(); return new Date(d - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); };
const rs = (v) => '₹' + (Math.round(v * 100) / 100).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

/* ---------------- GST invoice / bill maker ---------------- */
async function invoice() {
  const { body, result } = page('Invoice / Bill maker', 'Make a GST invoice or simple bill as a PDF. Your business details are remembered for next time; add your UPI ID to print a pay-by-QR code.');
  const biz = LS.get('om_biz', { name: '', addr: '', phone: '', gstin: '', upi: '' });
  const no = LS.get('om_inv_no', 1);
  let tax = LS.get('om_inv_tax', 'intra'), items = [{ d: '', q: 1, r: '', g: 18 }];
  body.innerHTML = `
    <details class="u-box" ${biz.name ? '' : 'open'}><summary>${icon('store', 'sm')} Your business <span class="hint">${esc(biz.name || 'tap to fill')}</span></summary>
      ${field('Business name', `<input data-b="name" value="${esc(biz.name)}">`)}${field('Address', `<textarea rows="2" data-b="addr">${esc(biz.addr)}</textarea>`)}
      <div class="u-row">${field('Phone', `<input type="tel" data-b="phone" value="${esc(biz.phone)}">`)}${field('GSTIN (optional)', `<input data-b="gstin" value="${esc(biz.gstin)}" maxlength="15" style="text-transform:uppercase">`)}</div>
      ${field('UPI ID for QR (optional)', `<input data-b="upi" value="${esc(biz.upi)}" placeholder="name@bank">`)}</details>
    <div class="u-row">${field('Invoice no.', `<input data-k="no" value="INV-${String(no).padStart(4, '0')}">`)}${field('Date', `<input type="date" data-k="date" value="${todayISO()}">`)}</div>
    ${field('Bill to (customer name)', '<input data-k="to">')}
    <div class="u-row">${field('Customer phone / address', '<input data-k="toaddr">')}${field('Customer GSTIN', '<input data-k="togst" maxlength="15" style="text-transform:uppercase">')}</div>
    ${seg('tax', [['intra', 'CGST + SGST'], ['inter', 'IGST'], ['none', 'No GST']], tax)}
    <div class="section-title" style="padding:6px 0 4px;margin:0">Items</div><div class="inv-items"></div>
    <button class="btn tonal block" data-a="add">${icon('plus', 'sm')} Add item</button>
    ${field('Note (optional)', '<input data-k="note" placeholder="Thank you for your business!">')}
    <div class="u-calc inv-sum"></div>
    <div class="u-row"><button class="btn primary block" data-a="pdf">${icon('file-down', 'sm')} Make PDF</button><button class="btn tonal block" data-a="img">${icon('image', 'sm')} As image</button></div>`;
  const list = body.querySelector('.inv-items'), sum = body.querySelector('.inv-sum');
  const v = (k) => (body.querySelector(`[data-k=${k}]`)?.value || '').trim();
  const totals = () => {
    let sub = 0, gst = 0; const rows = items.filter(i => i.d || +i.r).map(i => { const amt = (+i.q || 0) * (+i.r || 0), t = tax === 'none' ? 0 : amt * (+i.g) / 100; sub += amt; gst += t; return { ...i, amt, t }; });
    return { rows, sub, gst, total: Math.round((sub + gst) * 100) / 100 };
  };
  const drawSum = () => {
    const t = totals();
    sum.innerHTML = `<div class="u-total"><span>Total</span><b>${rs(t.total)}</b></div><div class="u-line"><span>Taxable value</span><b>${rs(t.sub)}</b></div>${tax === 'intra' ? `<div class="u-line"><span>CGST</span><b>${rs(t.gst / 2)}</b></div><div class="u-line"><span>SGST</span><b>${rs(t.gst / 2)}</b></div>` : tax === 'inter' ? `<div class="u-line"><span>IGST</span><b>${rs(t.gst)}</b></div>` : ''}`;
  };
  const drawItems = () => {
    list.innerHTML = items.map((it, i) => `<div class="inv-item" data-i="${i}"><div class="inv-top"><input data-f="d" placeholder="Item ${i + 1} description" value="${esc(it.d)}">${items.length > 1 ? `<button class="icon-btn" data-del="${i}" aria-label="Remove">${icon('x', 'sm')}</button>` : ''}</div>
      <div class="inv-nums"><label><span>Qty</span><input data-f="q" type="number" inputmode="decimal" value="${esc(it.q)}"></label><label><span>Rate ₹</span><input data-f="r" type="number" inputmode="decimal" value="${esc(it.r)}"></label>${tax === 'none' ? '' : `<label><span>GST %</span><select data-f="g">${[0, 3, 5, 12, 18, 28].map(g => `<option ${+it.g === g ? 'selected' : ''}>${g}</option>`).join('')}</select></label>`}</div></div>`).join('');
    list.querySelectorAll('.inv-item').forEach(row => {
      const it = items[+row.dataset.i];
      row.querySelectorAll('[data-f]').forEach(inp => { inp.oninput = inp.onchange = () => { it[inp.dataset.f] = inp.value; drawSum(); }; });
    });
    list.querySelectorAll('[data-del]').forEach(b => b.onclick = () => { items.splice(+b.dataset.del, 1); haptic(); drawItems(); drawSum(); });
  };
  body.querySelectorAll('[data-b]').forEach(i => i.oninput = () => { biz[i.dataset.b] = i.value.trim(); LS.set('om_biz', biz); });
  body.querySelector('[data-a=add]').onclick = () => { items.push({ d: '', q: 1, r: '', g: items[items.length - 1]?.g ?? 18 }); haptic(); drawItems(); list.lastElementChild.querySelector('input').focus(); };
  bindSeg(body, 'tax', (x) => { tax = x; LS.set('om_inv_tax', x); drawItems(); drawSum(); });
  drawItems(); drawSum();

  const render = async () => {
    const t = totals(); if (!t.rows.length) { toast('Add at least one item'); return null; }
    if (!biz.name) { toast('Fill your business name'); body.querySelector('details').open = true; return null; }
    let qr = '';
    if (biz.upi && /^[\w.\-]+@[\w.\-]+$/.test(biz.upi)) {
      const QR = (await import('qrcode')).default; const q = new URLSearchParams({ pa: biz.upi, pn: biz.name, am: t.total.toFixed(2), cu: 'INR', tn: v('no') });
      qr = await QR.toDataURL('upi://pay?' + q, { margin: 1, width: 240 });
    }
    const d = v('date') ? new Date(v('date')).toLocaleDateString('en-IN', { day: '2-digit', month: 'short', year: 'numeric' }) : '';
    const gstCols = tax !== 'none';
    const sheet = h(`<div class="inv-doc"><div class="inv-h"><div><div class="inv-biz">${esc(biz.name)}</div><div class="inv-sm">${esc(biz.addr).replace(/\n/g, '<br>')}${biz.phone ? `<br>Phone: ${esc(biz.phone)}` : ''}${biz.gstin ? `<br>GSTIN: ${esc(biz.gstin.toUpperCase())}` : ''}</div></div>
      <div class="inv-r"><div class="inv-title">${gstCols ? 'TAX INVOICE' : 'INVOICE'}</div><div class="inv-sm">No: <b>${esc(v('no'))}</b><br>Date: <b>${esc(d)}</b></div></div></div>
      <div class="inv-to"><div class="inv-lbl">Bill to</div><b>${esc(v('to') || 'Customer')}</b><div class="inv-sm">${esc(v('toaddr'))}${v('togst') ? `<br>GSTIN: ${esc(v('togst').toUpperCase())}` : ''}</div></div>
      <table><thead><tr><th>#</th><th style="text-align:left">Item</th><th>Qty</th><th>Rate</th>${gstCols ? '<th>GST</th>' : ''}<th>Amount</th></tr></thead><tbody>
      ${t.rows.map((r, i) => `<tr><td>${i + 1}</td><td style="text-align:left">${esc(r.d || '-')}</td><td>${esc(r.q)}</td><td>${rs(+r.r || 0)}</td>${gstCols ? `<td>${r.g}%</td>` : ''}<td>${rs(r.amt)}</td></tr>`).join('')}</tbody></table>
      <div class="inv-foot"><div class="inv-words"><div class="inv-lbl">Amount in words</div>${esc(numberToWords(t.total))}${v('note') ? `<div class="inv-note">${esc(v('note'))}</div>` : ''}${qr ? `<div class="inv-qr"><img src="${qr}"><div><b>Scan to pay ${rs(t.total)}</b><br>UPI: ${esc(biz.upi)}</div></div>` : ''}</div>
      <div class="inv-tot"><p><span>Taxable value</span><b>${rs(t.sub)}</b></p>${tax === 'intra' ? `<p><span>CGST</span><b>${rs(t.gst / 2)}</b></p><p><span>SGST</span><b>${rs(t.gst / 2)}</b></p>` : tax === 'inter' ? `<p><span>IGST</span><b>${rs(t.gst)}</b></p>` : ''}<p class="g"><span>Total</span><b>${rs(t.total)}</b></p><div class="inv-sign">For ${esc(biz.name)}<br><br><br>Authorised signatory</div></div></div>
      <div class="inv-end">This is a computer-generated invoice.</div></div>`);
    document.body.appendChild(sheet);
    try {
      await Promise.all([...sheet.querySelectorAll('img')].map(im => im.complete ? 0 : new Promise(r => { im.onload = im.onerror = r; })));
      const html2canvas = (await import('html2canvas')).default;
      const { wordsIn } = await import('../core/pdf-text.js'), words = wordsIn(sheet), width = sheet.offsetWidth;
      return { words, width, canvas: await html2canvas(sheet, { scale: 2, backgroundColor: '#ffffff', logging: false }), t };
    } finally { sheet.remove(); }
  };
  const done = () => { LS.set('om_inv_no', (parseInt(v('no').replace(/\D/g, ''), 10) || no) + 1); haptic(12); };
  body.querySelector('[data-a=pdf]').onclick = async () => {
    const r = await render(); if (!r) return;
    const { jsPDF } = await import('jspdf'); const pdf = new jsPDF({ unit: 'mm', format: 'a4' });
    const W = 210, hh = r.canvas.height * W / r.canvas.width;
    pdf.addImage(r.canvas.toDataURL('image/jpeg', 0.92), 'JPEG', 0, 0, W, Math.min(hh, 297));
    const { addText } = await import('../core/pdf-text.js'), k = 595.28 / r.width, ky = Math.min(1, 297 / hh) * k;
    const blob = await addText(pdf.output('blob'), [r.words.map(w => ({ t: w.t, x: w.x * k, y: w.y * ky, w: w.w * k, h: w.h * ky }))]), name = `${v('no') || 'Invoice'}${v('to') ? ' - ' + v('to') : ''}.pdf`.replace(/[\\/:*?"<>|]/g, '');
    resultCard(result, blob, name, r.canvas.toDataURL('image/jpeg', 0.7)); done();
  };
  body.querySelector('[data-a=img]').onclick = async () => {
    const r = await render(); if (!r) return;
    const blob = await new Promise(res => r.canvas.toBlob(res, 'image/jpeg', 0.92)), name = `${v('no') || 'Invoice'}.jpg`;
    resultCard(result, blob, name, URL.createObjectURL(blob)); done();
  };
}

/* ---------------- SIP · Lumpsum · FD · RD calculator ---------------- */
async function invest() {
  const { body } = page('SIP / FD / RD calculator', 'See how your money grows: monthly SIP (with yearly step-up), one-time lumpsum, fixed deposit and recurring deposit.');
  let mode = 'sip';
  const F = {
    sip: [['a', 'Monthly SIP (₹)', 5000], ['r', 'Expected return (% / year)', 12], ['y', 'Years', 10], ['s', 'Yearly step-up (%)', 0]],
    lump: [['a', 'Amount invested (₹)', 100000], ['r', 'Expected return (% / year)', 12], ['y', 'Years', 10]],
    fd: [['a', 'Deposit (₹)', 100000], ['r', 'Interest rate (% / year)', 7], ['y', 'Years', 5]],
    rd: [['a', 'Monthly deposit (₹)', 5000], ['r', 'Interest rate (% / year)', 7], ['y', 'Years', 5]],
  };
  body.innerHTML = `${seg('mode', [['sip', 'SIP'], ['lump', 'Lumpsum'], ['fd', 'FD'], ['rd', 'RD']], mode)}<div class="u-form"></div><div class="u-calc"></div><div class="u-bars"></div>
    <button class="btn tonal block" data-a="xl">${icon('table', 'sm')} Year-wise table in Excel</button>`;
  const fm = body.querySelector('.u-form'), out = body.querySelector('.u-calc'), bars = body.querySelector('.u-bars');
  let years = [];
  const calc = () => {
    const g = (k) => parseFloat(fm.querySelector(`[data-k=${k}]`)?.value) || 0;
    const A = g('a'), R = g('r'), Y = Math.min(60, Math.round(g('y'))), S = g('s');
    if (!A || !Y) { out.innerHTML = bars.innerHTML = ''; years = []; return; }
    years = []; let inv = 0, val = 0;
    if (mode === 'sip') { const i = R / 1200; let m = A; for (let y = 1; y <= Y; y++) { for (let k = 0; k < 12; k++) { val = (val + m) * (1 + i); inv += m; } years.push([y, inv, val]); m *= 1 + S / 100; } }
    else if (mode === 'lump') { inv = A; for (let y = 1; y <= Y; y++) years.push([y, A, A * (1 + R / 100) ** y]); }
    else if (mode === 'fd') { inv = A; for (let y = 1; y <= Y; y++) years.push([y, A, A * (1 + R / 400) ** (4 * y)]); }
    else { const q = R / 400; for (let y = 1; y <= Y; y++) { val = 0; inv = A * 12 * y; for (let m = 1; m <= 12 * y; m++) val += A * (1 + q) ** ((12 * y - m + 1) / 3); years.push([y, inv, val]); } }
    const [, I, V] = years[years.length - 1], gain = V - I;
    out.innerHTML = `<div class="u-total"><span>${mode === 'fd' || mode === 'rd' ? 'Maturity amount' : 'Expected value'}</span><b data-n="${V}">${rs(0)}</b></div>
      <div class="u-line"><span>Total invested</span><b>${rs(I)}</b></div><div class="u-line"><span>${mode === 'fd' || mode === 'rd' ? 'Interest earned' : 'Estimated returns'}</span><b style="color:#16A34A">${rs(gain)}</b></div><div class="u-line"><span>Money grows</span><b>${(V / I).toFixed(2)}×</b></div>`;
    countUp(out.querySelector('[data-n]'), V, rs, 600);
    const max = V, step = Math.max(1, Math.ceil(Y / 12));
    bars.innerHTML = `<div class="u-bars-in">${years.filter(([y]) => y % step === 0 || y === Y).map(([y, i, vv]) => `<div class="u-bar" title="Year ${y}"><i style="--h:${(vv / max * 100).toFixed(1)}%"><s style="--h:${(i / vv * 100).toFixed(1)}%"></s></i><span>${y}</span></div>`).join('')}</div><div class="u-leg"><span><i class="a"></i>Invested</span><span><i class="b"></i>Returns</span></div>`;
  };
  const setMode = (m) => { mode = m; fm.innerHTML = `<div class="u-row">${F[m].map(([k, l, d]) => field(l, `<input type="number" inputmode="decimal" data-k="${k}" value="${d}">`)).join('')}</div>`; fm.querySelectorAll('input').forEach(i => i.oninput = calc); calc(); };
  bindSeg(body, 'mode', setMode); setMode(mode);
  body.querySelector('[data-a=xl]').onclick = () => {
    if (!years.length) return toast('Enter the details first');
    const label = { sip: 'SIP', lump: 'Lumpsum', fd: 'Fixed deposit', rd: 'Recurring deposit' }[mode];
    const rows = [[`${label} growth`], [], ['Year', 'Invested', 'Value', 'Gain']].concat(years.map(([y, i, vv]) => [y, Math.round(i), Math.round(vv), Math.round(vv - i)]));
    window.__om.openEditor('excel', { template: { rows, bold: [0, 2], fmt: { B: 'inr', C: 'inr', D: 'inr' }, widths: { A: 70, B: 130, C: 130, D: 130 } }, name: `${label} plan.xlsx` });
  };
}

/* ---------------- Text tools ---------------- */
async function textTools() {
  const { body } = page('Text tools', 'Paste any text to change its case, clean up spaces and line breaks, remove duplicate lines, sort, or find and replace. Counts update as you type.');
  body.innerHTML = `<textarea class="tt-area" rows="9" placeholder="Paste or type text here…"></textarea><div class="tt-stats"></div>
    <div class="tt-grid">${[['upper', 'UPPERCASE', 'case-upper'], ['lower', 'lowercase', 'case-lower'], ['title', 'Title Case', 'case-sensitive'], ['sent', 'Sentence case', 'type'], ['spaces', 'Remove extra spaces', 'space'], ['lines', 'Join lines', 'wrap-text'], ['empty', 'Remove empty lines', 'list-x'], ['dupes', 'Remove duplicate lines', 'copy-x'], ['sort', 'Sort lines A–Z', 'arrow-down-a-z'], ['rev', 'Reverse lines', 'arrow-up-down'], ['num', 'Number the lines', 'list-ordered'], ['undo', 'Undo', 'undo-2']].map(([k, l, ic]) => `<button data-t="${k}">${icon(ic, 'sm')}<span>${l}</span></button>`).join('')}</div>
    <div class="u-row">${field('Find', '<input data-k="f">')}${field('Replace with', '<input data-k="r">')}</div>
    <button class="btn tonal block" data-a="rep">${icon('replace', 'sm')} Replace all</button>
    <div class="u-row" style="margin-top:10px"><button class="btn primary block" data-a="copy">${icon('copy', 'sm')} Copy</button><button class="btn tonal block" data-a="word">${icon('file-text', 'sm')} Open in Word</button></div>`;
  const ta = body.querySelector('.tt-area'), st = body.querySelector('.tt-stats'), hist = [];
  const stats = () => {
    const s = ta.value, words = (s.match(/\S+/g) || []).length;
    st.innerHTML = [['Words', words], ['Characters', s.length], ['No spaces', s.replace(/\s/g, '').length], ['Lines', s ? s.split('\n').length : 0], ['Read time', Math.max(words ? 1 : 0, Math.round(words / 200)) + ' min']].map(([k, v]) => `<div><b>${v}</b><span>${k}</span></div>`).join('');
  };
  const set = (s) => { if (s === ta.value) { toast('Nothing to change'); return; } hist.push(ta.value); ta.value = s; stats(); haptic(); ta.classList.remove('tt-flash'); void ta.offsetWidth; ta.classList.add('tt-flash'); };
  const L = () => ta.value.split('\n');
  const ops = {
    upper: () => ta.value.toUpperCase(), lower: () => ta.value.toLowerCase(),
    title: () => ta.value.toLowerCase().replace(/(^|[\s\-("'])(\p{L})/gu, (m, a, b) => a + b.toUpperCase()),
    sent: () => ta.value.toLowerCase().replace(/(^\s*|[.!?]\s+|\n\s*)(\p{L})/gu, (m, a, b) => a + b.toUpperCase()),
    spaces: () => L().map(l => l.replace(/[ \t]+/g, ' ').trim()).join('\n'),
    lines: () => ta.value.replace(/\s*\n\s*/g, ' ').trim(),
    empty: () => L().filter(l => l.trim()).join('\n'),
    dupes: () => { const seen = new Set(); return L().filter(l => { const k = l.trim().toLowerCase(); if (!k) return true; if (seen.has(k)) return false; seen.add(k); return true; }).join('\n'); },
    sort: () => L().sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' })).join('\n'),
    rev: () => L().reverse().join('\n'),
    num: () => { let n = 0; return L().map(l => l.trim() ? `${++n}. ${l}` : l).join('\n'); },
  };
  body.querySelectorAll('[data-t]').forEach(b => b.onclick = () => {
    if (b.dataset.t === 'undo') { if (!hist.length) return toast('Nothing to undo'); ta.value = hist.pop(); stats(); haptic(); return; }
    if (!ta.value) return toast('Paste some text first'); set(ops[b.dataset.t]());
  });
  body.querySelector('[data-a=rep]').onclick = () => {
    const f = body.querySelector('[data-k=f]').value; if (!f) return toast('Type what to find');
    const n = ta.value.split(f).length - 1; if (!n) return toast('Not found');
    set(ta.value.split(f).join(body.querySelector('[data-k=r]').value)); toast(`Replaced ${n}`);
  };
  body.querySelector('[data-a=copy]').onclick = async () => { if (!ta.value) return toast('Nothing to copy'); try { await navigator.clipboard.writeText(ta.value); toast('Copied'); haptic(); } catch { ta.select(); document.execCommand('copy'); toast('Copied'); } };
  body.querySelector('[data-a=word]').onclick = () => {
    if (!ta.value) return toast('Nothing to open');
    const html = ta.value.split('\n').map(l => `<p>${esc(l) || '<br>'}</p>`).join('');
    window.__om.openEditor('word', { template: { html: () => html }, name: 'Text.docx' });
  };
  ta.oninput = stats; stats();
}

export const BIZ = {
  invoice: ['Invoice / Bill', 'receipt-indian-rupee', '#0F766E', invoice],
  invest: ['SIP / FD / RD', 'trending-up', '#15803D', invest],
  text: ['Text tools', 'whole-word', '#7C3AED', textTools],
};
export function runBiz(id) { return BIZ[id][3]().catch(e => { console.error(e); toast(e.message || String(e)); }); }
