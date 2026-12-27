// Opens a Word 97–2003 document (.doc, [MS-DOC]) → { html, page }. Text, character and paragraph looks, headings,
// lists, tables, links, footnotes, inline pictures, header and footer. Saving makes a new .docx; the .doc stays as it is.
import { readCfb } from '../core/sheet-read.js';

const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const FC = { stsh: 1, footRef: 2, footTxt: 3, sed: 6, hdd: 11, chpx: 12, papx: 13, fonts: 15, clx: 33, lst: 73, lfo: 74, endRef: 46, endTxt: 47 };
const ICO = ['', '#000000', '#0000ff', '#00ffff', '#00ff00', '#ff00ff', '#ff0000', '#ffff00', '#ffffff', '#000080', '#008080', '#008000', '#800080', '#800000', '#808000', '#808080', '#c0c0c0'];
const TW = 15; // twips per CSS pixel
const latin = new TextDecoder('windows-1252'), utf16 = new TextDecoder('utf-16le');
const OPS = [1, 1, 2, 4, 2, 2, 0, 3];

class Bytes {
  constructor(u8) { this.b = u8; this.v = new DataView(u8.buffer, u8.byteOffset, u8.byteLength); }
  u8(o) { return this.v.getUint8(o); } u16(o) { return this.v.getUint16(o, true); } i16(o) { return this.v.getInt16(o, true); } u32(o) { return this.v.getUint32(o, true); } i32(o) { return this.v.getInt32(o, true); }
  sub(o, n) { if (o < 0 || n < 0 || o + n > this.b.length) throw new RangeError('damaged'); return new Bytes(this.b.subarray(o, o + n)); }
}

/** Calls each(sprm, operand) for a list of property changes. */
function sprms(g, each) {
  for (let o = 0; o + 2 <= g.b.length;) {
    const op = g.u16(o); o += 2; let n = OPS[op >> 13];
    if (!n) { if (o >= g.b.length) return; if (op === 0xd608) { n = g.u16(o) - 1; o += 2; } else { n = g.u8(o++); if (op === 0xc615 && n === 255) return; } }
    if (o + n > g.b.length) return;
    each(op, g.sub(o, n)); o += n;
  }
}
const toggle = (v, base) => (v === 128 ? base : v === 129 ? !base : !!v);
function applyChar(p, g, base = {}) {
  sprms(g, (op, a) => {
    switch (op) {
      case 0x0835: p.b = toggle(a.u8(0), base.b); break; case 0x0836: p.i = toggle(a.u8(0), base.i); break;
      case 0x0837: case 0x2a53: p.s = toggle(a.u8(0), base.s); break; case 0x083c: p.hide = toggle(a.u8(0), base.hide); break;
      case 0x083a: p.sc = toggle(a.u8(0), base.sc); break; case 0x083b: p.caps = toggle(a.u8(0), base.caps); break;
      case 0x2a3e: p.u = a.u8(0) !== 0; break; case 0x4a43: p.sz = a.u16(0) / 2; break; case 0x2a48: p.va = a.u8(0); break;
      case 0x2a42: p.color = ICO[a.u8(0)] || ''; break; case 0x6870: p.color = a.u8(3) === 255 ? '' : '#' + [0, 1, 2].map(i => a.u8(i).toString(16).padStart(2, '0')).join(''); break;
      case 0x2a0c: p.hl = ICO[a.u8(0)] || ''; break; case 0x4a4f: p.font = a.u16(0); break; case 0x0800: p.del = !!a.u8(0); break; case 0x0801: p.ins = !!a.u8(0); break;
      case 0x0855: p.spec = !!a.u8(0); break; case 0x6a03: p.pic = a.u32(0); break; case 0x4a30: p.style = a.u16(0); break;
    }
  });
  return p;
}
function applyPara(p, g) {
  sprms(g, (op, a) => {
    switch (op) {
      case 0x2403: case 0x2461: p.jc = a.u8(0); break; case 0x2416: p.table = !!a.u8(0); break; case 0x2417: p.rowEnd = !!a.u8(0); break; case 0x6649: p.depth = a.i32(0); break;
      case 0x260a: p.lvl = a.u8(0); break; case 0x460b: p.lfo = a.u16(0); break; case 0x2407: p.newPage = !!a.u8(0); break; case 0x2640: p.outline = a.u8(0); break;
      case 0x840f: case 0x845e: p.left = a.i16(0); break; case 0x8411: case 0x8460: p.first = a.i16(0); break;
      case 0xa413: p.before = a.u16(0); break; case 0xa414: p.after = a.u16(0); break; case 0x6412: p.line = [a.i16(0), a.i16(2)]; break;
      case 0xd608: { const n = a.u8(0); if (!n || n > 64) break; p.edges = Array.from({ length: n + 1 }, (_, i) => a.i16(1 + i * 2)); p.cells = []; for (let i = 0, o = 3 + n * 2; i < n; i++, o += 20) p.cells.push(o + 2 <= a.b.length ? a.u16(o) : 0); break; }
    }
  });
  return p;
}

/** The runs of character or paragraph properties: [first byte, last byte, properties], sorted. */
function pages(doc, tab, isPara) {
  const n = Math.floor((tab.b.length - 4) / 8), out = [];
  for (let i = 0; i < n; i++) {
    const page = doc.sub((tab.u32((n + 1) * 4 + i * 4) & 0x3fffff) * 512, 512), count = page.u8(511);
    for (let k = 0; k < count; k++) {
      const at = page.u8((count + 1) * 4 + k * (isPara ? 13 : 1)) * 2; let g = null, istd = 0;
      if (at) {
        if (isPara) { let o = at, len = page.u8(o++); len = len ? len * 2 - 1 : page.u8(o++) * 2; if (len >= 2) { istd = page.u16(o); g = page.sub(o + 2, Math.min(len - 2, 511 - o - 2)); } }
        else g = page.sub(at + 1, page.u8(at));
      }
      out.push([page.u32(k * 4), page.u32(k * 4 + 4), g, istd]);
    }
  }
  return out;
}
const finder = (list) => { let i = 0; return (fc) => { if (list[i] && list[i][0] > fc) i = 0; while (i < list.length && list[i][1] <= fc) i++; return list[i] && list[i][0] <= fc ? list[i] : null; }; };

function readStyles(t) {
  if (!t.b.length) return [];
  const size = t.u16(0), count = t.u16(2), fixed = t.u16(4), raw = [];
  for (let o = 2 + size, i = 0; i < count && o + 2 <= t.b.length; i++) {
    const cb = t.u16(o); o += 2; if (!cb) { raw.push(null); continue; }
    const s = t.sub(o, cb), kind = s.u16(2) & 15, base = s.u16(2) >> 4, st = { sti: s.u16(0) & 0xfff, kind, base, upx: [] };
    let p = fixed + 2 + s.u16(fixed) * 2 + 2;
    for (let k = 0; k < (s.u16(4) & 15) && p + 2 <= cb; k++) { p += p & 1; if (p + 2 > cb) break; const n = s.u16(p); p += 2; if (p + n > cb) break; st.upx.push(s.sub(p, n)); p += n; }
    raw.push(st); o += cb;
  }
  const done = [], get = (i, deep = 0) => {
    if (done[i]) return done[i]; const s = raw[i]; if (!s || deep > 12) return { c: {}, p: {}, sti: 0xfff };
    const b = s.base === 0xfff || s.base === i ? { c: {}, p: {} } : get(s.base, deep + 1), r = { sti: s.sti, c: { ...b.c }, p: { ...b.p } };
    if (s.kind === 1) { if (s.upx[0]?.b.length > 2) applyPara(r.p, s.upx[0].sub(2, s.upx[0].b.length - 2)); if (s.upx[1]) applyChar(r.c, s.upx[1], b.c); }
    else if (s.kind === 2 && s.upx[0]) { r.c = applyChar({ ...b.c }, s.upx[0], b.c); }
    return (done[i] = r);
  };
  return raw.map((_, i) => get(i));
}

/** Number format of every list level: formats[list number - 1][level]. */
function readLists(tab, lst, lfo, end) {
  const byId = {}; if (!lst.b.length || !lfo.b.length) return [];
  const n = lst.u16(0); let o = end; // the levels follow straight after the list table
  for (let i = 0; i < n; i++) {
    const at = 2 + i * 28, levels = lst.u8(at + 26) & 1 ? 1 : 9, out = byId[lst.i32(at)] = [];
    for (let k = 0; k < levels; k++) { out.push(tab.u8(o + 4)); o += 28 + tab.u8(o + 24) + tab.u8(o + 25); o += 2 + tab.u16(o) * 2; }
  }
  return Array.from({ length: Math.min(lfo.u32(0), 2000) }, (_, i) => byId[lfo.i32(4 + i * 16)] || []);
}

function picture(data, at) {
  try {
    const all = data.sub(at, data.u32(at)), b = all.b, head = all.u16(4); let from = -1, type = '';
    for (let i = head; i < b.length - 8; i++) {
      if (b[i] === 0x89 && b[i + 1] === 0x50 && b[i + 2] === 0x4e && b[i + 3] === 0x47) { from = i; type = 'png'; break; }
      if (b[i] === 0xff && b[i + 1] === 0xd8 && b[i + 2] === 0xff) { from = i; type = 'jpeg'; break; }
    }
    if (from < 0) return '';
    let s = ''; const part = b.subarray(from); for (let i = 0; i < part.length; i += 0x8000) s += String.fromCharCode(...part.subarray(i, i + 0x8000));
    const w = Math.round(all.i16(0x1c) * all.u16(0x20) / 1000 / TW), h = Math.round(all.i16(0x1e) * all.u16(0x22) / 1000 / TW);
    return `<img src="data:image/${type};base64,${btoa(s)}"${w > 0 && h > 0 ? ` style="width:${w}px;height:${h}px"` : ''}>`;
  } catch { return ''; }
}

export async function readDoc(buf) {
  const head = new Uint8Array(buf, 0, Math.min(8, buf.byteLength));
  if (String.fromCharCode(...head.subarray(0, 5)) === '{\\rtf') throw new Error('This file is really an RTF document. Save it as .docx in Word, then open it here.');
  if (head[0] !== 0xd0 || head[1] !== 0xcf) return null; // plain text or HTML with a .doc name
  const f = await readCfb(buf); if (!f.WordDocument) throw new Error('This is not a Word document');
  const doc = new Bytes(f.WordDocument), flags = doc.u16(0x0a);
  if (doc.u16(0) !== 0xa5ec || doc.u16(2) < 0xc1) throw new Error('This document was made before Word 97. Save it as .docx in Word, then open it here.');
  if (flags & 0x100) throw new Error('This document is protected with a password. Remove the password in Word, then open it here.');
  const T = f[flags & 0x200 ? '1Table' : '0Table']; if (!T) throw new Error('This document is damaged');
  const tab = new Bytes(T), data = f.Data ? new Bytes(f.Data) : null, none = new Bytes(new Uint8Array(0));
  const at = (i) => [doc.u32(0x9a + i * 8), doc.u32(0x9e + i * 8)], part = (i) => { const [o, n] = at(i); try { return n ? tab.sub(o, n) : none; } catch { return none; } };

  // text: pieces of the file, each either one or two bytes per letter
  const clx = part(FC.clx), pieces = []; let o = 0;
  while (o < clx.b.length && clx.u8(o) === 1) o += 3 + clx.u16(o + 1);
  if (clx.u8(o) !== 2) throw new Error('This document is damaged');
  const plc = clx.sub(o + 5, clx.u32(o + 1)), np = Math.floor((plc.b.length - 4) / 12); let text = '';
  for (let i = 0; i < np; i++) {
    const a = plc.u32(i * 4), n = plc.u32(i * 4 + 4) - a, raw = plc.u32((np + 1) * 4 + i * 8 + 2), one = !!(raw & 0x40000000), fc = one ? (raw & 0x3fffffff) >> 1 : raw & 0x3fffffff;
    text += (one ? latin : utf16).decode(doc.sub(fc, one ? n : n * 2).b); pieces.push([a, a + n, fc, one ? 1 : 2]);
  }
  let pc = 0; const fcOf = (cp) => { if (pieces[pc] && pieces[pc][0] > cp) pc = 0; while (pc < pieces.length - 1 && pieces[pc][1] <= cp) pc++; const p = pieces[pc]; return p[2] + (cp - p[0]) * p[3]; };

  const styles = readStyles(part(FC.stsh)), chars = finder(pages(doc, part(FC.chpx), false)), paras = finder(pages(doc, part(FC.papx), true));
  let lists = []; try { const [s, n] = at(FC.lst); lists = readLists(tab, part(FC.lst), part(FC.lfo), s + n); } catch { /* shown without numbers */ }
  const fonts = []; { const s = part(FC.fonts); try { for (let i = 0, p = 4, n = s.u16(0); i < n; i++) { const cb = s.u8(p); let e = p + 40; while (e + 1 < p + 1 + cb && s.u16(e)) e += 2; fonts.push(utf16.decode(s.sub(p + 40, e - p - 40).b)); p += cb + 1; } } catch { /* default font */ } }
  const plain = styles[0]?.c || {};

  /** Letters from a to b → HTML with their looks. */
  function run(a, b, base, notes) {
    let out = '', field = [], link = 0, cur = null, buf = '';
    const flush = () => {
      if (!buf) return; const p = cur, css = []; let s = esc(p.caps ? buf.toUpperCase() : buf).replace(/ {2,}/g, m => ' ' + '\u00a0'.repeat(m.length - 1)).replace(/\t/g, '\u2003').replace(/\n/g, '<br>'); buf = '';
      const fam = fonts[p.font]; if (fam && fam !== 'Calibri') css.push(`font-family:'${fam.replace(/['";<>&\\]/g, '')}'`);
      if (p.sz && p.sz !== base.shown) css.push(`font-size:${p.sz}pt`);
      if (p.color && p.color !== '#000000') css.push(`color:${p.color}`); if (p.hl) css.push(`background-color:${p.hl}`); if (p.sc) css.push('font-variant:small-caps');
      if (css.length) s = `<span style="${esc(css.join(';'))}">${s}</span>`;
      if (p.va) s = p.va === 1 ? `<sup>${s}</sup>` : `<sub>${s}</sub>`;
      if (p.s) s = `<s>${s}</s>`; if (p.u && !link) s = `<u>${s}</u>`; if (p.i) s = `<i>${s}</i>`; if (p.b && !base.head) s = `<b>${s}</b>`;
      if (p.ins) s = `<ins class="tc">${s}</ins>`; if (p.del) s = `<del class="tc">${s}</del>`;
      out += s;
    };
    let last = null;
    for (let cp = a; cp < b; cp++) {
      const c = text[cp], r = chars(fcOf(cp)), code = c.charCodeAt(0);
      if (r !== last || !cur) {
        flush(); last = r; cur = { ...base.c };
        if (r?.[2]) { const own = applyChar({}, r[2], base.c), st = own.style != null ? styles[own.style]?.c : null; if (st) Object.assign(cur, st); applyChar(cur, r[2], { ...base.c, ...st }); }
      }
      if (code === 0x13) { flush(); field.push(''); continue; }
      if (code === 0x14 || code === 0x15) {
        flush(); const cmd = field[field.length - 1];
        if (code === 0x14 && cmd != null) { const m = /^\s*HYPERLINK\s+(?:\\l\s+)?"([^"]+)"/i.exec(cmd); field[field.length - 1] = null; if (m && !link && /^(https?:|mailto:|tel:)/i.test(m[1])) { out += `<a href="${esc(m[1])}">`; link = field.length; } }
        else if (code === 0x15) { if (cmd && base.pageField && /^\s*(PAGE|NUMPAGES)\b/i.test(cmd)) out += /NUM/i.test(cmd) ? '{pages}' : '{page}'; if (link === field.length && link) { out += '</a>'; link = 0; } field.pop(); }
        continue;
      }
      if (field.some(x => x != null)) { field[field.length - 1] += c; continue; }
      if (base.pageField && field.length) { continue; }
      if (cur.hide) continue;
      if (code === 1) { flush(); if (cur.pic != null && data) out += picture(data, cur.pic); }
      else if (code === 2) { flush(); if (notes) { notes.at.push(cp); out += `<sup class="fn-ref">${notes.at.length}</sup>`; } }
      else if (code === 0x0b) buf += '\n'; else if (code === 0x1e) buf += '\u2011'; else if (code === 0x1f || code === 0xad) buf += '\u00ad';
      else if (code === 9 || code >= 32) buf += c;
    }
    flush(); if (link) out += '</a>';
    return out;
  }

  const end = doc.u32(0x4c), notes = { at: [] }; let html = '', table = null; const open = []; // open: lists around the current item
  const shut = (to = 0) => { while (open.length > to) html += `</li></${open.pop()}>`; };
  const endTable = () => {
    if (!table) return; const t = table; table = null; if (!t.rows.length) return;
    // one column for every edge any row uses, so rows with different cells still line up
    const edges = [...new Set(t.rows.flatMap(r => r.edges || []))].sort((a, b) => a - b).reduce((l, e) => (l.length && e - l[l.length - 1] < 40 ? l : [...l, e]), []);
    const near = (e) => edges.reduce((b, x, i) => (Math.abs(x - e) < Math.abs(edges[b] - e) ? i : b), 0);
    html += `<table style="width:${Math.round((edges[edges.length - 1] - edges[0]) / TW) || 600}px;max-width:100%"><tbody>`;
    t.rows.forEach((r, ri) => {
      html += '<tr>';
      r.cells.forEach((c, i) => {
        const f = r.flags?.[i] || 0; if ((f & 3) === 1 || (f & 0x60) === 0x20) return; // merged into the cell before or above
        let to = i + 1; while (to < r.cells.length && (r.flags?.[to] & 3) === 1) to++;
        const a = r.edges ? near(r.edges[i]) : i, z = r.edges ? near(r.edges[to] ?? r.edges[i + 1]) : to; let down = 1;
        if ((f & 0x60) === 0x60) for (let q = ri + 1; q < t.rows.length; q++) { const j = t.rows[q].edges ? t.rows[q].edges.findIndex(e => near(e) === a) : -1; if (j < 0 || (t.rows[q].flags[j] & 0x60) !== 0x20) break; down++; }
        html += `<td${z - a > 1 ? ` colspan="${z - a}"` : ''}${down > 1 ? ` rowspan="${down}"` : ''}${r.edges ? ` style="width:${Math.round((r.edges[to] - r.edges[i]) / TW)}px"` : ''}>${c || '<p><br></p>'}</td>`;
      });
      html += '</tr>';
    });
    html += '</tbody></table>';
  };
  let start = 0;
  for (let cp = 0; cp < end; cp++) {
    const code = text.charCodeAt(cp); if (code !== 13 && code !== 7 && code !== 12) continue;
    const pr = paras(fcOf(cp)), st = styles[pr?.[3] || 0] || { c: {}, p: {} }, p = applyPara({ ...st.p }, pr?.[2] || none);
    const hn = st.sti >= 1 && st.sti <= 9 ? Math.min(6, st.sti) : st.sti === 62 ? 1 : st.sti === 74 ? 2 : 0, tag = hn ? 'h' + hn : 'p';
    const css = [], jc = ['', 'center', 'right', 'justify'][p.jc]; if (jc) css.push(`text-align:${jc}`);
    const list = p.lfo > 0 && p.lfo < 0x7ff ? lists[p.lfo - 1] : null, inner = (a) => run(a, cp, { c: st.c, head: !!hn, shown: hn || (plain.sz || 10) !== st.c.sz ? null : 11 }, notes) || '<br>';
    if (p.table || p.depth > 0) {
      shut(); table ||= { rows: [], cells: [], cell: '' };
      if (code === 7 && p.rowEnd) { if (table.cells.length) table.rows.push({ cells: table.cells, edges: p.edges, flags: p.cells || [] }); table.cells = []; table.cell = ''; }
      else { table.cell += `<p${css.length ? ` style="${css.join(';')}"` : ''}>${inner(start)}</p>`; if (code === 7 && !(p.depth > 1)) { table.cells.push(table.cell); table.cell = ''; } }
      start = cp + 1; continue;
    }
    endTable();
    if (p.newPage && html) { shut(); html += '<hr class="pagebreak">'; }
    if (list && !hn) {
      const lvl = Math.min(p.lvl || 0, 8), nfc = list[lvl] ?? list[0], kind = nfc === 23 || nfc === 255 || nfc == null ? 'ul' : 'ol';
      shut(lvl + 1);
      if (open.length === lvl + 1) { if (open[lvl] === kind) html += '</li>'; else shut(lvl); }
      while (open.length < lvl + 1) { html += `<${kind}${kind === 'ol' && nfc > 0 && nfc < 5 ? ` style="list-style-type:${['', 'upper-roman', 'lower-roman', 'upper-alpha', 'lower-alpha'][nfc]}"` : ''}>${open.length < lvl ? '<li>' : ''}`; open.push(kind); }
      html += `<li${css.length ? ` style="${css.join(';')}"` : ''}>${inner(start)}`;
    } else {
      shut(); if (p.left > 0) css.push(`margin-left:${Math.round(p.left / TW)}px`); if (p.first && (p.first > 0 || p.left > 0)) css.push(`text-indent:${Math.round(p.first / TW)}px`);
      if (p.line?.[1] === 1 && p.line[0] > 0 && p.line[0] !== 240) css.push(`line-height:${+(p.line[0] / 240 * 1.2).toFixed(2)}`);
      if (code !== 12 || cp > start) html += `<${tag}${css.length ? ` style="${css.join(';')}"` : ''}>${inner(start)}</${tag}>`;
    }
    if (code === 12 && cp < end - 1) { shut(); html += '<hr class="pagebreak">'; }
    start = cp + 1;
  }
  shut(); endTable();

  // footnotes and endnotes: their text follows the document's
  const nf = doc.u32(0x50);
  if (notes.at.length) {
    const kinds = [[part(FC.footRef), part(FC.footTxt), end], [part(FC.endRef), part(FC.endTxt), end + nf + doc.u32(0x54) + doc.u32(0x58) + doc.u32(0x5c)]];
    html += '<div class="footnotes"><hr>';
    notes.at.forEach((cp, k) => {
      let t = '';
      for (const [ref, txt, from] of kinds) for (let i = 0; !t && i * 4 + 8 <= txt.b.length && i * 4 + 4 <= ref.b.length; i++) if (ref.u32(i * 4) === cp) t = run(from + txt.u32(i * 4), from + txt.u32(i * 4 + 4) - 1, { c: plain, shown: plain.sz }).trim();
      html += `<p style="font-size:9pt"><sup>${k + 1}</sup> ${t}</p>`;
    });
    html += '</div>';
  }

  // page: size, margins, and the header and footer of the first section
  const page = {}, sed = part(FC.sed), hdd = part(FC.hdd);
  if (sed.b.length > 16) {
    const n = Math.floor((sed.b.length - 4) / 16), fc = sed.u32((n + 1) * 4 + 2); let w = 11906, hgt = 16838, m = 1440;
    if (fc !== 0xffffffff) sprms(doc.sub(fc + 2, doc.u16(fc)), (op, a) => { if (op === 0xb01f) w = a.u16(0); else if (op === 0xb020) hgt = a.u16(0); else if (op === 0xb021) m = a.u16(0); else if (op === 0x500b) page.columns = Math.min(3, a.u16(0) + 1); });
    const short = Math.min(w, hgt), long = Math.max(w, hgt); page.orient = w > hgt ? 'landscape' : 'portrait'; page.margin = Math.round(m / TW);
    page.size = { '11906,16838': 'A4', '12240,15840': 'Letter', '12240,20160': 'Legal', '8391,11906': 'A5' }[[short, long].join()] || Object.entries({ A4: 11906, Letter: 12240, A5: 8391 }).sort((a, b) => Math.abs(a[1] - short) - Math.abs(b[1] - short))[0][0];
  }
  if (hdd.b.length >= 12 * 4) {
    const from = end + nf, story = (i) => (hdd.b.length >= i * 4 + 8 ? run(from + hdd.u32(i * 4), from + hdd.u32(i * 4 + 4), { c: {}, pageField: true }).replace(/<[^>]+>/g, '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&').trim() : '');
    page.header = story(7); page.footer = story(9);
  }
  return { html: html || '<p><br></p>', page };
}
