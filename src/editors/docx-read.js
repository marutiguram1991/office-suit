// Opens a .docx for editing: Word's own XML → HTML that looks like the document. Every paragraph, run, table cell
// and object carries a token (data-p, data-r, data-k…) that leads back to its XML, so docx-patch.js can save
// edits into the same file. Throws on files it does not understand; the editor then falls back to mammoth.
import { esc } from '../core/ui.js';
import { cssVal } from '../core/safe.js';
import { REL, kids, kid, deep, openPackage } from '../core/package.js';

export const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const attr = (el, name) => el?.getAttributeNS(W, name) ?? null;
export const val = (el, tag) => attr(kid(el, tag), 'val');
const on = (el, tag) => { const e = kid(el, tag); if (!e) return undefined; const v = attr(e, 'val'); return !(v === '0' || v === 'false' || v === 'off' || v === 'none'); };
const HL = { black: '#000000', blue: '#0000FF', cyan: '#00FFFF', green: '#00FF00', magenta: '#FF00FF', red: '#FF0000', yellow: '#FFFF00', white: '#FFFFFF', darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000', darkYellow: '#808000', darkGray: '#808080', lightGray: '#C0C0C0' };
const COMPLEX = /[\u0590-\u08FF\u0900-\u0DFF\u0E00-\u0EFF]/; // scripts Word formats with its "complex script" settings (मराठी, हिंदी…)
const SCRIPTS = /[\u0590-\u08FF\u0900-\u0DFF\u0E00-\u0EFF\u200C\u200D]+(?:[\s\d.,;:!?()\/-]*[\u0590-\u08FF\u0900-\u0DFF\u0E00-\u0EFF\u200C\u200D]+)*\s*|[^\u0590-\u08FF\u0900-\u0DFF\u0E00-\u0EFF\u200C\u200D]+/g;
const defined = (o) => Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined && v !== null));

/* ---------- properties ---------- */
function styleSheet(styles, theme) {
  const fontOf = (t) => { const f = theme && deep(theme, /^major/.test(t) ? 'majorFont' : 'minorFont')[0]; return kid(f, /EastAsia/.test(t) ? 'ea' : /Bidi/.test(t) ? 'cs' : 'latin')?.getAttribute('typeface') || undefined; };
  const run = (rPr) => {
    if (!rPr) return {};
    const f = kid(rPr, 'rFonts'), color = val(rPr, 'color'), hl = val(rPr, 'highlight'), fill = attr(kid(rPr, 'shd'), 'fill');
    return defined({
      b: on(rPr, 'b'), bCs: on(rPr, 'bCs'), i: on(rPr, 'i'), iCs: on(rPr, 'iCs'), u: on(rPr, 'u'), strike: on(rPr, 'strike') ?? on(rPr, 'dstrike'), caps: on(rPr, 'caps'), smallCaps: on(rPr, 'smallCaps'), vanish: on(rPr, 'vanish'),
      color: color === 'auto' ? '' : color ? '#' + color : undefined, sz: +val(rPr, 'sz') || undefined, szCs: +val(rPr, 'szCs') || undefined, va: val(rPr, 'vertAlign') || undefined,
      font: attr(f, 'ascii') || attr(f, 'hAnsi') || (attr(f, 'asciiTheme') && fontOf(attr(f, 'asciiTheme'))) || undefined, fontCs: attr(f, 'cs') || (attr(f, 'cstheme') && fontOf(attr(f, 'cstheme'))) || undefined,
      bg: hl ? (HL[hl] || '') : fill ? (fill === 'auto' ? '' : '#' + fill) : undefined,
    });
  };
  const para = (pPr) => {
    if (!pPr) return {};
    const s = kid(pPr, 'spacing'), d = kid(pPr, 'ind'), n = kid(pPr, 'numPr'), num = (e, k) => { const v = attr(e, k); return v == null || v === '' ? undefined : +v; };
    const fill = attr(kid(pPr, 'shd'), 'fill');
    return defined({
      jc: val(pPr, 'jc') || undefined, before: num(s, 'before'), after: num(s, 'after'), line: num(s, 'line'), rule: attr(s, 'lineRule') || undefined, left: num(d, 'left') ?? num(d, 'start'),
      first: num(d, 'hanging') != null ? -num(d, 'hanging') : num(d, 'firstLine'), numId: val(kid(pPr, 'numPr'), 'numId') ?? undefined, ilvl: n ? +(val(n, 'ilvl') || 0) : undefined, bg: fill && fill !== 'auto' ? '#' + fill : undefined, close: on(pPr, 'contextualSpacing'),
    });
  };
  const map = new Map(), root = styles?.documentElement, defs = kid(root, 'docDefaults'); let normal = null;
  for (const s of kids(root, 'style')) { const id = attr(s, 'styleId'); map.set(id, s); if (attr(s, 'type') === 'paragraph' && /^(1|true|on)$/.test(attr(s, 'default') || '')) normal = id; }
  const base = { r: { sz: 20, font: 'Times New Roman', ...run(kid(kid(defs, 'rPrDefault'), 'rPr')) }, p: para(kid(kid(defs, 'pPrDefault'), 'pPr')) }, memo = new Map();
  /** Everything a style says, its parents included. */
  const style = (id, seen = 0) => {
    if (memo.has(id)) return memo.get(id);
    const s = map.get(id); if (!s || seen > 20) return { r: {}, p: {}, names: [] };
    const up = val(s, 'basedOn') ? style(val(s, 'basedOn'), seen + 1) : { r: {}, p: {}, names: [] };
    const o = { r: { ...up.r, ...run(kid(s, 'rPr')) }, p: { ...up.p, ...para(kid(s, 'pPr')) }, names: [(val(s, 'name') || '').toLowerCase(), ...up.names] };
    memo.set(id, o); return o;
  };
  return { run, para, style, map, normal, base };
}

const fontCss = (f) => `font-family:'${cssVal(f)}'`;
function runCss(p, was = {}, complex, wasComplex = complex) {
  const o = [], x = (k) => (complex && p[k + 'Cs'] !== undefined ? p[k + 'Cs'] : p[k]), y = (k) => (wasComplex && was[k + 'Cs'] !== undefined ? was[k + 'Cs'] : was[k]), diff = (k) => x(k) !== y(k);
  if (diff('b') && !!x('b') !== !!y('b')) o.push('font-weight:' + (x('b') ? 'bold' : 'normal'));
  if (!!x('i') !== !!y('i')) o.push('font-style:' + (x('i') ? 'italic' : 'normal'));
  const deco = [p.u && 'underline', p.strike && 'line-through'].filter(Boolean).join(' '); if (deco && deco !== [was.u && 'underline', was.strike && 'line-through'].filter(Boolean).join(' ')) o.push('text-decoration:' + deco);
  if ((p.color || '') !== (was.color || '')) o.push('color:' + (p.color ? cssVal(p.color) : '#000000'));
  if (x('sz') && diff('sz')) o.push(`font-size:${x('sz') / 2}pt`);
  if (x('font') && diff('font')) o.push(fontCss(x('font')));
  if (p.bg && p.bg !== was.bg) o.push('background-color:' + cssVal(p.bg));
  if (p.caps && !was.caps) o.push('text-transform:uppercase'); if (p.smallCaps && !was.smallCaps) o.push('font-variant:small-caps');
  return o;
}
const PX = (tw) => Math.round(tw / 1.5) / 10 + 'px';
const JC = { center: 'center', right: 'right', end: 'right', both: 'justify', distribute: 'justify' };

/* ---------- the document ---------- */
export async function readDocx(buf) {
  const pkg = await openPackage(buf), main = (await pkg.rels('')).find(r => r.type === 'officeDocument')?.path, doc = main && await pkg.doc(main);
  if (!doc || doc.documentElement.namespaceURI !== W) throw new Error('Unusual document'); // e.g. the strict variant
  const rels = await pkg.rels(main), part = async (type) => { const r = rels.find(x => x.type === type && !x.ext); return r ? pkg.doc(r.path) : null; };
  const [styles, numbering, comments, footnotes, endnotes, theme] = await Promise.all(['styles', 'numbering', 'comments', 'footnotes', 'endnotes', 'theme'].map(part));
  const sheet = styleSheet(styles, theme), body = kid(doc.documentElement, 'body');
  const pre = Math.random().toString(36).slice(2, 6) + '-'; // tokens pasted from another document mean nothing here
  const src = { doc, buf, path: main, sheet, pre, p: [], r: [], k: [], t: [], tc: [], tr: [], s: [], h: [], pInfo: [], html0: null };
  const tok = (list, x) => pre + (src[list].push(x) - 1);

  const media = new Map();
  await Promise.all(rels.filter(r => r.type === 'image' && !r.ext).map(async (r) => {
    const f = pkg.zip.file(r.path), ext = r.path.split('.').pop().toLowerCase(), mime = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml' }[ext];
    if (f && mime) media.set(r.id, `data:${mime};base64,${await f.async('base64')}`);
  }));
  const link = new Map(rels.filter(r => r.type === 'hyperlink').map(r => [r.id, r.path]));
  const textOf = (el) => deep(el, 't').map(t => t.textContent).join('');
  const noteText = (d, id) => { const n = d && kids(d.documentElement, d.documentElement.localName.slice(0, -1)).find(x => attr(x, 'id') === id); return n ? deep(n, 'p').map(textOf).join('\n').trim() : ''; };
  const notes = []; // footnotes shown, read only, under the text

  /* numbering: numId + level → { bullet, type, start } */
  const nums = new Map(), nRoot = numbering?.documentElement;
  const level = (numId, i) => {
    const key = numId + '/' + i; if (nums.has(key)) return nums.get(key);
    const n = kids(nRoot, 'num').find(x => attr(x, 'numId') === numId), a = n && kids(nRoot, 'abstractNum').find(x => attr(x, 'abstractNumId') === val(n, 'abstractNumId'));
    const over = kids(n, 'lvlOverride').find(x => +attr(x, 'ilvl') === i), l = kid(over, 'lvl') || kids(a, 'lvl').find(x => +attr(x, 'ilvl') === i);
    const o = l ? { fmt: val(l, 'numFmt') || 'decimal', start: +(val(over, 'startOverride') || val(l, 'start') || 1) } : null;
    nums.set(key, o); return o;
  };
  const TYPE = { lowerLetter: 'a', upperLetter: 'A', lowerRoman: 'i', upperRoman: 'I' };
  const count = {}; // running numbers of each list
  const listOf = (pp) => { if (!pp.numId || pp.numId === '0') return null; const l = level(pp.numId, pp.ilvl || 0); return l && l.fmt !== 'none' ? { id: pp.numId, lvl: Math.min(pp.ilvl || 0, 8), tag: l.fmt === 'bullet' ? 'ul' : 'ol', type: TYPE[l.fmt], start: l.start } : null; };

  const keep = (r, node, html = '', cls = 'om-mk', extra = '') => `<span data-k="${tok('k', { r, node })}" class="${cls}"${extra}>${html}</span>`;
  const box = (label) => `[${label}]`;
  let paraCx = false; // the paragraph's own CSS uses the complex-script settings
  const open = new Map(); // comments that cover the text being read
  const cm = (id) => kids(comments?.documentElement, 'comment').find(c => attr(c, 'id') === id);

  function drawing(r, node) {
    const blip = deep(node, 'blip')[0], pic = blip && media.get(blip.getAttributeNS(REL, 'embed')), ext = deep(node, 'extent')[0], w = ext ? Math.round(+ext.getAttribute('cx') / 9525) : 0;
    if (pic && !deep(node, 'txbxContent').length) { // floating pictures sit where their anchor is
      const h = ext ? Math.round(+ext.getAttribute('cy') / 9525) : 0;
      return `<img src="${pic}" data-k="${tok('k', { r, node, w })}"${w ? ` style="width:${w}px"${h ? ` data-h="${h}"` : ''}` : ''}>`;
    }
    const tx = deep(node, 'txbxContent')[0];
    if (tx) return keep(r, node, esc(deep(tx, 'p').map(textOf).join(' ').trim() || 'Text box'), 'om-obj', ' contenteditable="false" title="Text box"');
    const uri = deep(node, 'graphicData')[0]?.getAttribute('uri') || '';
    return keep(r, node, box(/chart/.test(uri) ? 'Chart' : /diagram/.test(uri) ? 'SmartArt' : blip || deep(node, 'imagedata').length ? 'Picture' : 'Shape'), 'om-obj', ' contenteditable="false"');
  }

  function runHtml(r, pr, wrap) {
    const rPr = kid(r, 'rPr'), cs = val(rPr, 'rStyle') ? sheet.style(val(rPr, 'rStyle')).r : {}, own = { ...pr, ...cs, ...sheet.run(rPr) };
    if (own.vanish) return keep(null, r);
    let out = '', text = '', token = null; const css = {};
    const flush = () => {
      if (!text) return; token ??= tok('r', r);
      // Word gives Latin and Devanagari letters of one run their own size, weight and font
      let t = '';
      for (const piece of text.match(SCRIPTS)) {
        const cx = COMPLEX.test(piece); css[cx] ??= runCss(own, pr, cx, paraCx).join(';');
        t += `<span data-r="${token}"${cx ? ' data-x="x"' : ''}${css[cx] ? ` style="${css[cx]}"` : ''}>${esc(piece)}</span>`;
      }
      if (own.va === 'superscript') t = `<sup>${t}</sup>`; else if (own.va === 'subscript') t = `<sub>${t}</sub>`;
      out += t; text = '';
    };
    const obj = (html) => { flush(); out += html; };
    for (const c of Array.from(r.children)) switch (c.localName) {
      case 'rPr': break;
      case 't': case 'delText': text += c.textContent; break;
      case 'tab': text += '\t'; break;
      case 'noBreakHyphen': text += '\u2011'; break;
      case 'softHyphen': text += '\u00AD'; break;
      case 'br': if (attr(c, 'type') === 'page') obj(keep(r, c, '', 'om-mk om-pb')); else if (attr(c, 'type') === 'column') obj(keep(r, c)); else { flush(); token ??= tok('r', r); out += `<br data-b="${token}">`; } break;
      case 'cr': flush(); out += '<br>'; break;
      case 'drawing': case 'pict': case 'object': obj(drawing(r, c)); break;
      case 'AlternateContent': obj(drawing(r, c)); break;
      case 'footnoteReference': case 'endnoteReference': { const id = attr(c, 'id'), n = notes.push(noteText(c.localName[0] === 'f' ? footnotes : endnotes, id)); obj(keep(r, c, String(n), 'fn-ref om-obj', ' contenteditable="false"')); break; }
      case 'commentReference': obj(keep(r, c, '', 'om-mk', ` data-cid="${esc(attr(c, 'id'))}"`)); break;
      case 'sym': { const n = parseInt(attr(c, 'char'), 16); obj(keep(r, c, { F0FC: '✓', F0FE: '☑', F0A8: '☐', F0B7: '•', F06F: '☐', F0E0: '→' }[(attr(c, 'char') || '').toUpperCase()] || (n >= 0x20 && n < 0xE000 ? esc(String.fromCharCode(n)) : '•'), 'om-obj', ' contenteditable="false"')); break; }
      default: obj(keep(r, c)); // fields, positions, anything newer than this code
    }
    flush();
    if (out && open.size && /data-r=/.test(out)) { const [id, t] = [...open][open.size - 1]; out = `<span class="om-comment" data-cid="${esc(id)}" data-c="${esc(t)}" title="${esc(t)}">${out}</span>`; }
    return out && wrap ? wrap(out) : out;
  }

  function inline(parent, pr, wrap) {
    let out = '';
    for (const c of Array.from(parent.children)) switch (c.localName) {
      case 'pPr': case 'sdtPr': case 'sdtEndPr': case 'smartTagPr': case 'rPr': case 'proofErr': case 'lastRenderedPageBreak': break;
      case 'r': out += runHtml(c, pr, wrap); break;
      case 'hyperlink': { const href = link.get(c.getAttributeNS(REL, 'id')) || '#' + (attr(c, 'anchor') || ''); out += `<a href="${esc(href)}" data-h="${tok('h', c)}">${inline(c, pr, wrap)}</a>`; break; }
      case 'ins': case 'moveTo': case 'del': case 'moveFrom': {
        const k = c.localName === 'ins' || c.localName === 'moveTo' ? 'ins' : 'del', au = attr(c, 'author'), dt = attr(c, 'date');
        out += inline(c, pr, (x) => `<${k} class="tc" data-au="${esc(au || '')}" data-dt="${esc(dt || '')}">${x}</${k}>`); break;
      }
      case 'commentRangeStart': { const id = attr(c, 'id'), x = cm(id); if (x) open.set(id, deep(x, 'p').map(textOf).join('\n').trim() || ' '); out += keep(null, c, '', 'om-mk', ` data-cid="${esc(id)}"`); break; }
      case 'commentRangeEnd': { const id = attr(c, 'id'); open.delete(id); out += keep(null, c, '', 'om-mk', ` data-cid="${esc(id)}"`); break; }
      case 'fldSimple': case 'smartTag': case 'sdt': case 'customXml': case 'bdo': case 'dir': { // one unit: its text shows, its machinery stays
        const t = textOf(c); out += keep(null, c, esc(t), 'om-obj', ' contenteditable="false"'); break;
      }
      case 'oMath': case 'oMathPara': out += keep(null, c, esc(textOf(c)) || box('Equation'), 'om-obj om-eq', ' contenteditable="false"'); break;
      default: out += keep(null, c); // bookmarks and the like
    }
    return out;
  }

  function paragraph(p, list, prev, next) {
    const pPr = kid(p, 'pPr'), id = val(pPr, 'pStyle') || sheet.normal, st = sheet.style(id), pp = { ...sheet.base.p, ...st.p, ...sheet.para(pPr) }, pr = { ...sheet.base.r, ...st.r };
    const names = st.names, hn = names.map(n => /^heading (\d)$/.exec(n)?.[1]).find(Boolean), tag = list ? 'li' : hn ? 'h' + Math.min(+hn, 6) : names.includes('title') ? 'h1' : names.includes('quote') ? 'blockquote' : 'p';
    const body0 = { b: tag[0] === 'h' ? true : undefined, sz: tag === 'p' || tag === 'li' ? 22 : undefined, font: 'Calibri' }, cx = COMPLEX.test(textOf(p)) && !/[A-Za-z]/.test(textOf(p)), css = runCss(pr, body0, cx); paraCx = cx;
    if (!pr.color && /^h|^b/.test(tag)) css.push('color:#000000');
    if (JC[pp.jc]) css.push('text-align:' + JC[pp.jc]);
    const same = (o) => pp.close && o && o.localName === 'p' && (val(kid(o, 'pPr'), 'pStyle') || sheet.normal) === id;
    css.push(`margin-top:${PX(same(prev) ? 0 : pp.before || 0)}`, `margin-bottom:${PX(same(next) ? 0 : pp.after || 0)}`);
    if (pp.line && pp.rule !== 'exact' && pp.rule !== 'atLeast') css.push(`line-height:${Math.round(pp.line / 240 * 1.17 * 100) / 100}`); // Word's single spacing ≈ 1.17 em
    if (!list) { if (pp.left) css.push('margin-left:' + PX(pp.left)); if (pp.first) css.push('text-indent:' + PX(pp.first)); }
    if (pp.bg) css.push('background-color:' + cssVal(pp.bg));
    const token = tok('p', p); src.pInfo.push({ list, id, tag });
    const inner = inline(p, pr);
    return { tag, open: `<${tag} data-p="${token}" style="${css.join(';')}">`, inner: /<(img|br)|class="om-obj|>[^<]/.test(inner) ? inner : inner + '<br>' };
  }

  function table(t) {
    const cols = []; // for each grid column: the open vertical merge
    let html = `<table data-t="${tok('t', t)}"><tbody>`;
    const rows = kids(t, 'tr'), grid = rows.map((tr) => { let c = +(val(kid(tr, 'trPr'), 'gridBefore') || 0); return kids(tr, 'tc').map(tc => { const pr = kid(tc, 'tcPr'), span = +(val(pr, 'gridSpan') || 1), m = kid(pr, 'vMerge'), o = { tc, c, span, merge: m ? (attr(m, 'val') === 'restart' ? 'start' : 'on') : null, pr }; c += span; return o; }); });
    if (deep(t, 'sdt').some(s => s.parentNode === t || s.parentNode.localName === 'tr')) throw new Error('Repeating table rows');
    rows.forEach((tr, i) => {
      html += `<tr data-tr="${tok('tr', tr)}">`;
      for (const cell of grid[i]) {
        if (cell.merge === 'on' && cols[cell.c]) continue;
        let rs = 1; if (cell.merge) { while (grid[i + rs]?.some(x => x.c === cell.c && x.merge === 'on')) rs++; cols[cell.c] = true; }
        const fill = attr(kid(cell.pr, 'shd'), 'fill'), va = val(cell.pr, 'vAlign'), css = [fill && fill !== 'auto' && `background-color:${cssVal('#' + fill)}`, va && va !== 'top' && `vertical-align:${va === 'center' ? 'middle' : 'bottom'}`].filter(Boolean).join(';');
        html += `<td data-tc="${tok('tc', cell.tc)}"${cell.span > 1 ? ` colspan="${cell.span}"` : ''}${rs > 1 ? ` rowspan="${rs}"` : ''}${css ? ` style="${css}"` : ''}>${blocks(cell.tc)}</td>`;
      }
      html += '</tr>';
    });
    return html + '</tbody></table>';
  }

  function blocks(parent) {
    let out = ''; const stack = []; // open lists: [{ tag, id }]
    const close = (n) => { while (stack.length > n) { out += `</li></${stack.pop().tag}>`; } };
    const els = Array.from(parent.children);
    els.forEach((el, i) => {
      if (el.localName === 'p') {
        const pPr = kid(el, 'pPr'), st = sheet.style(val(pPr, 'pStyle') || sheet.normal), l = listOf({ ...st.p, ...sheet.para(pPr) });
        const x = paragraph(el, l, els[i - 1], els[i + 1]);
        if (!l) { close(0); out += x.open + x.inner + `</${x.tag}>`; return; }
        const c = count[l.id] ||= []; c.length = Math.min(c.length, l.lvl + 1); c[l.lvl] = c[l.lvl] == null ? l.start : c[l.lvl] + 1;
        while (stack.length > l.lvl + 1 || (stack.length === l.lvl + 1 && stack[l.lvl].tag !== l.tag)) close(stack.length - 1);
        if (stack.length === l.lvl + 1) out += '</li>';
        while (stack.length < l.lvl + 1) { const top = stack.length === l.lvl; out += `<${l.tag}${l.type && top ? ` type="${l.type}"` : ''}${l.tag === 'ol' && top && c[l.lvl] > 1 ? ` start="${c[l.lvl]}"` : ''}>`; stack.push({ tag: l.tag, id: l.id }); if (!top) out += '<li class="om-gap">'; }
        out += x.open + x.inner; return;
      }
      close(0);
      if (el.localName === 'tbl') out += table(el);
      else if (el.localName === 'sdt' && kid(el, 'sdtContent')) { const n = tok('s', el); out += `<div data-s="${n}">${blocks(kid(el, 'sdtContent'))}</div>`; }
      else if (!['sectPr', 'tcPr'].includes(el.localName)) out += keep(null, el, el.localName === 'altChunk' ? box('Embedded document') : '', 'om-mk om-bk');
    });
    close(0); return out;
  }

  let html = blocks(body) || '<p><br></p>';
  if (notes.length) html += `<div class="footnotes om-note" contenteditable="false"><hr>${notes.map((n, i) => `<p style="font-size:9pt"><sup>${i + 1}</sup> ${esc(n)}</p>`).join('')}</div>`;

  /* page: the last section speaks for the document */
  const sect = kid(body, 'sectPr') || deep(body, 'sectPr').pop(), pg = kid(sect, 'pgSz'), w = +attr(pg, 'w') || 12240, h = +attr(pg, 'h') || 15840, page = { orient: w > h ? 'landscape' : 'portrait' };
  const sizes = { A4: 11906, Letter: 12240, Legal: 12240, A5: 8391 }, high = { A4: 16838, Letter: 15840, Legal: 20160, A5: 11906 };
  page.size = Object.keys(sizes).sort((a, b) => Math.abs(sizes[a] - Math.min(w, h)) + Math.abs(high[a] - Math.max(w, h)) - Math.abs(sizes[b] - Math.min(w, h)) - Math.abs(high[b] - Math.max(w, h)))[0];
  page.margin = Math.round((+attr(kid(sect, 'pgMar'), 'left') || 1440) / 15);
  const cn = +attr(kid(sect, 'cols'), 'num') || 1; if (cn > 1) page.columns = Math.min(cn, 3);
  const bg = attr(kid(doc.documentElement, 'background'), 'color'); if (bg && bg !== 'auto') page.pageColor = '#' + bg;
  for (const [k, tag] of [['header', 'headerReference'], ['footer', 'footerReference']]) {
    const ref = deep(body, tag).filter(e => attr(e, 'type') === 'default').pop(), rel = ref && rels.find(r => r.id === ref.getAttributeNS(REL, 'id')), d = rel && await pkg.doc(rel.path);
    if (d) page[k] = deep(d, 'p').map(headText).filter(t => t.trim()).join('   ');
  }
  return { html, src, page };
}
/** Header text with {page} / {pages} in place of the number fields. */
export function headText(p) {
  let out = '', mode = 0; // 1: inside a field's code, 2: inside its result
  for (const e of Array.from(p.getElementsByTagNameNS(W, '*'))) {
    if (e.localName === 'fldSimple') { const m = /\b(PAGE|NUMPAGES)\b/.exec(attr(e, 'instr') || ''); if (m) { out += m[1] === 'PAGE' ? '{page}' : '{pages}'; e.setAttribute('om-skip', 1); } }
    if (e.localName === 'fldChar') { const t = attr(e, 'fldCharType'); mode = t === 'begin' ? 1 : t === 'separate' ? (mode === 3 ? 3 : 2) : 0; }
    else if (e.localName === 'instrText') { const m = /\b(PAGE|NUMPAGES)\b/.exec(e.textContent); if (m) { out += m[1] === 'PAGE' ? '{page}' : '{pages}'; mode = 3; } }
    else if (e.localName === 't' && mode !== 3 && mode !== 1 && !e.closest('[om-skip]')) out += e.textContent;
    else if (e.localName === 'tab') out += ' ';
  }
  deep(p, 'fldSimple').forEach(e => e.removeAttribute('om-skip'));
  return out;
}
