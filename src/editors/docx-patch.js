// Saves edits into the original .docx. Paragraphs, cells and objects that were not touched are copied as they are;
// changed ones keep their own settings and get only the difference. Headers, footers, comments, charts, sections and
// styles therefore stay. The tokens in the HTML come from docx-read.js.
import { REL, kids, kid, deep, parseXml, make, add, openPackage } from '../core/package.js';
import { W, attr, val, headText } from './docx-read.js';
import { BLOCK, hex, styleFrom, paraOpts, imageData } from './docx-export.js';

const RPR = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath'];
const PPR = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'];
const TCPR = ['cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd', 'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark'];
const A4 = { A4: [11906, 16838], Letter: [12240, 15840], Legal: [12240, 20160], A5: [8391, 11906] };
const same = (a, b) => JSON.stringify(a ?? null) === JSON.stringify(b ?? null);
const HEADING = /^H[1-6]$/;

/**
 * src: from readDocx, with src.html0 = the editor's HTML right after opening
 * page0 / page: page settings then and now
 */
export async function patchDocx(src, html, { page0, page, keywords }) {
  const pkg = await openPackage(src.buf), out = src.doc.cloneNode(true), outRoot = out.documentElement, outBody = kid(outRoot, 'body'), px = outRoot.prefix ? outRoot.prefix + ':' : '';
  const el = (tag, attrs = {}) => { const e = out.createElementNS(W, px + tag); for (const k in attrs) if (attrs[k] != null) e.setAttributeNS(W, px + k, attrs[k]); return e; };
  const put = (parent, tag, attrs, order) => { kids(parent, tag).forEach(e => e.remove()); if (!attrs) return null; const e = el(tag, attrs), i = order.indexOf(tag); return parent.insertBefore(e, Array.from(parent.children).find(c => order.indexOf(c.localName) > i) || null); };
  const copy = (n) => out.importNode(n, true);
  const dom = (s) => new DOMParser().parseFromString(`<body>${s}</body>`, 'text/html').body;
  const now = dom(html), was = dom(src.html0);
  const get = (list, token) => (token?.startsWith(src.pre) ? src[list][parseInt(token.slice(src.pre.length), 10)] : undefined);
  const css = (s) => { const { shading, ...o } = s; return { ...o, bg: shading?.fill }; };
  const eff = (n, base) => { // look of an inline element, comment highlights aside
    if (n.classList?.contains('om-comment')) return base;
    const x = css(styleFrom(n, base.bg ? { ...base, shading: { fill: base.bg } } : base));
    if (n.style?.textDecoration === 'none') { delete x.underline; delete x.strike; } if (n.style?.fontStyle === 'normal') x.italics = false; if (n.style?.backgroundColor === 'transparent') delete x.bg;
    return x;
  };

  /* ---------- what each paragraph and run looked like when opened ---------- */
  const listKey = (li) => { if (li.nodeName !== 'LI') return null; let d = 0; for (let p = li.parentNode; p && !/^(TD|TH|BODY)$/.test(p.nodeName); p = p.parentNode) if (/^[UO]L$/.test(p.nodeName)) d++; return { tag: li.parentNode.nodeName, lvl: Math.max(0, d - 1) }; };
  const own = (n) => { const c = n.cloneNode(true); c.querySelectorAll('ul,ol').forEach(x => x.remove()); return c; };
  const sign = (n) => { const c = own(n); return n.nodeName + JSON.stringify(listKey(n)) + (n.getAttribute('style') || '') + c.innerHTML.replace(/(<br>)?$/, ''); };
  const first = new Map(), runWas = new Map(), cellWas = new Map(), tableWas = new Map();
  for (const n of was.querySelectorAll('[data-p]')) first.set(n.dataset.p, { sign: sign(n), look: eff(n, {}), para: paraOpts(n), tag: n.nodeName, list: listKey(n) });
  for (const n of was.querySelectorAll('[data-r]')) { const chain = []; for (let p = n; p && !p.dataset?.p; p = p.parentElement) chain.unshift(p); runWas.set(n.dataset.r + (n.dataset.x || ''), chain.reduce((s, x) => eff(x, s), {})); }
  for (const n of was.querySelectorAll('[data-tc]')) cellWas.set(n.dataset.tc, n.innerHTML);
  const shape = (t) => [...t.rows].map(r => [r.dataset.tr, [...r.cells].map(c => [c.dataset.tc, c.colSpan, c.rowSpan, c.getAttribute('style')])]);
  for (const n of was.querySelectorAll('[data-t]')) tableWas.set(n.dataset.t, JSON.stringify(shape(n)));

  // Changing a paragraph into a heading or a list makes the browser build a new block: find out which paragraph it was
  const there = new Set([...now.querySelectorAll('[data-p]')].map(n => n.dataset.p)), home = (sel) => was.querySelector(sel)?.closest('[data-p]')?.dataset.p;
  for (const n of now.querySelectorAll('p,div,h1,h2,h3,h4,h5,h6,li,blockquote,pre')) {
    if (n.dataset.p || n.dataset.s || n.closest('.om-note') || [...n.children].some(c => BLOCK.test(c.nodeName) && !/^[UO]L$/.test(c.nodeName))) continue;
    const x = [...n.querySelectorAll('[data-r],[data-k]')].find(e => e.closest('li,td,th,p,div') === n || !/^LI$/.test(n.nodeName)), k = x && (x.dataset.r ? 'r' : 'k'), id = x && home(`[data-${k}="${CSS.escape(x.dataset[k])}"]`);
    if (id && !there.has(id)) { n.dataset.p = id; there.add(id); }
  }

  /* ---------- comments ---------- */
  const cids = (d) => new Set([...d.querySelectorAll('span.om-comment[data-cid]')].map(n => n.dataset.cid)), left = cids(now), gone = new Set([...cids(was)].filter(id => !left.has(id)));
  let commentRoot = null, nextComment = 0; const fresh = new Map(), near = new Map(); // new comments; for old ones the last text they cover
  async function newComment(text) {
    if (!commentRoot) {
      const rel = (await pkg.rels(src.path)).find(r => r.type === 'comments'); let path = rel?.path;
      if (!path) { path = pkg.free('word/comments#.xml'); pkg.put(path, `<w:comments xmlns:w="${W}"/>`); await pkg.type(path, 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'); await pkg.relate(src.path, 'comments', path); }
      commentRoot = (await pkg.doc(path)).documentElement; nextComment = Math.max(-1, ...kids(commentRoot, 'comment').map(c => +attr(c, 'id') || 0)) + 1;
    }
    const id = String(nextComment++), d = commentRoot.ownerDocument, e = (t) => d.createElementNS(W, 'w:' + t), c = commentRoot.appendChild(e('comment'));
    for (const [k, v] of [['id', id], ['author', src.author || 'OfficeMate user'], ['date', new Date().toISOString().replace(/\.\d+Z/, 'Z')], ['initials', 'O']]) c.setAttributeNS(W, 'w:' + k, v);
    for (const line of text.split('\n')) { const t = c.appendChild(e('p')).appendChild(e('r')).appendChild(e('t')); t.textContent = line; t.setAttribute('xml:space', 'preserve'); }
    return id;
  }

  /* ---------- lists ---------- */
  let numRoot = null;
  async function newList(tag) {
    if (!numRoot) {
      const rel = (await pkg.rels(src.path)).find(r => r.type === 'numbering'); let path = rel?.path;
      if (!path) { path = pkg.free('word/numbering#.xml'); pkg.put(path, `<w:numbering xmlns:w="${W}"/>`); await pkg.type(path, 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml'); await pkg.relate(src.path, 'numbering', path); }
      numRoot = (await pkg.doc(path)).documentElement;
    }
    const top = (t, a) => Math.max(0, ...kids(numRoot, t).map(e => +attr(e, a) || 0)) + 1, aid = top('abstractNum', 'abstractNumId'), nid = top('num', 'numId');
    const fmt = (i) => (tag === 'UL' ? ['bullet', '•◦▪'[i % 3]] : [['decimal', 'lowerLetter', 'lowerRoman'][i % 3], `%${i + 1}.`]);
    const x = parseXml(`<w:x xmlns:w="${W}"><w:abstractNum w:abstractNumId="${aid}"><w:multiLevelType w:val="hybridMultilevel"/>${Array.from({ length: 9 }, (_, i) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt(i)[0]}"/><w:lvlText w:val="${fmt(i)[1]}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`).join('')}</w:abstractNum><w:num w:numId="${nid}"><w:abstractNumId w:val="${aid}"/></w:num></w:x>`).documentElement;
    numRoot.insertBefore(numRoot.ownerDocument.importNode(x.children[0], true), kids(numRoot, 'num')[0] || kid(numRoot, 'numIdMacAtCleanup'));
    numRoot.insertBefore(numRoot.ownerDocument.importNode(x.children[1], true), kid(numRoot, 'numIdMacAtCleanup')); return String(nid);
  }
  /** The numId a new or moved list item belongs to: that of its neighbours, or a new list. */
  async function listFor(li, ctx) {
    const { tag, lvl } = listKey(li), near = [...li.parentNode.children].find(x => x !== li && x.dataset?.p && first.get(x.dataset.p)?.list?.tag === tag);
    if (near) return src.pInfo[+near.dataset.p.slice(src.pre.length)].list.id;
    const key = tag + lvl; if (ctx.at !== li.parentNode && lvl === 0) ctx.ids = {}; ctx.at = lvl === 0 ? li.parentNode : ctx.at;
    return (ctx.ids[key] ||= Object.entries(ctx.ids).find(([k]) => k.startsWith(tag))?.[1] || await newList(tag));
  }

  /* ---------- runs ---------- */
  function dress(rPr, from, to) { // apply the difference between two looks
    const flag = (tag, v) => { for (const t of [tag, tag + 'Cs']) if (RPR.includes(t)) put(rPr, t, v ? {} : v === null ? null : { val: 0 }, RPR); };
    const d = (k) => !same(from[k] || null, to[k] || null);
    if (d('bold')) flag('b', !!to.bold); if (d('italics')) flag('i', !!to.italics);
    if (d('underline')) put(rPr, 'u', { val: to.underline ? 'single' : 'none' }, RPR);
    if (d('strike')) put(rPr, 'strike', to.strike ? {} : { val: 0 }, RPR);
    if (d('superScript') || d('subScript')) put(rPr, 'vertAlign', { val: to.superScript ? 'superscript' : to.subScript ? 'subscript' : 'baseline' }, RPR);
    if (d('color')) put(rPr, 'color', to.color ? { val: to.color } : null, RPR);
    if (d('bg')) { put(rPr, 'highlight', null, RPR); put(rPr, 'shd', to.bg ? { val: 'clear', color: 'auto', fill: to.bg } : null, RPR); }
    if (d('size')) for (const t of ['sz', 'szCs']) put(rPr, t, to.size ? { val: to.size } : null, RPR);
    if (d('font')) put(rPr, 'rFonts', to.font ? { ascii: to.font, hAnsi: to.font, cs: to.font } : null, RPR);
  }
  function run(token, look, ctx) {
    const s = get('r', token), r = el('r'), old = s && kid(s, 'rPr'), rPr = old ? copy(old) : el('rPr');
    dress(rPr, s ? runWas.get(token) || {} : {}, look);
    const extra = {}, over = {}; for (const k in ctx.look) if (!(k in look) && !same(ctx.look[k], ctx.look0[k])) { extra[k] = ctx.look[k]; over[k] = null; } // set on the whole paragraph
    if (Object.keys(extra).length) dress(rPr, over, extra);
    if (rPr.children.length) r.appendChild(rPr); return r;
  }
  function write(r, text, del) {
    for (const x of text.replace(/[\r\n]+/g, ' ').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').split(/(\t)/)) {
      if (!x) continue; if (x === '\t') { r.appendChild(el('tab')); continue; }
      const t = r.appendChild(el(del ? 'delText' : 't')); t.textContent = x; t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
    }
    return r;
  }
  let rev = 90000, pic = 90000;
  async function image(img, look, ctx, token) {
    const d = await imageData(img, ctx.width); if (!d) return null;
    const path = pkg.free(`word/media/om#.${d.type}`); pkg.zip.file(path, d.bytes); await pkg.defaultType(d.type, d.type === 'png' ? 'image/png' : 'image/jpeg');
    const id = await pkg.relate(src.path, 'image', path), n = ++pic, cx = d.w * 9525, cy = d.h * 9525, r = run(token, look, ctx), A = 'http://schemas.openxmlformats.org/drawingml/2006/main', P = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
    r.appendChild(copy(parseXml(`<w:drawing xmlns:w="${W}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${n}" name="Picture ${n}"/><a:graphic xmlns:a="${A}"><a:graphicData uri="${P}"><pic:pic xmlns:pic="${P}"><pic:nvPicPr><pic:cNvPr id="${n}" name="Picture ${n}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${id}" xmlns:r="${REL}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`).documentElement));
    return r;
  }
  function kept(n, k, look, ctx) {
    if (n.dataset.cid && gone.has(n.dataset.cid)) return null;
    if (!k.r) return copy(k.node);
    const r = el('r'), old = kid(k.r, 'rPr'), c = copy(k.node); if (old) r.appendChild(copy(old)); r.appendChild(c);
    if (n.nodeName === 'IMG' && k.w) { // resized picture
      const sw = n.style.width, w = /%$/.test(sw) ? ctx.width * parseFloat(sw) / 100 : parseFloat(sw);
      if (w && Math.abs(w - k.w) > 1) for (const e of [...deep(c, 'extent'), ...deep(c, 'ext')]) if (e.hasAttribute('cx')) { const f = w / k.w; e.setAttribute('cx', Math.round(e.getAttribute('cx') * f)); e.setAttribute('cy', Math.round(e.getAttribute('cy') * f)); }
    }
    return r;
  }
  async function runs(parent, look, ctx, token, res = []) {
    for (const n of Array.from(parent.childNodes)) {
      if (n.nodeType === 3) { if (n.data) { const r = write(run(token, look, ctx), n.data, ctx.del); if (r.lastElementChild?.localName !== 'rPr' && r.children.length) res.push(r); } continue; }
      if (n.nodeType !== 1 || /^[UO]L$/.test(n.nodeName)) continue;
      const k = get('k', n.dataset.k);
      if (k) { const x = kept(n, k, look, ctx); if (x) res.push(x); continue; }
      if (n.classList.contains('om-mk') || n.classList.contains('om-obj')) { if (n.textContent) res.push(write(run(null, look, ctx), n.textContent, ctx.del)); continue; } // pasted from elsewhere
      const tag = n.nodeName, inner = eff(n, look), t = n.dataset.r && get('r', n.dataset.r) ? n.dataset.r + (n.dataset.x || '') : token;
      if (tag === 'BR') { const more = (x) => { for (let y = x; y && y !== ctx.block; y = y.parentNode) for (let z = y.nextSibling; z; z = z.nextSibling) if (!/^[UO]L$/.test(z.nodeName) && (z.textContent || z.querySelector?.('img,br') || z.nodeName === 'IMG' || z.nodeName === 'BR')) return true; return false; }; if (n.dataset.b || more(n)) { const r = run(n.dataset.b || token, look, ctx); r.appendChild(el('br')); res.push(r); } } // a last <br> only props the line open
      else if (tag === 'IMG') { const r = await image(n, look, ctx, token); if (r) res.push(r); }
      else if (tag === 'A' && n.getAttribute('href') && (n.dataset.h || !n.getAttribute('href').startsWith('#'))) {
        const old = get('h', n.dataset.h), href = n.getAttribute('href'); let a;
        if (old && was.querySelector(`[data-h="${n.dataset.h}"]`)?.getAttribute('href') === href) a = out.importNode(old, false);
        else { a = el('hyperlink'); a.setAttributeNS(REL, 'r:id', await pkg.relate(src.path, 'hyperlink', href, true)); }
        (await runs(n, old ? inner : { ...inner, color: '1155CC', underline: {} }, ctx, t)).forEach(r => a.appendChild(r)); if (a.children.length) res.push(a);
      } else if ((tag === 'INS' || tag === 'DEL') && n.classList.contains('tc')) {
        const w = el(tag.toLowerCase(), { id: ++rev, author: n.dataset.au || src.author || 'OfficeMate user', date: (n.dataset.dt || new Date().toISOString()).replace(/\.\d+Z$/, 'Z') });
        (await runs(n, look, { ...ctx, del: tag === 'DEL' }, t)).forEach(r => w.appendChild(r)); if (w.children.length) res.push(w);
      } else if (n.classList.contains('om-comment') && n.dataset.c) {
        const key = n.dataset.cn, old = n.dataset.cid; let c = null;
        if (!old) { c = fresh.get(key) || { id: await newComment(n.dataset.c), left: key ? now.querySelectorAll(`[data-cn="${CSS.escape(key)}"]`).length : 1, n: 0 }; if (key) fresh.set(key, c); if (!c.n++) res.push(el('commentRangeStart', { id: c.id })); }
        await runs(n, look, ctx, t, res);
        if (old) near.set(old, res[res.length - 1] || near.get(old)); else if (c.n === c.left) { const r = el('r'); r.appendChild(el('commentReference', { id: c.id })); res.push(el('commentRangeEnd', { id: c.id }), r); }
      } else { if (BLOCK.test(tag) && res.length) { const r = run(null, look, ctx); r.appendChild(el('br')); res.push(r); } await runs(n, inner, ctx, t, res); }
    }
    return res;
  }

  /* ---------- paragraphs ---------- */
  const styleNamed = (re) => [...src.sheet.map].find(([, s]) => attr(s, 'type') === 'paragraph' && re.test(val(s, 'name') || ''))?.[0];
  async function headingStyle(n) {
    const id = styleNamed(new RegExp(`^heading ${n}$`, 'i')); if (id) return id;
    const rel = (await pkg.rels(src.path)).find(r => r.type === 'styles'), d = rel && await pkg.doc(rel.path); if (!d) return null;
    if (!kids(d.documentElement, 'style').some(s => attr(s, 'styleId') === 'Heading' + n)) {
      const [size, color] = [[40, '1F3864'], [32, '2F5496'], [26, '1F3763'], [24, '2F5496']][n - 1] || [22, '2F5496'];
      d.documentElement.appendChild(d.importNode(parseXml(`<w:style xmlns:w="${W}" w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/>${src.sheet.normal ? `<w:basedOn w:val="${src.sheet.normal}"/><w:next w:val="${src.sheet.normal}"/>` : ''}<w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="${n - 1}"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="${color}"/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr></w:style>`).documentElement, true));
    }
    return 'Heading' + n;
  }
  const made = []; // [source number, paragraph] in document order, for section breaks
  const used = new Set();
  async function para(n, ctx) {
    const token = n.dataset?.p, s = get('p', token), b = s && first.get(token), num = s ? +token.slice(src.pre.length) : -1, box = n.nodeName === 'LI' && n.parentNode.classList.contains('checklist'), list = box ? null : listKey(n);
    let p;
    if (s && b.sign === sign(n) && !used.has(token)) p = copy(s);
    else {
      p = el('p'); if (s) for (const a of Array.from(s.attributes)) if (!/paraId|textId/.test(a.localName)) p.setAttributeNS(a.namespaceURI, a.name, a.value);
      const pPr = s && kid(s, 'pPr') ? copy(kid(s, 'pPr')) : el('pPr'), tag = n.nodeName, tag0 = b?.tag, o = paraOpts(n), o0 = b?.para || {};
      if (list && !same(list, b?.list)) {
        const np = put(pPr, 'numPr', {}, PPR); np.appendChild(el('ilvl', { val: Math.min(list.lvl, 8) })); np.appendChild(el('numId', { val: await listFor(n, ctx.lists) })); put(pPr, 'ind', null, PPR);
        if (!kid(pPr, 'pStyle')) { const lp = styleNamed(/^list paragraph$/i); if (lp) put(pPr, 'pStyle', { val: lp }, PPR); }
      } else if (!list && b?.list) { put(pPr, 'numPr', null, PPR); if (src.sheet.style(src.pInfo[num].id).p.numId) { const np = put(pPr, 'numPr', {}, PPR); np.appendChild(el('numId', { val: 0 })); } put(pPr, 'ind', null, PPR); }
      if (HEADING.test(tag) ? tag !== tag0 : HEADING.test(tag0 || '')) { const id = HEADING.test(tag) ? await headingStyle(+tag[1]) : null; put(pPr, 'pStyle', id ? { val: id } : null, PPR); put(pPr, 'outlineLvl', null, PPR); }
      if (tag === 'BLOCKQUOTE' && tag0 !== tag) { const q = styleNamed(/^quote$/i); if (q) put(pPr, 'pStyle', { val: q }, PPR); else { put(pPr, 'ind', { left: 720 }, PPR); const bd = put(pPr, 'pBdr', {}, PPR); bd.appendChild(el('left', { val: 'single', sz: 12, space: 8, color: 'BBBBBB' })); } }
      if (!same(o.alignment, o0.alignment)) put(pPr, 'jc', { val: o.alignment === 'both' || o.alignment === 'justify' ? 'both' : o.alignment || 'left' }, PPR);
      if (!same(o.spacing, o0.spacing)) { const e = kid(pPr, 'spacing') || put(pPr, 'spacing', {}, PPR), x = o.spacing || {}, y = o0.spacing || {}; for (const k of ['before', 'after', 'line']) if (x[k] !== y[k] && x[k] != null) { e.setAttributeNS(W, px + k, x[k]); if (k === 'line') e.setAttributeNS(W, px + 'lineRule', 'auto'); } }
      if (!same(o.indent, o0.indent) && !list) { const e = kid(pPr, 'ind') || put(pPr, 'ind', {}, PPR), x = o.indent || {}; e.setAttributeNS(W, px + 'left', x.left || 0); for (const k of ['firstLine', 'hanging']) { e.removeAttributeNS(W, k); if (x[k]) e.setAttributeNS(W, px + k, x[k]); } }
      if (box && !kid(pPr, 'ind')) put(pPr, 'ind', { left: 360 }, PPR);
      kid(pPr, 'sectPr')?.remove(); if (pPr.children.length) p.appendChild(pPr);
      const look = eff(n, {}), c = { ...ctx, block: n, look, look0: b?.look || {} };
      if (tag === 'PRE') c.look = { ...look, font: look.font || 'Courier New' };
      if (tag === 'BLOCKQUOTE' && !s) c.look = { ...look, italics: true, color: look.color || '555555' };
      (await runs(n, {}, c, null)).forEach(r => p.appendChild(r));
      if (s) mend(p, s, token);
    }
    if (s) { used.add(token); made.push([num, p]); }
    return p;
  }
  /** Fields need their begin / separate / end marks. Editing can swallow the invisible ones: put the lost ones back. */
  function mend(p, s, p0) {
    const marks = (x) => [...deep(x, 'fldChar'), ...deep(x, 'instrText')], all = marks(s); if (!all.length) return;
    const have = marks(p); if (have.length === all.length) return;
    let bal = 0; all.forEach(e => { const t = attr(e, 'fldCharType'); bal += t === 'begin' ? 1 : t === 'end' ? -1 : 0; });
    have.forEach(e => e.parentNode?.remove());
    if (bal && !used.has(p0)) for (const e of all) { const r = el('r'); r.appendChild(copy(e)); p.appendChild(r); } // the field goes on in another paragraph
  }

  /* ---------- tables ---------- */
  async function cellBlocks(td, ctx, tc) {
    Array.from(tc.children).forEach(c => { if (c.localName !== 'tcPr') c.remove(); });
    (await blocks(td, ctx)).forEach(x => tc.appendChild(x)); if (tc.lastElementChild?.localName !== 'p') tc.appendChild(el('p')); return tc;
  }
  async function table(t, ctx) {
    const s = get('t', t.dataset.t);
    if (s && tableWas.get(t.dataset.t) === JSON.stringify(shape(t)) && !used.has(t.dataset.t)) {
      used.add(t.dataset.t); const c = copy(s), pairs = kids(s, 'tr').flatMap((r, i) => kids(r, 'tc').map((x, j) => [x, kids(kids(c, 'tr')[i], 'tc')[j]]));
      for (const td of [...t.rows].flatMap(r => [...r.cells])) { const cell = pairs.find(([x]) => x === get('tc', td.dataset.tc))[1]; if (td.innerHTML !== cellWas.get(td.dataset.tc)) await cellBlocks(td, { ...ctx, width: ctx.width / t.rows[0].cells.length }, cell); else for (const p of td.querySelectorAll('[data-p]')) used.add(p.dataset.p); }
      return c;
    }
    const rows = [...t.rows].filter(r => r.cells.length), span = (c) => +c.colSpan || 1; if (!rows.length) return null;
    const n = Math.max(...rows.map((r, i) => [...r.cells].reduce((a, c) => a + span(c), 0) + rows.slice(0, i).reduce((a, q, j) => a + [...q.cells].reduce((x, c) => x + (j + c.rowSpan > i ? span(c) : 0), 0), 0)));
    const o = el('tbl'); let pr = s && kid(s, 'tblPr') ? copy(kid(s, 'tblPr')) : null;
    if (!pr) { pr = el('tblPr'); pr.appendChild(el('tblW', { w: 5000, type: 'pct' })); const b = pr.appendChild(el('tblBorders')); for (const k of ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']) b.appendChild(el(k, { val: 'single', sz: 4, space: 0, color: '999999' })); }
    o.appendChild(pr);
    const g0 = s && kid(s, 'tblGrid'), old = kids(g0, 'gridCol').map(c => +attr(c, 'w') || 0), sum = old.reduce((a, b) => a + b, 0) || ctx.width * 15, same0 = old.length === n;
    const grid = o.appendChild(el('tblGrid')); for (let i = 0; i < n; i++) grid.appendChild(el('gridCol', { w: same0 ? old[i] : Math.round(sum / n) }));
    const open = []; // vertical merges that reach into the next rows
    for (const r of rows) {
      const tr = o.appendChild(el('tr')), rs = get('tr', r.dataset.tr); for (const t2 of ['tblPrEx', 'trPr']) if (kid(rs, t2)) tr.appendChild(copy(kid(rs, t2)));
      if (!same0) kids(kid(tr, 'trPr'), 'gridBefore').concat(kids(kid(tr, 'trPr'), 'gridAfter')).forEach(e => e.remove());
      let c = 0; const carry = () => { while (open[c]?.left > 0) { const m = open[c]; m.left--; const tc = tr.appendChild(el('tc')), p = tc.appendChild(el('tcPr')); if (m.span > 1) put(p, 'gridSpan', { val: m.span }, TCPR); put(p, 'vMerge', {}, TCPR); tc.appendChild(el('p')); c += m.span; } };
      for (const td of r.cells) {
        carry(); const ts = get('tc', td.dataset.tc), tc = tr.appendChild(el('tc')), w = span(td), p = ts && kid(ts, 'tcPr') ? copy(kid(ts, 'tcPr')) : el('tcPr'), bg = hex(td.style.backgroundColor || td.style.background);
        tc.appendChild(p); if (!same0) put(p, 'tcW', { w: Math.round(sum / n * w), type: 'dxa' }, TCPR);
        put(p, 'gridSpan', w > 1 ? { val: w } : null, TCPR); put(p, 'vMerge', td.rowSpan > 1 ? { val: 'restart' } : null, TCPR);
        if (bg !== hex(attr(kid(p, 'shd'), 'fill') ? '#' + attr(kid(p, 'shd'), 'fill') : '')) put(p, 'shd', bg ? { val: 'clear', color: 'auto', fill: bg } : null, TCPR);
        if (td.rowSpan > 1) open[c] = { left: td.rowSpan - 1, span: w };
        await cellBlocks(td, { ...ctx, width: ctx.width / n * w, th: td.nodeName === 'TH' }, tc); c += w;
      }
      carry();
    }
    if (s) used.add(t.dataset.t); return o;
  }

  /* ---------- blocks ---------- */
  async function blocks(parent, ctx) {
    const res = []; let loose = [];
    const flush = async () => { if (!loose.length) return; const p = parent.ownerDocument.createElement('p'); loose.forEach(x => p.appendChild(x.cloneNode(true))); loose = []; if (p.textContent.trim() || p.querySelector('img,[data-k]')) { if (ctx.th) p.style.fontWeight = 'bold'; res.push(await para(p, ctx)); } };
    for (const n of Array.from(parent.childNodes)) {
      if (n.nodeType === 3 || (n.nodeType === 1 && !BLOCK.test(n.nodeName))) {
        const k = n.nodeType === 1 && get('k', n.dataset.k); if (k && !k.r && n.classList.contains('om-bk')) { await flush(); res.push(copy(k.node)); continue; }
        if (n.nodeType === 1 || n.data.trim()) loose.push(n); continue;
      }
      if (n.nodeType !== 1) continue; await flush();
      const s = get('s', n.dataset.s), tag = n.nodeName;
      if (n.classList.contains('om-note')) continue;
      if (s) { const c = copy(s), box = kid(c, 'sdtContent'); while (box.firstChild) box.firstChild.remove(); (await blocks(n, ctx)).forEach(x => box.appendChild(x)); if (box.children.length) res.push(c); }
      else if (tag === 'TABLE') { const t = await table(n, ctx); if (t) { res.push(t); if (!n.dataset.t && !n.nextElementSibling) res.push(el('p')); } }
      else if (tag === 'UL' || tag === 'OL') for (const li of Array.from(n.children)) {
        if (/^[UO]L$/.test(li.nodeName)) { const w = n.ownerDocument.createElement('li'); li.replaceWith(w); w.className = 'om-gap'; w.appendChild(li); res.push(...await item(w, ctx)); } else res.push(...await item(li, ctx));
      }
      else if (tag === 'HR') { const p = el('p'), pg = n.classList.contains('pagebreak'); if (pg) p.appendChild(el('r')).appendChild(el('br', { type: 'page' })); else p.appendChild(el('pPr')).appendChild(el('pBdr')).appendChild(el('bottom', { val: 'single', sz: 6, space: 1, color: 'AAAAAA' })); res.push(p); }
      else if ([...n.children].some(c => BLOCK.test(c.nodeName))) res.push(...await blocks(n, ctx));
      else res.push(await para(n, ctx));
    }
    await flush(); return res;
  }
  async function item(li, ctx) {
    if (li.nodeName !== 'LI') { const w = li.ownerDocument.createElement('div'); w.appendChild(li.cloneNode(true)); return blocks(w, ctx); }
    const res = [], inner = [...li.children].filter(c => BLOCK.test(c.nodeName) && !/^[UO]L$/.test(c.nodeName));
    if (!li.classList.contains('om-gap') || own(li).textContent.trim()) {
      if (inner.length === 1 && !li.dataset.p) { if (inner[0].dataset.p) li.dataset.p = inner[0].dataset.p; while (inner[0].firstChild) li.insertBefore(inner[0].firstChild, inner[0]); inner[0].remove(); }
      res.push(await para(li, ctx));
    }
    for (const c of [...li.children].filter(x => /^[UO]L$/.test(x.nodeName))) { const w = [...c.children]; for (const x of w) res.push(...await item(x, ctx)); }
    return res;
  }

  const sections = src.p.map((p, i) => [i, kid(kid(p, 'pPr'), 'sectPr')]).filter(([, s]) => s);
  const last = kid(outBody, 'sectPr'), width = (A4[page.size] || A4.A4)[page.orient === 'landscape' ? 1 : 0] / 15 - 2 * page.margin;
  const list = await blocks(now, { width, lists: { ids: {} } });
  while (outBody.firstChild) outBody.firstChild.remove();
  list.forEach(x => outBody.appendChild(x)); if (last) outBody.appendChild(last);
  // every section break goes back to its paragraph, or to its place when that paragraph is gone
  deep(outBody, 'sectPr').filter(s => s !== last).forEach(s => s.remove());
  const top = made.filter(([, p]) => p.parentNode === outBody);
  for (const [i, s] of sections) {
    let at = top.filter(([n]) => n === i).pop()?.[1];
    if (!at || kid(kid(at, 'pPr'), 'sectPr')) { const prev = top.filter(([n]) => n <= i).pop()?.[1]; at = el('p'); outBody.insertBefore(at, prev ? prev.nextSibling : outBody.firstChild); }
    const pPr = kid(at, 'pPr') || at.insertBefore(el('pPr'), at.firstChild), next = kid(pPr, 'pPrChange'); pPr.insertBefore(copy(s), next);
  }
  mendComments(); mendFields();
  if (gone.size) { const rel = (await pkg.rels(src.path)).find(r => r.type === 'comments'), d = rel && await pkg.doc(rel.path); kids(d?.documentElement, 'comment').filter(c => gone.has(attr(c, 'id'))).forEach(c => c.remove()); }
  const seen = new Set(); for (const e of deep(outBody, 'bookmarkStart')) { const id = attr(e, 'id'); if (seen.has(id)) e.remove(); seen.add(id); } // a copied paragraph copies its bookmark

  await pageSettings();
  if (keywords != null) await setKeywords(pkg, keywords);
  pkg.zip.remove(src.path); pkg.put(src.path, new XMLSerializer().serializeToString(out));
  return pkg.bytes('application/vnd.openxmlformats-officedocument.wordprocessingml.document');

  /** Deleted comments leave no marks; a comment whose marks were typed over gets them back. */
  function mendComments() {
    const marks = (t) => deep(outBody, t), drop = (e) => (e.localName === 'commentReference' ? e.parentNode : e).remove(), by = new Map();
    for (const t of ['commentRangeStart', 'commentRangeEnd', 'commentReference']) for (const e of marks(t)) { const id = attr(e, 'id'); if (gone.has(id)) { drop(e); continue; } const o = by.get(id) || by.set(id, {}).get(id); if (o[t]) drop(e); else o[t] = e; }
    for (const id of new Set([...left, ...by.keys()])) {
      const o = by.get(id) || {}, { commentRangeStart: a, commentRangeEnd: b, commentReference: c } = o;
      if (!c) { const at = b || near.get(id) || a, r = el('r'); if (!at?.parentNode) continue; r.appendChild(el('commentReference', { id })); at.parentNode.insertBefore(r, at.nextSibling); }
      if (!a !== !b) (a || b).remove();
    }
  }
  /** Field marks must pair up over the whole text; what lost its partner goes. */
  function mendFields() {
    const open = [], drop = (list) => list.forEach(e => e.parentNode?.remove());
    for (const e of Array.from(outBody.getElementsByTagNameNS(W, '*')).filter(x => x.localName === 'fldChar' || x.localName === 'instrText')) {
      const t = attr(e, 'fldCharType'); if (t === 'begin') open.push([e]); else if (!open.length) drop([e]); else if (t === 'end') open.pop(); else open[open.length - 1].push(e);
    }
    open.forEach(drop);
  }

  /* ---------- page setup, header, footer, watermark ---------- */
  async function pageSettings() {
    const ch = (k) => !same(page[k] || '', page0[k] || ''), all = deep(outBody, 'sectPr'), sect = last || all[all.length - 1] || outBody.appendChild(el('sectPr'));
    const SECT = ['headerReference', 'footerReference', 'footnotePr', 'endnotePr', 'type', 'pgSz', 'pgMar', 'paperSrc', 'pgBorders', 'lnNumType', 'pgNumType', 'cols', 'formProt', 'vAlign', 'noEndnote', 'titlePg', 'textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings', 'sectPrChange'];
    for (const s of all.length ? all : [sect]) {
      if (ch('size') || ch('orient')) { let [w, h] = A4[page.size] || A4.A4; if (page.orient === 'landscape') [w, h] = [h, w]; put(s, 'pgSz', { w, h, orient: page.orient === 'landscape' ? 'landscape' : null }, SECT); }
      if (ch('margin')) { const m = kid(s, 'pgMar') || put(s, 'pgMar', { header: 708, footer: 708, gutter: 0 }, SECT); for (const k of ['top', 'right', 'bottom', 'left']) m.setAttributeNS(W, px + k, page.margin * 15); }
      if (ch('columns')) put(s, 'cols', page.columns > 1 ? { num: page.columns, space: 720 } : { space: 720 }, SECT);
    }
    if (ch('pageColor')) {
      kid(outRoot, 'background')?.remove(); const c = hex(page.pageColor);
      if (c && c !== 'FFFFFF') {
        outRoot.insertBefore(el('background', { color: c }), outRoot.firstChild);
        const rel = (await pkg.rels(src.path)).find(r => r.type === 'settings'), d = rel && await pkg.doc(rel.path); if (d && !kid(d.documentElement, 'displayBackgroundShape')) d.documentElement.insertBefore(make(d.documentElement, 'displayBackgroundShape'), Array.from(d.documentElement.children).find(e => !['writeProtection', 'view', 'zoom', 'removePersonalInformation', 'removeDateAndTime', 'doNotDisplayPageBoundaries'].includes(e.localName)) || null);
      }
    }
    if (ch('header') || ch('watermark')) await edge('header', async (r, P) => {
      if (ch('header')) line(r, P, page.header, '{595959}');
      if (ch('watermark')) { kids(r, 'p').filter(p => deep(p, 'color').some(c => attr(c, 'val') === 'E3E3E3')).forEach(p => p.remove()); if (page.watermark) r.appendChild(P(page.watermark, 'center', 'E3E3E3', 96, true)); }
    });
    if (ch('footer') || ch('pageNum')) await edge('footer', async (r, P) => {
      if (ch('footer')) line(r, P, page.footer);
      if (ch('pageNum')) { kids(r, 'p').filter(p => /^(\{page\}|Page \{page\} of \{pages\})$/.test(headText(p).trim())).forEach(p => p.remove()); if (page.pageNum) r.appendChild(P(page.pageNum === 'xofy' ? 'Page {page} of {pages}' : '{page}', page.pageNum === 'xofy' ? 'center' : page.pageNum, null, 18)); }
    });
    /** Replace the text line, keep pictures and lines around it. */
    function line(r, P, text) {
      const texts = deep(r, 'p').filter(p => headText(p).trim() && !deep(p, 'color').some(c => attr(c, 'val') === 'E3E3E3')), at = texts[0], p = text ? P(text, 'center', '595959', 18) : null;
      if (at && p) { const pPr = kid(at, 'pPr'); if (pPr) { kid(p, 'pPr')?.remove(); p.insertBefore(pPr.cloneNode(true), p.firstChild); } at.parentNode.insertBefore(p, at); } else if (p) r.insertBefore(p, kids(r, 'p')[0] || null);
      texts.forEach(t => { if (deep(t, 'drawing').length || deep(t, 'pict').length) deep(t, 't').forEach(x => { x.textContent = ''; }); else if (t.parentNode === r || (t === at && p)) t.remove(); else kids(t, 'r').concat(kids(t, 'hyperlink'), kids(t, 'fldSimple')).forEach(x => x.remove()); });
    }
    async function edge(kind, fn) {
      const refs = deep(outBody, kind + 'Reference').filter(e => attr(e, 'type') === 'default'), rels = await pkg.rels(src.path); let path = refs.length ? rels.find(x => x.id === refs[refs.length - 1].getAttributeNS(REL, 'id'))?.path : null;
      if (!path) {
        path = pkg.free(`word/${kind}#.xml`); pkg.put(path, `<w:${kind === 'header' ? 'hdr' : 'ftr'} xmlns:w="${W}"/>`); await pkg.type(path, `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`);
        const id = await pkg.relate(src.path, kind, path), e = put(sect, kind + 'Reference', { type: 'default' }, SECT); e.setAttributeNS(REL, 'r:id', id);
      }
      const r = (await pkg.doc(path)).documentElement, X = (x) => r.ownerDocument.importNode(parseXml(`<w:x xmlns:w="${W}">${x}</w:x>`).documentElement.firstElementChild, true), esc = (t) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;');
      const P = (text, al, color, size, bold) => { const pr = `<w:rPr>${bold ? '<w:b/>' : ''}${color ? `<w:color w:val="${color}"/>` : ''}<w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr>`; return X(`<w:p><w:pPr><w:jc w:val="${al}"/></w:pPr>${text.split(/(\{pages?\})/).filter(Boolean).map(t => (/^\{pages?\}$/.test(t) ? `<w:fldSimple w:instr=" ${t === '{page}' ? 'PAGE' : 'NUMPAGES'} "><w:r>${pr}<w:t>1</w:t></w:r></w:fldSimple>` : `<w:r>${pr}<w:t xml:space="preserve">${esc(t)}</w:t></w:r>`)).join('')}</w:p>`); };
      await fn(r, P); if (!kid(r, 'p')) r.appendChild(X('<w:p/>'));
    }
  }
}

/** The app's own page settings travel in the file's keywords, next to any keywords already there. */
async function setKeywords(pkg, text) {
  const CP = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties', rel = (await pkg.rels('')).find(r => r.type === 'core-properties'); let d = rel && await pkg.doc(rel.path);
  if (!d) { d = pkg.put('docProps/core.xml', `<cp:coreProperties xmlns:cp="${CP}"/>`); await pkg.type('docProps/core.xml', 'application/vnd.openxmlformats-package.core-properties+xml'); const r = await pkg.doc('_rels/.rels'); add(r.documentElement, 'Relationship', { Id: 'rIdOmCore', Type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', Target: 'docProps/core.xml' }); }
  let k = kid(d.documentElement, 'keywords'); if (!k) k = d.documentElement.appendChild(d.createElementNS(CP, 'cp:keywords'));
  if (!k.textContent.trim() || /^om-layout:/.test(k.textContent)) k.textContent = text; // someone's own keywords stay
}
