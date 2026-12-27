// Saves edits into the original .pptx: slides, pictures, charts, tables, masters and animations that were not touched
// stay as they are. Things made in the app are built by the normal exporter ("donor" file) and moved in from there.
import { REL, kids, kid, deep, parseXml, relsPath, openPackage } from '../core/package.js';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main', P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const TR = { fade: '<p:fade/>', push: '<p:push dir="l"/>', cover: '<p:cover dir="l"/>', wipe: '<p:wipe dir="r"/>', split: '<p:split orient="vert" dir="out"/>', zoom: '<p:zoom/>' };
const RPR = ['ln', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'effectLst', 'effectDag', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'];
const SPPR = ['xfrm', 'custGeom', 'prstGeom', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'];
const PPR = ['lnSpc', 'spcBef', 'spcAft', 'buClrTx', 'buClr', 'buSzTx', 'buSzPct', 'buSzPts', 'buFontTx', 'buFont', 'buNone', 'buAutoNum', 'buChar', 'buBlip', 'tabLst', 'defRPr', 'extLst'];
const FILLS = /^(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)$/, SHARED = /^(image|slideLayout|slideMaster|notesMaster|slide|hyperlink|video|audio|media|theme|tags)$/;
const same = (a, b) => JSON.stringify(a ?? null) === JSON.stringify(b ?? null);
const near = (a, b) => Math.abs((a || 0) - (b || 0)) < 0.05;
const dom = (s) => new DOMParser().parseFromString(`<body>${s || ''}</body>`, 'text/html').body;
const hex = (c) => { if (!c) return null; if (c[0] === '#') return c.slice(1, 7).toUpperCase(); const m = /(\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?/.exec(c); return m && m[4] !== '0' ? [m[1], m[2], m[3]].map(v => (+v).toString(16).padStart(2, '0')).join('').toUpperCase() : null; };
const alphaOf = (c) => (/^#[0-9a-f]{8}$/i.test(c || '') ? Math.round(parseInt(c.slice(7), 16) / 255 * 100000) : null);

/**
 * src: from readPptx, with src.base = { theme, bg, footer, slides } as it was right after opening
 * deck: as it is now · donor(list): builds a normal .pptx with one slide per { slide, si, elements } · bgOf(deck, slide): the colour shown
 * keywords: the app's own settings, or null when the file needs none
 */
export async function patchPptx(src, deck, { donor, bgOf, keywords }) {
  const pkg = await openPackage(src.buf), pres = await pkg.doc(src.main), base = src.base, { sx, sy, PT } = src;
  const el = (tag, attrs = {}, ns = A) => { const e = document.implementation.createDocument(ns, (ns === A ? 'a:' : 'p:') + tag).documentElement; for (const k in attrs) if (attrs[k] != null) e.setAttribute(k, attrs[k]); return e; };
  const put = (parent, node, order) => { const n = parent.ownerDocument.importNode(node, true), i = order.indexOf(n.localName); return parent.insertBefore(n, Array.from(parent.children).find(c => order.indexOf(c.localName) > i) || null); };
  const drop = (parent, re) => Array.from(parent?.children || []).filter(c => re.test(c.localName)).forEach(c => c.remove());
  const solid = (c, alpha) => { const f = el('solidFill'), k = f.appendChild(f.ownerDocument.createElementNS(A, 'a:srgbClr')); k.setAttribute('val', hex(c)); const a = alpha ?? alphaOf(c); if (a != null && a < 100000) k.appendChild(f.ownerDocument.createElementNS(A, 'a:alpha')).setAttribute('val', a); return f; };
  const effect = (kind, c) => { const f = el('effectLst'), x = f.ownerDocument, q = f.appendChild(x.createElementNS(A, kind === 'glow' ? 'a:glow' : 'a:outerShdw')); if (kind === 'glow') q.setAttribute('rad', 101600); else for (const [k, v] of [['blurRad', 76200], ['dist', 50800], ['dir', 3000000], ['algn', 'tl'], ['rotWithShape', 0]]) q.setAttribute(k, v); const s = q.appendChild(x.createElementNS(A, 'a:srgbClr')); s.setAttribute('val', kind === 'glow' ? hex(c) || 'FFC000' : '000000'); s.appendChild(x.createElementNS(A, 'a:alpha')).setAttribute('val', kind === 'glow' ? 60000 : 35000); return f; };

  /* ---------- parts from another package, or a second copy of one of ours ---------- */
  const typeOf = async (p, path) => { const root = (await p.doc('[Content_Types].xml')).documentElement, o = Array.from(root.children).find(e => e.getAttribute('PartName') === '/' + path); if (o) return [o.getAttribute('ContentType'), true]; const x = path.split('.').pop().toLowerCase(), d = Array.from(root.children).find(e => e.localName === 'Default' && (e.getAttribute('Extension') || '').toLowerCase() === x); return [d?.getAttribute('ContentType'), false]; };
  /** Copies a part with everything under it. `map`: parts that must point at something else. */
  async function bring(from, path, map = new Map(), scale = null) {
    if (map.has(path)) return map.get(path);
    const [type, own] = await typeOf(from, path), to = pkg.free(path.replace(/\d*(\.\w+)$/, 'Om#$1')); map.set(path, to);
    if (/\.(xml|vml)$/.test(path) && !/embeddings/.test(path)) { const d = await from.doc(path); if (d) { let x = new XMLSerializer().serializeToString(d); if (scale && /chart/.test(path)) x = x.replace(/ sz="(\d+)"/g, (m, v) => ` sz="${Math.round(v * scale)}"`); pkg.put(to, x); } } else { const f = from.zip.file(path); if (!f) return null; pkg.zip.file(to, await f.async('uint8array')); }
    if (own) await pkg.type(to, type); else if (type) await pkg.defaultType(to.split('.').pop().toLowerCase(), type);
    const rels = await from.rels(path);
    if (rels.length) {
      const x = pkg.put(relsPath(to), '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>').documentElement;
      for (const r of rels) { const e = x.appendChild(x.ownerDocument.importNode(r.el, true)); if (r.ext) continue; const t = map.get(r.path) || (from === pkg && SHARED.test(r.type) ? r.path : await bring(from, r.path, map, scale)); if (t) e.setAttribute('Target', '/' + t); else e.remove(); }
    }
    return to;
  }
  /** Moves the relationships a node uses to the slide it now lives on. */
  async function adopt(node, from, fromRels, to, scale) {
    const seen = new Map();
    for (const e of [node, ...Array.from(node.getElementsByTagName('*'))]) for (const a of Array.from(e.attributes)) if (a.namespaceURI === REL && a.value) {
      const r = fromRels.find(x => x.id === a.value); if (!r) continue;
      if (!seen.has(r.id)) { const t = r.ext ? r.path : from === pkg && SHARED.test(r.type) ? r.path : await bring(from, r.path, new Map(), scale); seen.set(r.id, await relate(to, r.el.getAttribute('Type'), t, r.ext)); }
      a.value = seen.get(r.id);
    }
    return node;
  }
  async function relate(p, type, target, ext) { const id = await pkg.relate(p, 'x', target, ext); Array.from((await pkg.doc(relsPath(p))).documentElement.children).find(e => e.getAttribute('Id') === id).setAttribute('Type', type); return id; }

  /* ---------- what the exporter has to make ---------- */
  const F = deck.footer, footChanged = !same(F, base.footer), usedSlide = new Set(), plan = [];
  deck.slides.forEach((s, si) => {
    const own = s.k != null && src.slides[s.k], copy = own && usedSlide.has(s.k); if (own) usedSlide.add(s.k);
    const b = own ? base.slides[s.k] : null, was = new Map((b?.elements || []).filter(e => e.k != null).map(e => [e.k, e])), makes = [];
    for (const e of s.elements) { if (e.role === 'imgph') continue; const w = e.k != null && was.get(e.k); if (!w || w.type !== e.type || w.src !== e.src || (e.type === 'chart' && !same(w.chart, e.chart)) || (e.type === 'shape' && w.shape !== e.shape) || (w.tbl && !sameTable(w.html, e.html))) makes.push(e); }
    const bg = !own || bgOf(deck, s) !== bgOf(base, b) || (s.bgImg || null) !== (b.bgImg || null), foot = !own || footChanged || (src.slides[s.k].foot && (copy || si !== s.k)), notes = !!s.notes && (!own || (!b.notes && s.notes !== b.notes));
    plan.push({ s, si, own, copy, b, was, makes, bg, foot, notes, need: !own || makes.length || bg || (foot && F) || notes });
  });
  function sameTable(a, b) { const ids = (h) => [...dom(h).querySelectorAll('[data-t],[data-c]')].map(n => n.dataset.t || n.dataset.c).join(); const x = dom(b); return ids(a) === ids(b) && x.querySelectorAll('table').length === 1 && !x.querySelector('td:not([data-c])'); }
  const asked = plan.filter(p => p.need), D = asked.length ? await openPackage(await donor(asked.map(p => ({ slide: p.s, si: p.si, elements: p.makes })))) : null;
  const dMain = D && await D.rels('ppt/presentation.xml'), dIds = D && kids(kid((await D.doc('ppt/presentation.xml')).documentElement, 'sldIdLst'), 'sldId'), KX = src.sw / 9144000, KY = src.sh / 5143500;
  for (let i = 0; i < asked.length; i++) { const p = asked[i]; p.from = dMain.find(r => r.id === dIds[i].getAttributeNS(REL, 'id')).path; p.rels = await D.rels(p.from); p.doc = await D.doc(p.from); }
  /** A shape from the donor, at this presentation's own size. */
  async function take(p, match, path) {
    const res = [];
    for (const node of Array.from(deep(p.doc, 'spTree')[0].children).filter(n => match(deep(n, 'cNvPr')[0]?.getAttribute('name') || ''))) {
      const n = node.cloneNode(true), S = (sel, attrs) => { for (const e of deep(n, sel)) for (const [k, f] of attrs) if (e.getAttribute(k)) e.setAttribute(k, Math.round(e.getAttribute(k) * f)); };
      S('off', [['x', KX], ['y', KY]]); S('ext', [['cx', KX], ['cy', KY]]); S('gridCol', [['w', KX]]); S('tr', [['h', KY]]); S('ln', [['w', KX]]); S('bodyPr', [['lIns', KX], ['rIns', KX], ['tIns', KY], ['bIns', KY]]); for (const t of ['rPr', 'endParaRPr', 'defRPr']) S(t, [['sz', KX]]);
      res.push(await adopt(n, D, p.rels, path, KX));
    }
    return res;
  }

  /* ---------- text ---------- */
  const look = (n, l) => {
    const o = { ...l }, t = n.nodeName, st = n.style || {};
    if (t === 'B' || t === 'STRONG') o.bold = true; if (t === 'I' || t === 'EM') o.italic = true; if (t === 'U') o.underline = true; if (t === 'S' || t === 'STRIKE' || t === 'DEL') o.strike = true; if (t === 'SUP') o.base = 30000; if (t === 'SUB') o.base = -25000;
    if (t === 'FONT') { if (n.color) o.color = hex(n.color); if (n.getAttribute('face')) o.font = n.getAttribute('face'); }
    if (st.fontWeight) o.bold = st.fontWeight === 'bold' || +st.fontWeight >= 600; if (st.fontStyle) o.italic = st.fontStyle === 'italic';
    const deco = st.textDecorationLine || st.textDecoration; if (/underline/.test(deco)) o.underline = true; if (/line-through/.test(deco)) o.strike = true;
    if (st.color) o.color = hex(st.color) || o.color; if (st.backgroundColor) o.bg = hex(st.backgroundColor); if (st.fontFamily) o.font = st.fontFamily.split(',')[0].replace(/['"]/g, '').trim();
    if (st.fontSize) { const v = parseFloat(st.fontSize); o.size = /em$/.test(st.fontSize) ? l.size * v : /%$/.test(st.fontSize) ? l.size * v / 100 : /pt$/.test(st.fontSize) ? v / 0.75 : v || l.size; } return o;
  };
  const rootLook = (e) => ({ bold: !!e.bold, italic: !!e.italic, underline: !!e.underline, size: e.fontSize || 24, color: hex(e.color), font: e.font || null, fx: e.fx ? e.fx + (e.fxColor || '') : null });
  function dress(rPr, from, to) {
    const d = (k) => !same(from[k] || null, to[k] || null), set = (k, v) => rPr.setAttribute(k, v);
    if (d('bold')) set('b', to.bold ? 1 : 0); if (d('italic')) set('i', to.italic ? 1 : 0); if (d('underline')) set('u', to.underline ? 'sng' : 'none'); if (d('strike')) set('strike', to.strike ? 'sngStrike' : 'noStrike'); if (d('base')) set('baseline', to.base || 0);
    if (!near(from.size, to.size)) set('sz', Math.max(100, Math.round(to.size / PT * 100)));
    if (d('color') && to.color) { drop(rPr, FILLS); put(rPr, solid('#' + to.color), RPR); }
    if (d('bg')) { drop(rPr, /^highlight$/); if (to.bg) { const h = el('highlight'); h.appendChild(h.ownerDocument.createElementNS(A, 'a:srgbClr')).setAttribute('val', to.bg); put(rPr, h, RPR); } }
    if (d('font')) { drop(rPr, /^(latin|cs)$/); if (to.font) for (const t of ['latin', 'cs']) put(rPr, el(t, { typeface: to.font }), RPR); }
    if (d('fx')) { drop(rPr, /^(effectLst|ln)$/); const [, k, c] = /^([a-z]+)(.*)$/.exec(to.fx || '') || []; if (k === 'outline') { const ln = el('ln', { w: 15875 }); ln.appendChild(ln.ownerDocument.importNode(solid(c || '#000000'), true)); put(rPr, ln, RPR); } else if (k) put(rPr, effect(k === 'glow' ? 'glow' : 'shadow', c), RPR); }
  }
  /**
   * Writes edited html into a txBody. `w`, `e`: the box before and now (its own size, colour… apply to all letters);
   * `rootWas`, `root`: the html before and now; at(n): the slide's node with that number.
   */
  function writeText(tx, w, e, rootWas, root, at) {
    const doc = tx.ownerDocument, L0 = rootLook(w), L1 = rootLook(e), boxSame = same(L0, L1) && (w.align || 'left') === (e.align || 'left') && (w.lh || null) === (e.lh || null);
    if (boxSame && rootWas && rootWas.innerHTML === root.innerHTML) return;
    const chain = (n, top, l) => { const c = []; for (let q = n; q && q !== top; q = q.parentElement) c.unshift(q); return c.reduce((o, x) => look(x, o), l); };
    const was = new Map(), wasP = new Map();
    if (rootWas) { for (const n of rootWas.querySelectorAll('[data-r],[data-k]')) was.set(n.dataset.r || n.dataset.k, chain(n, rootWas, L0)); for (const n of rootWas.querySelectorAll('[data-p]')) wasP.set(n.dataset.p, { html: n.outerHTML, tag: n.nodeName, list: n.parentNode.nodeName, align: n.style.textAlign || w.align || 'left', lvl: Math.round((parseFloat(n.style.marginLeft) || 0) / 1.2) }); }
    const N = (tag, a = {}) => { const x = doc.createElementNS(A, 'a:' + tag); for (const k in a) if (a[k] != null) x.setAttribute(k, a[k]); return x; }, used = new Set(), out = [];
    const mk = (kind, l, token) => { // a run dressed like the one it came from
      const s = token != null && at(token), r = N(kind), old = s && kid(s, 'rPr'), rPr = old ? doc.importNode(old, true) : N('rPr', { lang: 'en-US' }); dress(rPr, s ? was.get(token) || L0 : { size: -1 }, l); r.appendChild(rPr); return r;
    };
    function runs(n, l, token, res) {
      for (const c of Array.from(n.childNodes)) {
        if (c.nodeType === 3) { const t = c.data.replace(/[\r\n]+/g, ' '); if (t) { const r = mk('r', l, token); r.appendChild(N('t')).textContent = t; res.push(r); } continue; }
        if (c.nodeType !== 1 || /^[UO]L$/.test(c.nodeName)) continue; const l2 = look(c, l), t = c.dataset.r ?? token;
        if (c.dataset.k && at(c.dataset.k)) { const f = doc.importNode(at(c.dataset.k), true), rPr = kid(f, 'rPr') || f.insertBefore(N('rPr'), f.firstChild); dress(rPr, was.get(c.dataset.k) || L0, l2); res.push(f); }
        else if (c.nodeName === 'BR') res.push(mk('br', l2, c.dataset.r ?? null)); else runs(c, l2, t, res);
      }
      return res;
    }
    function para(n, kind, lvl) {
      const token = n.dataset?.p, s = token != null && at(token), b = s && wasP.get(token), l = look(n, L1), align = n.style?.textAlign || e.align || 'left';
      if (boxSame && b && b.html === n.outerHTML && !used.has(token) && (kind || 'DIV') === (b.tag === 'LI' ? b.list : 'DIV')) { used.add(token); out.push(doc.importNode(s, true)); return; }
      used.add(token); const p = N('p'), pPr = s && kid(s, 'pPr') ? doc.importNode(kid(s, 'pPr'), true) : N('pPr'), bWas = b ? (b.tag === 'LI' ? b.list : null) : undefined;
      if (align !== (b ? b.align : 'left')) pPr.setAttribute('algn', { center: 'ctr', right: 'r', justify: 'just' }[align] || 'l');
      if (kind !== (bWas ?? null) || (!b && !rootWas)) { drop(pPr, /^bu(None|AutoNum|Char|Blip|Font)$/); if (kind) { if (!pPr.getAttribute('marL')) { pPr.setAttribute('marL', 342900 * (lvl + 1)); pPr.setAttribute('indent', -342900); } if (kind === 'UL') put(pPr, el('buFont', { typeface: 'Arial' }), PPR); put(pPr, kind === 'OL' ? el('buAutoNum', { type: 'arabicPeriod' }) : el('buChar', { char: '•' }), PPR); } else { put(pPr, el('buNone'), PPR); pPr.setAttribute('marL', 0); pPr.setAttribute('indent', 0); } }
      if ((w.lh || null) !== (e.lh || null) && e.lh) { drop(pPr, /^lnSpc$/); const x = el('lnSpc'); x.appendChild(x.ownerDocument.createElementNS(A, 'a:spcPct')).setAttribute('val', Math.round(e.lh * 100000)); put(pPr, x, PPR); }
      if (pPr.attributes.length || pPr.children.length) p.appendChild(pPr);
      const list = runs(n, l, null, []); while (list.length && list[list.length - 1].localName === 'br' && n.lastChild?.nodeName === 'BR' && !n.lastChild.dataset.r) list.pop(); // a last <br> only props the line open
      list.forEach(r => p.appendChild(r)); const end = s && kid(s, 'endParaRPr'); if (end) p.appendChild(doc.importNode(end, true)); else if (!list.length) { const x = N('endParaRPr', { lang: 'en-US' }); dress(x, { size: -1 }, l); p.appendChild(x); } out.push(p);
    }
    const B = /^(DIV|P|UL|OL|LI|H[1-6]|TABLE|BLOCKQUOTE|SECTION)$/;
    (function blocks(n, kind, lvl) {
      let loose = []; const flush = () => { if (loose.some(x => x.nodeType === 1 || x.data.trim())) { const d = n.ownerDocument.createElement('div'); loose.forEach(x => d.appendChild(x.cloneNode(true))); para(d, null, 0); } loose = []; };
      for (const c of Array.from(n.childNodes)) {
        if (c.nodeType !== 1 || !B.test(c.nodeName)) { if (c.nodeType === 1 || c.nodeType === 3) loose.push(c); continue; } flush();
        if (/^[UO]L$/.test(c.nodeName)) for (const li of Array.from(c.children)) { if (/^[UO]L$/.test(li.nodeName)) { const d = n.ownerDocument.createElement('div'); d.appendChild(li.cloneNode(true)); blocks(d, null, lvl + 1); } else { const only = [...li.children].filter(x => /^(DIV|P)$/.test(x.nodeName)); if (only.length === 1 && li.children.length === 1) { if (!li.dataset.p && only[0].dataset.p) li.dataset.p = only[0].dataset.p; only[0].replaceWith(...only[0].childNodes); } para(li, c.nodeName, lvl); for (const sub of [...li.children].filter(x => /^[UO]L$/.test(x.nodeName))) { const d = n.ownerDocument.createElement('div'); d.appendChild(sub.cloneNode(true)); blocks(d, null, lvl + 1); } } }
        else if ([...c.children].some(x => B.test(x.nodeName))) blocks(c, kind, lvl); else para(c, null, 0);
      }
      flush();
    })(root, null, 0);
    kids(tx, 'p').forEach(p => p.remove()); if (!out.length) out.push(N('p')); out.forEach(p => tx.appendChild(p));
  }

  /* ---------- one element of a slide ---------- */
  function patchElement(node, w, e, at) {
    const doc = node.ownerDocument, spPr = kid(node, 'spPr');
    /* place and size: only the difference is applied, so groups, flips and exact numbers stay */
    if (!(near(w.x, e.x) && near(w.y, e.y) && near(w.w, e.w) && near(w.h, e.h) && near(w.rot, e.rot))) {
      let kx = 1, ky = 1, rot = 0; for (let g = node.parentNode; g && g.localName !== 'spTree'; g = g.parentNode) if (g.localName === 'grpSp') { const x = kid(kid(g, 'grpSpPr'), 'xfrm'), a = kid(x, 'ext'), b = kid(x, 'chExt'); if (a && b) { kx *= a.getAttribute('cx') / (b.getAttribute('cx') || 1); ky *= a.getAttribute('cy') / (b.getAttribute('cy') || 1); } rot += (+x?.getAttribute('rot') || 0) / 60000; }
      const all = node.localName === 'AlternateContent' ? Array.from(node.children).flatMap(c => Array.from(c.children)) : [node];
      for (const n of all) {
        const pr = kid(n, 'spPr') || kid(n, 'grpSpPr'), frame = n.localName === 'graphicFrame'; let xf = frame ? kid(n, 'xfrm') : kid(pr, 'xfrm');
        if (!xf) { if (!pr && !frame) continue; xf = frame ? n.insertBefore(doc.createElementNS(P, 'p:xfrm'), n.children[1] || null) : put(pr, el('xfrm'), SPPR); const o = xf.appendChild(doc.createElementNS(A, 'a:off')), x = xf.appendChild(doc.createElementNS(A, 'a:ext')); o.setAttribute('x', Math.round(w.x / sx)); o.setAttribute('y', Math.round(w.y / sy)); x.setAttribute('cx', Math.round(w.w / sx)); x.setAttribute('cy', Math.round(w.h / sy)); if (w.rot) xf.setAttribute('rot', Math.round(w.rot * 60000)); }
        const o = kid(xf, 'off'), x = kid(xf, 'ext'), v = (q, k) => +q.getAttribute(k) || 0, fw = w.w ? e.w / w.w : 1, fh = w.h ? e.h / w.h : 1, line = e.type === 'shape' && e.shape === 'line';
        const cx = line ? v(x, 'cx') * fw : v(x, 'cx') + (all.length > 1 ? v(x, 'cx') * (fw - 1) : (e.w - w.w) / sx / kx), cy = line ? v(x, 'cy') * fw : v(x, 'cy') + (all.length > 1 ? v(x, 'cy') * (fh - 1) : (e.h - w.h) / sy / ky);
        const a = -rot * Math.PI / 180, dx = (e.x + e.w / 2 - w.x - w.w / 2) / sx / kx, dy = (e.y + e.h / 2 - w.y - w.h / 2) / sy / ky, mx = v(o, 'x') + v(x, 'cx') / 2 + dx * Math.cos(a) - dy * Math.sin(a), my = v(o, 'y') + v(x, 'cy') / 2 + dx * Math.sin(a) + dy * Math.cos(a);
        o.setAttribute('x', Math.round(mx - cx / 2)); o.setAttribute('y', Math.round(my - cy / 2)); x.setAttribute('cx', Math.max(0, Math.round(cx))); x.setAttribute('cy', Math.max(0, Math.round(cy)));
        if (!near(w.rot, e.rot)) { const r = Math.round((((v(xf, 'rot') / 60000 + (e.rot || 0) - (w.rot || 0)) % 360) + 360) % 360 * 60000); if (r) xf.setAttribute('rot', r); else xf.removeAttribute('rot'); }
        const tbl = deep(n, 'tbl')[0]; if (tbl && frame) { for (const c of deep(tbl, 'gridCol')) c.setAttribute('w', Math.round(v(c, 'w') * fw)); if (!near(w.h, e.h)) for (const r of kids(tbl, 'tr')) r.setAttribute('h', Math.round(v(r, 'h') * fh)); }
      }
    }
    /* look */
    if (spPr && e.type === 'shape' && e.shape !== 'line' && (!same(w.fill, e.fill) || !same(w.opacity, e.opacity))) { drop(spPr, FILLS); put(spPr, e.fill ? solid(e.fill, e.opacity != null ? Math.round(e.opacity * 100000) : undefined) : el('noFill'), SPPR); }
    if (spPr && e.type === 'text' && e.fill && !same(w.fill, e.fill)) { drop(spPr, FILLS); put(spPr, solid(e.fill), SPPR); }
    if (spPr && (!same(w.stroke, e.stroke) || !near(w.strokeW, e.strokeW))) {
      const ln = kid(spPr, 'ln') || put(spPr, el('ln'), SPPR); if (!near(w.strokeW, e.strokeW) && e.strokeW) ln.setAttribute('w', Math.round(e.strokeW / sx));
      if (!same(w.stroke, e.stroke)) { drop(ln, FILLS); ln.insertBefore(doc.importNode(e.stroke ? solid(e.stroke) : el('noFill'), true), ln.firstChild); }
    }
    if (spPr && !!w.shadow !== !!e.shadow) { drop(spPr, /^effectLst$/); put(spPr, e.shadow ? effect('shadow') : el('effectLst'), SPPR); }
    if (e.type === 'image') {
      const blip = kid(kid(node, 'blipFill'), 'blip'); if (blip && !same(w.opacity, e.opacity)) { drop(blip, /^alphaModFix$/); if (e.opacity != null && e.opacity < 1) blip.insertBefore(doc.importNode(el('alphaModFix', { amt: Math.round(e.opacity * 100000) }), true), blip.firstChild); }
      if (!same(w.radius, e.radius)) { drop(spPr, /^(prst|cust)Geom$/); const g = el('prstGeom', { prst: e.radius >= 50 ? 'ellipse' : e.radius ? 'roundRect' : 'rect' }), av = g.appendChild(g.ownerDocument.createElementNS(A, 'a:avLst')); if (e.radius && e.radius < 50) { const gd = av.appendChild(g.ownerDocument.createElementNS(A, 'a:gd')); gd.setAttribute('name', 'adj'); gd.setAttribute('fmla', `val ${Math.round(e.radius * 1000)}`); } put(spPr, g, SPPR); }
      if (!same([w.border, w.borderColor], [e.border, e.borderColor])) { drop(spPr, /^ln$/); if (e.border) { const ln = el('ln', { w: Math.round(e.border / sx) }); ln.appendChild(ln.ownerDocument.importNode(solid(e.borderColor || '#000000'), true)); put(spPr, ln, SPPR); } }
    }
    /* words */
    if (w.tbl) { const a = dom(w.html), b = dom(e.html); for (const td of b.querySelectorAll('[data-c]')) { const tc = at(td.dataset.c), t0 = a.querySelector(`[data-c="${td.dataset.c}"]`), inside = (box, c) => { const l = look(c, rootLook(box)); return { ...box, bold: l.bold, italic: l.italic, underline: l.underline, fontSize: l.size, color: l.color && '#' + l.color, font: l.font, align: c.style.textAlign || box.align }; }; if (tc && t0) writeText(kid(tc, 'txBody'), inside(w, t0), inside(e, td), t0, td, at); } return; }
    if (typeof e.html !== 'string' || e.type === 'image' || e.shape === 'line') return;
    if (!same(w.html || '', e.html) || !same(rootLook(w), rootLook(e)) || (w.align || 'left') !== (e.align || 'left') || (w.valign || 'top') !== (e.valign || 'top') || (w.lh || null) !== (e.lh || null)) {
      if (!e.html && !w.html) return;
      let tx = kid(node, 'txBody'); if (!tx) { tx = doc.createElementNS(P, 'p:txBody'); const bp = tx.appendChild(doc.createElementNS(A, 'a:bodyPr')); bp.setAttribute('wrap', 'square'); bp.setAttribute('anchor', 'ctr'); tx.appendChild(doc.createElementNS(A, 'a:lstStyle')); node.insertBefore(tx, kid(node, 'extLst')); }
      const fresh = !w.html; writeText(tx, fresh && w.fontSize == null ? { align: 'left' } : w, e, fresh ? null : dom(w.html), dom(e.html), at);
      if ((w.valign || 'top') !== (e.valign || 'top')) kid(tx, 'bodyPr')?.setAttribute('anchor', { middle: 'ctr', bottom: 'b' }[e.valign] || 't');
    }
  }
  /** An animation aimed at a deleted shape makes PowerPoint call the file damaged. */
  function pruneTiming(doc, gone) {
    for (const t of deep(doc, 'spTgt').filter(x => gone.has(x.getAttribute('spid')))) {
      let par = t.parentNode; while (par && !(par.localName === 'par' && kid(par, 'cTn')?.hasAttribute('presetClass')) && par.localName !== 'timing') par = par.parentNode;
      if (!par || par.localName === 'timing') { par = t.closest('*').parentNode; while (par && !/^(par|seq|audio|video|cmd|set)$/.test(par.localName)) par = par.parentNode; }
      while (par && par.localName !== 'timing') { const up = par.parentNode; par.remove(); if (up.children.length || up.localName !== 'childTnLst') break; par = up.parentNode?.parentNode; }
    }
    deep(doc, 'bldLst').forEach(b => { Array.from(b.children).filter(x => gone.has(x.getAttribute('spid'))).forEach(x => x.remove()); if (!b.children.length) b.remove(); });
    if (deep(doc, 'timing').length && !deep(doc, 'spTgt').length) deep(doc, 'timing').forEach(t => t.remove());
    for (const k of ['stCxn', 'endCxn']) deep(doc, k).filter(x => gone.has(x.getAttribute('id'))).forEach(x => x.remove());
  }

  /* ---------- slides ---------- */
  const sldLst = kid(pres.documentElement, 'sldIdLst') || pres.documentElement.insertBefore(pres.createElementNS(P, 'p:sldIdLst'), kid(pres.documentElement, 'sldSz')), oldIds = kids(sldLst, 'sldId'), presRels = await pkg.rels(src.main), pathOf = (e) => presRels.find(r => r.id === e.getAttributeNS(REL, 'id'))?.path;
  let notesMaster = null, nextId = Math.max(255, ...oldIds.map(e => +e.getAttribute('id') || 0)) + 1; const order = [];
  const addSlide = async (path) => { const e = pres.createElementNS(P, 'p:sldId'); e.setAttribute('id', nextId++); e.setAttributeNS(REL, 'r:id', await pkg.relate(src.main, 'slide', path)); return e; };
  const originals = new Map(); for (const p of plan) if (p.copy && !originals.has(p.s.k)) originals.set(p.s.k, null);
  for (const k of originals.keys()) { const path = src.slides[k].path, notes = (await pkg.rels(path)).find(r => r.type === 'notesSlide'); originals.set(k, { xml: new XMLSerializer().serializeToString(await pkg.doc(path)), notes }); }
  for (const p of plan) {
    const { s, own, b } = p; let path, doc, nodes;
    if (own && !p.copy) { path = own.path; doc = await pkg.doc(path); order.push(oldIds.find(e => pathOf(e) === path)); nodes = Array.from(doc.getElementsByTagName('*')); }
    else if (own) { // a second copy of a slide, with its own charts and notes
      path = pkg.free('ppt/slides/slideOm#.xml'); doc = pkg.put(path, originals.get(s.k).xml); nodes = Array.from(doc.getElementsByTagName('*')); await pkg.type(path, 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml');
      const rx = pkg.put(relsPath(path), '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>').documentElement, map = new Map([[own.path, path]]);
      for (const r of await pkg.rels(own.path)) { if (/^rIdOm/.test(r.id) || /^comments/.test(r.type)) continue; const e = rx.appendChild(rx.ownerDocument.importNode(r.el, true)); if (!r.ext) e.setAttribute('Target', '/' + (SHARED.test(r.type) ? r.path : await bring(pkg, r.path, map))); }
      order.push(await addSlide(path));
    } else {
      path = pkg.free('ppt/slides/slideOm#.xml'); doc = pkg.put(path, `<p:sld xmlns:a="${A}" xmlns:r="${REL}" xmlns:p="${P}"${s.under ? '' : ' showMasterSp="0"'}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`); nodes = [];
      await pkg.type(path, 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml'); const lays = []; for (const x of Object.keys(pkg.zip.files).filter(n => /^ppt\/slideLayouts\/[^/]+\.xml$/.test(n))) lays.push([x, (await pkg.doc(x)).documentElement.getAttribute('type')]);
      const like = s.under?.split('|')[1]; await pkg.relate(path, 'slideLayout', lays.some(l => l[0] === like) ? like : (lays.find(l => l[1] === 'blank') || lays[0])[0]); order.push(await addSlide(path));
    }
    const root = doc.documentElement, cSld = kid(root, 'cSld'), tree = kid(cSld, 'spTree'), at = (i) => nodes[+i], idOf = (n) => deep(n, 'cNvPr')[0];
    let free = Math.max(1, ...deep(doc, 'cNvPr').map(e => +e.getAttribute('id') || 0)) + 1; const place = [], usedK = new Set(), gone = new Set();
    const fresh = (n) => { for (const e of [idOf(n)].filter(Boolean)) e.setAttribute('id', free++); return n; };
    const asWas = new Map(), seenK = new Set(); for (const e of s.elements) if (e.k != null && nodes.length) { if (seenK.has(e.k)) asWas.set(e.k, at(e.k).cloneNode(true)); seenK.add(e.k); } // duplicated elements start from the untouched original
    for (const e of s.elements) {
      if (e.role === 'imgph') continue;
      const w = e.k != null && p.was.get(e.k), node = w && at(e.k);
      if (p.makes.includes(e)) { const old = node && !usedK.has(e.k) ? node : null, news = await take(p, (n) => n === 'om:' + e.id, path); for (const n of news) { const x = fresh(doc.importNode(n, true)); if (old && n === news[0]) { idOf(x)?.setAttribute('id', idOf(old).getAttribute('id')); old.parentNode.insertBefore(x, old); } place.push(x); } if (old && news.length) { usedK.add(e.k); old.remove(); } continue; } // a replaced shape keeps its number: animations point at it
      let n = node;
      if (usedK.has(e.k)) { n = fresh(asWas.get(e.k).cloneNode(true)); place.push(n); }
      else { usedK.add(e.k); place.push(n); }
      patchElement(n, w, e, at); const c = idOf(n); if (c && e.id !== 's' + c.getAttribute('id') && c.getAttribute('name') !== 'om:' + e.id) c.setAttribute('name', 'om:' + e.id);
    }
    /* gone */
    for (const w of p.was.values()) if (!usedK.has(w.k)) { const n = at(w.k); if (!n?.parentNode) continue; for (const c of deep(n, 'cNvPr')) gone.add(c.getAttribute('id')); let up = n.parentNode; n.remove(); while (up?.localName === 'grpSp' && !Array.from(up.children).some(c => /^(sp|pic|cxnSp|graphicFrame|grpSp|AlternateContent)$/.test(c.localName))) { const q = up.parentNode; up.remove(); up = q; } }
    if (gone.size) pruneTiming(doc, gone);
    /* order: walk the wanted sequence; move a node only when it is not already behind its predecessor */
    const topOf = (n) => { let t = n; while (t.parentNode && t.parentNode !== tree) t = t.parentNode; return t.parentNode === tree ? t : null; }, tail = kid(tree, 'extLst'); let prev = null;
    for (const n of place) {
      const parent = n.parentNode && n.parentNode !== tree && n.parentNode.localName === 'grpSp' ? n.parentNode : tree, before = parent === tree ? (prev && topOf(prev)) : prev?.parentNode === parent ? prev : null;
      if (!n.parentNode || (parent !== tree && before && !(before.compareDocumentPosition(n) & 4))) parent.insertBefore(n, before ? before.nextSibling : n.parentNode ? n : firstShape(parent) || tail);
      else if (parent === tree && before && !(before.compareDocumentPosition(n) & 4)) tree.insertBefore(n, before.nextSibling);
      prev = n;
    }
    /* background, footer, transition, visibility, notes */
    if (p.bg) { kid(cSld, 'bg')?.remove(); const g = deep(p.doc, 'bg')[0]; if (g) cSld.insertBefore(await adopt(doc.importNode(g, true), D, p.rels, path), cSld.firstChild); }
    if (p.foot) { Array.from(tree.children).filter(n => idOf(n)?.getAttribute('name') === 'om:foot').forEach(n => n.remove()); if (p.from) for (const n of await take(p, (x) => x === 'om:foot', path)) tree.insertBefore(fresh(doc.importNode(n, true)), tail); }
    if (!same(s.tr, b?.tr)) {
      deep(doc, 'transition').forEach(t => { let q = t; while (q.parentNode !== root) q = q.parentNode; q.remove(); });
      if (s.tr && (TR[s.tr.type] || s.tr.adv)) { const d = s.tr.dur || 0.7, t = parseXml(`<p:transition xmlns:p="${P}" spd="${d <= 0.5 ? 'fast' : d >= 1 ? 'slow' : 'med'}"${s.tr.adv ? ` advTm="${Math.round(s.tr.adv * 1000)}"` : ''}>${TR[s.tr.type] || ''}</p:transition>`).documentElement; root.insertBefore(doc.importNode(t, true), kid(root, 'timing') || kid(root, 'extLst')); }
    }
    if (!!s.hidden !== !!b?.hidden) { if (s.hidden) root.setAttribute('show', '0'); else root.removeAttribute('show'); }
    if ((s.notes || '') !== (b?.notes || '')) await writeNotes(p, path, s.notes || '');
  }
  function firstShape(parent) { return Array.from(parent.children).find(c => !/^(nvGrpSpPr|grpSpPr)$/.test(c.localName)); }

  async function writeNotes(p, path, words) {
    const rel = (await pkg.rels(path)).find(r => r.type === 'notesSlide');
    if (rel) {
      const d = await pkg.doc(rel.path), sp = deep(d, 'sp').find(x => deep(x, 'ph')[0]?.getAttribute('type') === 'body'), tx = kid(sp, 'txBody'); if (!tx) return;
      const rPr = deep(tx, 'rPr')[0]; kids(tx, 'p').forEach(x => x.remove());
      for (const line of words.split('\n')) { const q = tx.appendChild(d.createElementNS(A, 'a:p')); if (!line) continue; const r = q.appendChild(d.createElementNS(A, 'a:r')); if (rPr) r.appendChild(rPr.cloneNode(true)); r.appendChild(d.createElementNS(A, 'a:t')).textContent = line; } return;
    }
    const from = p.rels?.find(r => r.type === 'notesSlide')?.path; if (!from) return;
    const dm = (await D.rels(from)).find(r => r.type === 'notesMaster')?.path; let master = presRels.find(r => r.type === 'notesMaster')?.path || notesMaster;
    if (!master) { // the first notes in this file
      master = notesMaster = await bring(D, dm); const list = pres.createElementNS(P, 'p:notesMasterIdLst'), e = list.appendChild(pres.createElementNS(P, 'p:notesMasterId')); e.setAttributeNS(REL, 'r:id', await pkg.relate(src.main, 'notesMaster', master)); pres.documentElement.insertBefore(list, kid(pres.documentElement, 'handoutMasterIdLst') || sldLst);
    }
    await pkg.relate(path, 'notesSlide', await bring(D, from, new Map([[p.from, path], [dm, master]])));
  }

  /* ---------- the list of slides ---------- */
  const lost = oldIds.filter(e => !order.includes(e)), lostIds = new Set(lost.map(e => e.getAttribute('id'))), lostPaths = new Set(lost.map(pathOf));
  while (sldLst.firstChild) sldLst.firstChild.remove(); order.forEach(e => sldLst.appendChild(e));
  for (const e of lost) presRels.find(r => r.id === e.getAttributeNS(REL, 'id'))?.el.remove();
  for (const e of Array.from(pres.documentElement.getElementsByTagName('*'))) if (e.localName === 'sldId' && e.parentNode !== sldLst && lostIds.has(e.getAttribute('id'))) e.remove(); else if (e.localName === 'sld' && e.parentNode?.localName === 'sldLst' && lost.some(x => x.getAttributeNS(REL, 'id') === e.getAttributeNS(REL, 'id'))) e.remove();
  const sect = deep(pres, 'sectionLst')[0]; if (sect) { const listed = new Set(deep(sect, 'sldId').map(e => e.getAttribute('id'))), ls = deep(sect, 'sldIdLst'); order.forEach(e => { const id = e.getAttribute('id'); if (!listed.has(id) && ls.length) { const x = ls[ls.length - 1].appendChild(pres.createElementNS(sect.namespaceURI, (sect.prefix ? sect.prefix + ':' : '') + 'sldId')); x.setAttribute('id', id); } }); }
  if (lostPaths.size) {
    for (const x of lostPaths) for (const r of await pkg.rels(x)) if (r.type === 'notesSlide') lostPaths.add(r.path);
    for (const n of pkg.names().filter(f => /^ppt\/(slides|notesSlides)\/_rels\//.test(f))) { // links to a deleted slide
      const part = n.replace('_rels/', '').replace(/\.rels$/, ''); if (lostPaths.has(part)) continue; const dead = (await pkg.rels(part)).filter(r => !r.ext && lostPaths.has(r.path)); if (!dead.length) continue;
      const d = await pkg.doc(part); for (const r of dead) { Array.from(d.getElementsByTagName('*')).filter(e => e.getAttributeNS(REL, 'id') === r.id).forEach(e => e.remove()); r.el.remove(); }
    }
    for (const x of lostPaths) { pkg.drop(x); pkg.drop(relsPath(x)); await pkg.type(x, null); }
  }
  await sweep();
  if (keywords != null) await writeKeywords(pkg, keywords);
  return pkg.bytes('application/vnd.openxmlformats-officedocument.presentationml.presentation');

  /** Pictures, charts and notes nobody points at any more leave the file. */
  async function sweep() {
    const live = new Set(['[Content_Types].xml', '_rels/.rels']), todo = (await pkg.rels('')).filter(r => !r.ext).map(r => r.path);
    while (todo.length) {
      const x = todo.pop(); if (live.has(x)) continue; live.add(x); if (!pkg.has(relsPath(x))) continue; live.add(relsPath(x));
      const xml = /^ppt\/slides\//.test(x) ? new XMLSerializer().serializeToString(await pkg.doc(x)) : null;
      for (const r of await pkg.rels(x)) { if (xml && /^(image|chart|chartEx|diagram\w*|oleObject|package|media|video|audio|hyperlink|slide)$/.test(r.type) && r.type !== 'diagramDrawing' && !xml.includes(`"${r.id}"`)) { r.el.remove(); continue; } if (!r.ext) todo.push(r.path); }
    }
    for (const n of pkg.names()) if (!live.has(n) && /^ppt\/(slides|notesSlides|charts|embeddings|media|diagrams|drawings)\//.test(n)) { pkg.drop(n); if (!/\.rels$/.test(n)) await pkg.type(n, null); }
  }
}

async function writeKeywords(pkg, words) {
  const CP = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties', rel = (await pkg.rels('')).find(r => r.type === 'core-properties'), d = rel && await pkg.doc(rel.path); if (!d) return;
  const k = kid(d.documentElement, 'keywords') || d.documentElement.appendChild(d.createElementNS(CP, 'cp:keywords')); if (!k.textContent.trim() || /^om-deck:/.test(k.textContent)) k.textContent = words;
}
