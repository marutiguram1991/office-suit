// Convert editor HTML into a real .docx (OOXML) using the `docx` library.
import {
  Document, Packer, Paragraph, TextRun, InsertedTextRun, DeletedTextRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell, WidthType,
  ImageRun, ExternalHyperlink, LevelFormat, BorderStyle, PageBreak, ShadingType, PageOrientation, Header, Footer, PageNumber,
} from 'docx';

export const PX_TO_TWIP = 15; // 1px @96dpi = 15 twips
const HEAD = { H1: HeadingLevel.HEADING_1, H2: HeadingLevel.HEADING_2, H3: HeadingLevel.HEADING_3, H4: HeadingLevel.HEADING_4, H5: HeadingLevel.HEADING_5, H6: HeadingLevel.HEADING_6 };
const ALIGN = { center: AlignmentType.CENTER, right: AlignmentType.RIGHT, justify: AlignmentType.JUSTIFIED, left: AlignmentType.LEFT, start: AlignmentType.LEFT, end: AlignmentType.RIGHT };
export const BLOCK = /^(P|DIV|H[1-6]|UL|OL|LI|TABLE|BLOCKQUOTE|HR|PRE|SECTION|ARTICLE|HEADER|FOOTER)$/;

export function hex(c) {
  if (!c) return undefined;
  c = c.trim();
  if (c === 'transparent' || c === 'inherit' || c === 'initial') return undefined;
  if (c[0] === '#') { let x = c.slice(1); if (x.length === 3) x = x.split('').map(ch => ch + ch).join(''); return x.slice(0, 6).toUpperCase(); }
  const m = /rgba?\(([^)]+)\)/.exec(c);
  if (m) { const p = m[1].split(',').map(s => parseFloat(s)); if (p.length > 3 && p[3] === 0) return undefined; return p.slice(0, 3).map(v => Math.round(v).toString(16).padStart(2, '0')).join('').toUpperCase(); }
  const named = { red: 'FF0000', blue: '0000FF', green: '008000', black: '000000', white: 'FFFFFF', yellow: 'FFFF00', gray: '808080', grey: '808080', orange: 'FFA500', purple: '800080' };
  return named[c.toLowerCase()];
}
function fontSizeHalfPts(v) {
  if (!v) return undefined;
  const n = parseFloat(v);
  if (/pt$/.test(v)) return Math.round(n * 2);
  if (/px$/.test(v)) return Math.round(n * 0.75 * 2);
  if (/em$/.test(v)) return Math.round(n * 11 * 2);
  const map = { 'x-small': 15, small: 20, medium: 24, large: 28, 'x-large': 36, 'xx-large': 48 };
  return map[v];
}

export function dataUrlToBytes(src) {
  const m = /^data:([^;]+);base64,(.*)$/.exec(src);
  if (!m) return null;
  const bin = atob(m[2]); const u = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
  return { bytes: u, mime: m[1] };
}
/** → { bytes, type, w, h } in CSS pixels, or null */
export async function imageData(img, maxWidthPx) {
  let src = img.getAttribute('src') || '';
  let info = dataUrlToBytes(src);
  const el = await new Promise(res => { const i = new Image(); i.onload = () => res(i); i.onerror = () => res(null); i.src = src; });
  if (!el) return null;
  // convert anything that isn't png/jpg (webp, gif, svg, remote) to png through a canvas
  if (!info || !/png|jpe?g/.test(info.mime)) {
    try {
      const c = document.createElement('canvas'); c.width = el.naturalWidth; c.height = el.naturalHeight;
      c.getContext('2d').drawImage(el, 0, 0); info = dataUrlToBytes(c.toDataURL('image/png'));
    } catch { return null; }
  }
  let w = el.naturalWidth, h = el.naturalHeight;
  const sw = img.style.width;
  if (sw && sw.endsWith('%')) { const f = parseFloat(sw) / 100; const nw = maxWidthPx * f; h = h * nw / w; w = nw; }
  else if (sw && sw.endsWith('px')) { const nw = parseFloat(sw); h = h * nw / w; w = nw; }
  if (w > maxWidthPx) { h = h * maxWidthPx / w; w = maxWidthPx; }
  return { type: /png/.test(info.mime) ? 'png' : 'jpg', bytes: info.bytes, w: Math.round(w), h: Math.round(h) };
}
async function imageRun(img, maxWidthPx) {
  const d = await imageData(img, maxWidthPx);
  return d && new ImageRun({ type: d.type, data: d.bytes, transformation: { width: d.w, height: d.h } });
}

export function styleFrom(el, base) {
  const s = { ...base };
  const tag = el.nodeName;
  if (tag === 'B' || tag === 'STRONG' || tag === 'TH') s.bold = true;
  if (tag === 'I' || tag === 'EM') s.italics = true;
  if (tag === 'U') s.underline = {};
  if (tag === 'S' || tag === 'STRIKE' || (tag === 'DEL' && !el.classList?.contains('tc'))) s.strike = true;
  if (tag === 'SUP') s.superScript = true;
  if (tag === 'SUB') s.subScript = true;
  if (tag === 'CODE') s.font = 'Courier New';
  if (el.classList?.contains('dropcap')) { s.size = 66; s.bold = true; }
  if (tag === 'FONT') { if (el.color) s.color = hex(el.color); if (el.face) s.font = el.face.split(',')[0].replace(/['"]/g, ''); }
  const st = el.style;
  if (st) {
    if (st.fontWeight && (st.fontWeight === 'bold' || +st.fontWeight >= 600)) s.bold = true;
    if (st.fontWeight === 'normal') s.bold = false;
    if (st.fontStyle === 'italic') s.italics = true;
    if (/underline/.test(st.textDecoration || st.textDecorationLine)) s.underline = {};
    if (/line-through/.test(st.textDecoration || st.textDecorationLine)) s.strike = true;
    if (st.color) s.color = hex(st.color) || s.color;
    const bg = hex(st.backgroundColor); if (bg && bg !== 'FFFFFF') s.shading = { type: ShadingType.CLEAR, fill: bg, color: 'auto' };
    if (st.fontSize) s.size = fontSizeHalfPts(st.fontSize) || s.size;
    if (st.fontFamily) s.font = st.fontFamily.split(',')[0].replace(/['"]/g, '').trim();
  }
  return s;
}

/** Collect inline runs from a node tree. */
let REV_ID = 0;
async function runsOf(node, style, ctx) {
  const out = [];
  for (const n of node.childNodes) {
    if (n.nodeType === 3) {
      const text = n.data.replace(/[\r\n]+/g, ' ');
      if (text && style._tc) { const { _tc, ...st } = style; const o = { text, ...st, id: ++REV_ID, author: _tc.au, date: _tc.dt }; out.push(_tc.k === 'ins' ? new InsertedTextRun(o) : new DeletedTextRun(o)); }
      else if (text) { const { _tc, ...st } = style; out.push(new TextRun({ text, ...st })); }
    } else if (n.nodeType === 1) {
      const tag = n.nodeName;
      if (tag === 'BR') out.push(new TextRun({ text: '', break: 1, ...style }));
      else if (tag === 'IMG') { const r = await imageRun(n, ctx.contentWidth); if (r) out.push(r); }
      else if (tag === 'A' && n.getAttribute('href') && !n.getAttribute('href').startsWith('#')) {
        const children = await runsOf(n, { ...styleFrom(n, style), color: '1155CC', underline: {} }, ctx);
        out.push(new ExternalHyperlink({ link: n.getAttribute('href'), children: children.filter(c => c instanceof TextRun) }));
      } else if ((tag === 'INS' || tag === 'DEL') && n.classList.contains('tc')) out.push(...await runsOf(n, { ...style, _tc: { k: tag.toLowerCase(), au: n.dataset.au || 'OfficeMate user', dt: (n.dataset.dt || new Date().toISOString()).replace(/\.\d+Z$/, 'Z') } }, ctx));
      else if (tag === 'MARK' && n.classList.contains('om-find')) out.push(...await runsOf(n, style, ctx));
      else if (BLOCK.test(tag)) { out.push(new TextRun({ text: '', break: 1 })); out.push(...await runsOf(n, styleFrom(n, style), ctx)); }
      else out.push(...await runsOf(n, styleFrom(n, style), ctx));
    }
  }
  return out;
}

export function paraOpts(el) {
  const o = {};
  const ta = el.style?.textAlign || el.getAttribute?.('align');
  if (ta && ALIGN[ta]) o.alignment = ALIGN[ta];
  const lh = parseFloat(el.style?.lineHeight); if (lh && lh < 5) o.spacing = { line: Math.round(240 * lh) };
  const ml = parseFloat(el.style?.marginLeft || el.style?.paddingLeft); if (ml) o.indent = { left: Math.round(ml * PX_TO_TWIP) };
  const ti = parseFloat(el.style?.textIndent); if (ti) o.indent = { ...(o.indent || {}), ...(ti > 0 ? { firstLine: Math.round(ti * PX_TO_TWIP) } : { hanging: Math.round(-ti * PX_TO_TWIP) }) };
  const mt = parseFloat(el.style?.marginTop), mb = parseFloat(el.style?.marginBottom);
  if (!isNaN(mt) || !isNaN(mb)) o.spacing = { ...(o.spacing || {}), ...(!isNaN(mt) ? { before: Math.round(mt * PX_TO_TWIP) } : {}), ...(!isNaN(mb) ? { after: Math.round(mb * PX_TO_TWIP) } : {}) };
  return o;
}

async function blocksOf(parent, ctx, listInfo) {
  const out = [];
  let inlineBuf = [];
  const flush = async () => {
    if (!inlineBuf.length) return;
    const tmp = document.createElement('p'); inlineBuf.forEach(n => tmp.appendChild(n.cloneNode(true)));
    if (tmp.textContent.trim() || tmp.querySelector('img')) out.push(new Paragraph({ children: await runsOf(tmp, {}, ctx) }));
    inlineBuf = [];
  };
  for (const el of parent.childNodes) {
    if (el.nodeType === 3) { if (el.data.trim()) inlineBuf.push(el); continue; }
    if (el.nodeType !== 1) continue;
    const tag = el.nodeName;
    if (!BLOCK.test(tag) && tag !== 'TABLE') { inlineBuf.push(el); continue; }
    await flush();
    if (HEAD[tag]) {
      out.push(new Paragraph({ heading: HEAD[tag], ...paraOpts(el), children: await runsOf(el, styleFrom(el, {}), ctx) }));
    } else if (tag === 'P' || tag === 'DIV' || tag === 'PRE' || /^(SECTION|ARTICLE|HEADER|FOOTER)$/.test(tag)) {
      if ([...el.children].some(c => BLOCK.test(c.nodeName) || c.nodeName === 'TABLE')) out.push(...await blocksOf(el, ctx, listInfo));
      else out.push(new Paragraph({ ...paraOpts(el), children: await runsOf(el, styleFrom(el, tag === 'PRE' ? { font: 'Courier New' } : {}), ctx) }));
    } else if (tag === 'BLOCKQUOTE') {
      out.push(new Paragraph({ indent: { left: 720 }, border: { left: { style: BorderStyle.SINGLE, size: 12, color: 'BBBBBB', space: 8 } }, children: await runsOf(el, { italics: true, color: '555555' }, ctx) }));
    } else if (tag === 'HR') {
      if (el.classList.contains('pagebreak')) out.push(new Paragraph({ children: [new PageBreak()] }));
      else out.push(new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: 'AAAAAA', space: 1 } }, children: [] }));
    } else if (tag === 'UL' || tag === 'OL') {
      const level = listInfo ? listInfo.level + 1 : 0;
      const checklist = el.classList.contains('checklist');
      for (const li of el.children) {
        if (li.nodeName !== 'LI') continue;
        const inner = document.createElement('div');
        const nested = [];
        li.childNodes.forEach(c => { if (c.nodeName === 'UL' || c.nodeName === 'OL') nested.push(c); else inner.appendChild(c.cloneNode(true)); });
        const runs = await runsOf(inner, {}, ctx);
        const opts = checklist ? { indent: { left: 360 } } : tag === 'UL' ? { bullet: { level: Math.min(level, 8) } } : { numbering: { reference: 'om-num', level: Math.min(level, 8), instance: ctx.listInstance } };
        out.push(new Paragraph({ ...opts, ...paraOpts(li), children: runs }));
        for (const nl of nested) { const w = document.createElement('div'); w.appendChild(nl.cloneNode(true)); out.push(...await blocksOf(w, ctx, { level })); }
      }
      if (tag === 'OL' && !listInfo) ctx.listInstance++;
    } else if (tag === 'TABLE') {
      out.push(await tableOf(el, ctx));
      out.push(new Paragraph({ children: [] }));
    } else if (tag === 'LI') {
      out.push(new Paragraph({ bullet: { level: 0 }, children: await runsOf(el, {}, ctx) }));
    }
  }
  await flush();
  return out;
}

async function tableOf(tbl, ctx) {
  const rows = [];
  const allRows = [...tbl.querySelectorAll(':scope > tbody > tr, :scope > thead > tr, :scope > tr, :scope > tfoot > tr')];
  const ncols = Math.max(1, ...allRows.map(r => [...r.children].reduce((a, c) => a + (+c.colSpan || 1), 0)));
  for (const tr of allRows) {
    const cells = [];
    for (const td of tr.children) {
      const bg = hex(td.style.backgroundColor);
      const inner = await blocksOf(td, { ...ctx, contentWidth: ctx.contentWidth / ncols }, null);
      const kids = inner.length ? inner : [new Paragraph({ children: await runsOf(td, td.nodeName === 'TH' ? { bold: true } : {}, ctx) })];
      if (td.nodeName === 'TH') kids.forEach(() => {});
      cells.push(new TableCell({
        children: kids.length ? kids : [new Paragraph('')],
        columnSpan: +td.colSpan > 1 ? +td.colSpan : undefined,
        rowSpan: +td.rowSpan > 1 ? +td.rowSpan : undefined,
        shading: bg ? { type: ShadingType.CLEAR, fill: bg, color: 'auto' } : undefined,
        margins: { top: 60, bottom: 60, left: 100, right: 100 },
      }));
    }
    if (cells.length) rows.push(new TableRow({ children: cells, tableHeader: tr.parentNode.nodeName === 'THEAD' }));
  }
  const b = { style: BorderStyle.SINGLE, size: 4, color: '999999' };
  return new Table({ rows, width: { size: 100, type: WidthType.PERCENTAGE }, borders: { top: b, bottom: b, left: b, right: b, insideHorizontal: b, insideVertical: b } });
}

const hfPara = (text, align, extra = {}) => {
  const parts = String(text || '').split(/(\{page\}|\{pages\})/);
  const children = parts.filter(Boolean).map(p => (p === '{page}' ? new TextRun({ children: [PageNumber.CURRENT], ...extra }) : p === '{pages}' ? new TextRun({ children: [PageNumber.TOTAL_PAGES], ...extra }) : new TextRun({ text: p, ...extra })));
  return new Paragraph({ alignment: ALIGN[align] || AlignmentType.CENTER, children });
};
export async function htmlToDocx(html, { size = 'A4', orient = 'portrait', margin = 96, title = 'Document', author = '', header = '', footer = '', pageNum = '', watermark = '', pageColor = '', columns = 1, keywords = '' } = {}) {
  const SIZES = { A4: [11906, 16838], Letter: [12240, 15840], Legal: [12240, 20160], A5: [8391, 11906] };
  let [w, hgt] = SIZES[size] || SIZES.A4;
  const root = document.createElement('div'); root.innerHTML = html;
  const contentWidth = (w / 15) - 2 * margin; // px
  const ctx = { contentWidth: orient === 'landscape' ? (hgt / 15) - 2 * margin : contentWidth, listInstance: 0 };
  const children = await blocksOf(root, ctx, null);
  const doc = new Document({
    creator: author || 'OfficeMate', title, description: 'Created with OfficeMate', ...(keywords ? { keywords } : {}),
    ...(pageColor && hex(pageColor) && hex(pageColor) !== 'FFFFFF' ? { background: { color: hex(pageColor) } } : {}),
    styles: {
      default: { document: { run: { font: 'Calibri', size: 22 }, paragraph: { spacing: { after: 160, line: 276 } } } },
      paragraphStyles: [
        { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 40, bold: true, color: '1F3864' }, paragraph: { spacing: { before: 240, after: 120 } } },
        { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 32, bold: true, color: '2F5496' }, paragraph: { spacing: { before: 200, after: 80 } } },
        { id: 'Heading3', name: 'Heading 3', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 26, bold: true, color: '1F3763' }, paragraph: { spacing: { before: 160, after: 80 } } },
      ],
    },
    numbering: { config: [{ reference: 'om-num', levels: Array.from({ length: 9 }, (_, i) => ({ level: i, format: [LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN][i % 3], text: `%${i + 1}.`, alignment: AlignmentType.START, style: { paragraph: { indent: { left: 720 * (i + 1), hanging: 360 } } } })) }] },
    sections: [{
      properties: { page: { size: { width: w, height: hgt, orientation: orient === 'landscape' ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT }, margin: { top: margin * PX_TO_TWIP, bottom: margin * PX_TO_TWIP, left: margin * PX_TO_TWIP, right: margin * PX_TO_TWIP, header: Math.round(margin * PX_TO_TWIP / 2), footer: Math.round(margin * PX_TO_TWIP / 2) } }, ...(columns > 1 ? { column: { count: columns, space: 720 } } : {}) },
      ...(header || watermark ? { headers: { default: new Header({ children: [...(header ? [hfPara(header, 'center', { color: '595959', size: 18 })] : []), ...(watermark ? [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: watermark, size: 96, bold: true, color: 'E3E3E3' })] })] : [])] }) } } : {}),
      ...(footer || pageNum ? { footers: { default: new Footer({ children: [...(footer ? [hfPara(footer, 'center', { color: '595959', size: 18 })] : []), ...(pageNum ? [hfPara(pageNum === 'xofy' ? 'Page {page} of {pages}' : '{page}', pageNum === 'right' ? 'right' : pageNum === 'left' ? 'left' : 'center', { size: 18 })] : [])] }) } } : {}),
      children: children.length ? children : [new Paragraph('')],
    }],
  });
  return Packer.toBlob(doc);
}
