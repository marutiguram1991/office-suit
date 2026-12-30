// Word processor: open .docx/.txt/.html/.md, rich editing, save .docx, export PDF/TXT/HTML.
import mammoth from 'mammoth';
import { cleanHtml as safeHtml } from '../core/safe.js';
import { readBook } from '../core/sheet-read.js';
import { createShell, tb, sep, sel } from './shell.js';
import { icon, h, esc, toast, pickColor, prompt, form, sheet, withLoading, dialog, isComposing } from '../core/ui.js';
import { pickFiles, ACCEPT, extOf, baseName, blobToDataURL } from '../core/io.js';
import { getSettings, setSetting } from '../core/store.js';
import { htmlToDocx } from './docx-export.js';
import { elementToPdf } from './pdf-export.js';
import { numberToWords } from '../core/words.js';
import { compareBlocks, blocksOf } from './compare.js';

const FONTS = ['Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Verdana', 'Courier New', 'Trebuchet MS', 'Garamond', 'Comic Sans MS', 'Noto Sans Devanagari'];
const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 72];
const PAGES = { A4: [794, 1123], Letter: [816, 1056], Legal: [816, 1344], A5: [559, 794] };

/** Word files are read with every part of them remembered, so edits can be saved into the same file. */
async function openDocx(file) {
  try { const { readDocx } = await import('./docx-read.js'); return await readDocx(await file.arrayBuffer()); }
  catch (e) { console.warn('docx read', e); return null; } // an unusual file: loadContent then uses mammoth
}

async function loadContent(file, opts) {
  if (opts.template) return opts.template.html();
  if (!file) return '<p><br></p>';
  const head = extOf(file.name) === 'doc' ? await file.slice(0, 200).text() : '';
  const ext = /^PK/.test(head) ? 'docx' : /^\s*(<!doctype html|<html|<\?xml)/i.test(head) ? 'html' : extOf(file.name); // other kinds saved with a .doc name
  if (ext === 'docx') {
    const rev = { authors: new Set(), dates: [] };
    const buf = await revisionsToStyles(await file.arrayBuffer(), rev);
    const r = await mammoth.convertToHtml({ arrayBuffer: buf }, {
      styleMap: ["r[style-name='OM Inserted'] => ins.tc", "r[style-name='OM Deleted'] => del.tc", "p[style-name='Title'] => h1:fresh", "p[style-name='Subtitle'] => h2:fresh", "u => u", "strike => s", "p[style-name='Quote'] => blockquote:fresh"],
      convertImage: mammoth.images.imgElement(img => img.read('base64').then(b => ({ src: `data:${img.contentType};base64,${b}` }))),
    });
    let html = r.value || '<p><br></p>';
    if (rev.authors.size || rev.dates.length) {
      const au = rev.authors.size === 1 ? [...rev.authors][0] : '', dt = rev.dates.sort().pop() || '';
      html = html.replace(/<(ins|del) class="tc">/g, (m, k) => `<${k} class="tc"${au ? ` data-au="${esc(au)}"` : ''}${dt ? ` data-dt="${esc(dt)}"` : ''}>`);
    }
    return html;
  }
  const text = await file.text();
  if (ext === 'html' || ext === 'htm') {
    const d = new DOMParser().parseFromString(text, 'text/html');
    d.querySelectorAll('script,style,link,meta,iframe,object').forEach(n => n.remove());
    d.querySelectorAll('*').forEach(n => [...n.attributes].forEach(a => { if (/^on/i.test(a.name)) n.removeAttribute(a.name); }));
    return d.body.innerHTML;
  }
  if (ext === 'md') return mdToHtml(text);
  return text.split(/\r?\n/).map(l => `<p>${esc(l) || '<br>'}</p>`).join('');
}

// Word tracked changes (w:ins / w:del) are turned into marker character styles so mammoth keeps them.
async function revisionsToStyles(ab, rev) {
  try {
    const { default: JSZip } = await import('jszip');
    const zip = await JSZip.loadAsync(ab); const f = zip.file('word/document.xml'); if (!f) return ab;
    let x = await f.async('string'); if (!/<w:(ins|del)\b[^>]*[^/]>/.test(x)) return ab;
    x = x.replace(/<w:(ins|del)\b([^>]*[^/])?>([\s\S]*?)<\/w:\1>/g, (m, k, attrs, inner) => {
      const id = k === 'ins' ? 'OMInserted' : 'OMDeleted';
      const au = /w:author="([^"]*)"/.exec(attrs || ''), dt = /w:date="([^"]*)"/.exec(attrs || '');
      if (au) rev.authors.add(au[1].replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>')); if (dt) rev.dates.push(dt[1]);
      inner = inner.replace(/<w:r(\s[^>]*)?>(\s*<w:rPr>)?/g, (mm, a, rpr) => `<w:r${a || ''}><w:rPr><w:rStyle w:val="${id}"/>${rpr ? '' : '</w:rPr>'}`);
      if (k === 'del') inner = inner.replace(/<w:delText\b/g, '<w:t').replace(/<\/w:delText>/g, '</w:t>');
      return inner;
    });
    zip.file('word/document.xml', x);
    const sf = zip.file('word/styles.xml');
    if (sf) { const st = await sf.async('string'); zip.file('word/styles.xml', st.replace('</w:styles>', '<w:style w:type="character" w:styleId="OMInserted"><w:name w:val="OM Inserted"/></w:style><w:style w:type="character" w:styleId="OMDeleted"><w:name w:val="OM Deleted"/></w:style></w:styles>')); }
    return await zip.generateAsync({ type: 'arraybuffer' });
  } catch { return ab; }
}

// Layout (header/footer, watermark, …) is kept in the docx keywords so it comes back when reopened here.
async function loadLayout(file) {
  if (!file || extOf(file.name) !== 'docx') return {};
  try {
    const { default: JSZip } = await import('jszip');
    const zip = await JSZip.loadAsync(await file.arrayBuffer());
    const core = await zip.file('docProps/core.xml')?.async('string'); if (!core) return {};
    const m = /<cp:keywords>om-layout:([\s\S]*?)<\/cp:keywords>/.exec(core); if (!m) return {};
    const t = m[1].replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
    const o = JSON.parse(t); const ok = ['size', 'orient', 'margin', 'header', 'footer', 'pageNum', 'watermark', 'pageColor', 'columns', 'track']; return Object.fromEntries(Object.entries(o).filter(([k]) => ok.includes(k)));
  } catch { return {}; }
}

function mdToHtml(md) {
  const lines = md.split(/\r?\n/); let out = '', list = null;
  const inline = s => esc(s).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').replace(/\*(.+?)\*/g, '<i>$1</i>').replace(/`(.+?)`/g, '<code>$1</code>').replace(/\[(.+?)\]\((.+?)\)/g, '<a href="$2">$1</a>');
  const close = () => { if (list) { out += `</${list}>`; list = null; } };
  for (const l of lines) {
    let m;
    if ((m = /^(#{1,3})\s+(.*)/.exec(l))) { close(); out += `<h${m[1].length}>${inline(m[2])}</h${m[1].length}>`; }
    else if ((m = /^\s*[-*]\s+(.*)/.exec(l))) { if (list !== 'ul') { close(); out += '<ul>'; list = 'ul'; } out += `<li>${inline(m[1])}</li>`; }
    else if ((m = /^\s*\d+\.\s+(.*)/.exec(l))) { if (list !== 'ol') { close(); out += '<ol>'; list = 'ol'; } out += `<li>${inline(m[1])}</li>`; }
    else if (/^>\s?/.test(l)) { close(); out += `<blockquote>${inline(l.replace(/^>\s?/, ''))}</blockquote>`; }
    else if (/^---+$/.test(l.trim())) { close(); out += '<hr>'; }
    else { close(); out += `<p>${inline(l) || '<br>'}</p>`; }
  }
  close(); return out;
}

export async function mount(container, ctx, opts) {
  const settings = getSettings();
  const ext = opts.file && extOf(opts.file.name), old = ext === 'doc' ? await (await import('./doc-read.js')).readDoc(await opts.file.arrayBuffer()) : null;
  const doc = ext === 'docx' ? await openDocx(opts.file) : old, src = doc?.src || null;
  const html = safeHtml(doc ? doc.html : await loadContent(opts.file, opts));
  const layout = { size: 'A4', orient: 'portrait', margin: 96, header: '', footer: '', pageNum: '', watermark: '', pageColor: '', columns: 1, ...doc?.page, ...(await loadLayout(opts.file)) };
  if (doc && !old) for (const k of ['size', 'orient', 'margin', 'columns', 'pageColor']) layout[k] = doc.page[k] ?? { columns: 1, pageColor: '' }[k]; // the page itself knows best
  const layout0 = { ...layout }, ownKeys = ['pageNum', 'watermark', 'track'].some(k => layout[k]);
  let pageView = settings.pageView && window.innerWidth >= 700;
  let readMode = false;
  let savedRange = null;

  const page = h(`<div class="doc-page" contenteditable="true" spellcheck="${settings.spell}"></div>`);
  page.innerHTML = html;
  if (src) { page.classList.add('om-src'); src.author = settings.author; }
  const scroll = h('<div class="doc-scroll"></div>');
  const wrap = h('<div style="position:relative"></div>');
  wrap.appendChild(page); scroll.appendChild(wrap);
  const findHost = h('<div></div>');
  const status = h('<div class="statusbar"><span class="wc"></span><span class="zm"></span></div>');

  const exec = (cmd, val = null) => { restore(); page.focus(); document.execCommand(cmd, false, val); if (src && /^(formatBlock|insert(Un)?[Oo]rderedList)$/.test(cmd)) unnest(); changed(); };
  /** Browsers put a new heading or list inside the old paragraph; it has to take the paragraph's place. */
  function unnest() {
    const B = /^(P|H[1-6]|UL|OL|BLOCKQUOTE|PRE|DIV)$/, s = getSelection(), at = s.rangeCount && [s.anchorNode, s.anchorOffset, s.focusNode, s.focusOffset];
    for (const p of page.querySelectorAll('p[data-p]')) {
      const b = [...p.children].find(c => B.test(c.nodeName)); if (!b) continue;
      const first = /^[UO]L$/.test(b.nodeName) ? b.querySelector('li') : b, items = b.querySelectorAll('li'), last = items.length ? items[items.length - 1] : b;
      const lead = []; for (let n = p.firstChild; n !== b; n = n.nextSibling) lead.push(n);
      first.prepend(...lead);
      while (b.nextSibling && !B.test(b.nextSibling.nodeName)) last.appendChild(b.nextSibling);
      if (first && !first.dataset.p) { first.dataset.p = p.dataset.p; if (p.style.textAlign && !first.style.textAlign) first.style.textAlign = p.style.textAlign; }
      p.replaceWith(...p.childNodes);
    }
    if (at && page.contains(at[0]) && page.contains(at[2])) s.setBaseAndExtent(...at);
  }
  const saveSel = () => { const s = getSelection(); if (s.rangeCount && page.contains(s.anchorNode)) savedRange = s.getRangeAt(0).cloneRange(); };
  const restore = () => { if (savedRange && document.activeElement !== page) { const s = getSelection(); s.removeAllRanges(); s.addRange(savedRange); } };
  document.addEventListener('selectionchange', saveSel);

  // Wrap selection in a span with a style (font size / family / colors), robustly.
  function styleSelection(prop, value) {
    restore(); page.focus();
    document.execCommand('styleWithCSS', false, false);
    const family = prop === 'fontFamily'; // marking with a size would wipe the sizes already there
    document.execCommand(family ? 'fontName' : 'fontSize', false, family ? 'om-mark' : '7');
    page.querySelectorAll(family ? 'font[face="om-mark"]' : 'font[size="7"]').forEach(f => {
      const sp = document.createElement('span'); sp.style[prop] = value;
      sp.innerHTML = f.innerHTML; f.replaceWith(sp);
      sp.querySelectorAll('span').forEach(inner => { if (inner.style[prop]) inner.style[prop] = ''; });
    });
    changed();
  }

  /* ---------- pro features ---------- */
  function wrapSelection(styles, cls) {
    restore(); page.focus();
    const s = getSelection(); if (!s.rangeCount || s.isCollapsed) { toast('Select some text first'); return false; }
    if (cls) { // around the text as it is: its own size and colour stay
      const g = s.getRangeAt(0), w = document.createTreeWalker(page, NodeFilter.SHOW_TEXT), list = []; let t; while ((t = w.nextNode())) if (g.intersectsNode(t)) list.push(t);
      const { startContainer: a, startOffset: i, endContainer: b, endOffset: j } = g;
      for (let n of list) {
        if (n === b) n.splitText(j); if (n === a) n = n.splitText(i);
        if (!n.data || (!n.data.trim() && n.parentElement.closest('table,ul,ol') === n.parentElement)) continue;
        const sp = document.createElement('span'); Object.assign(sp.style, styles); sp.className = cls; n.replaceWith(sp); sp.appendChild(n);
      }
      changed(); return true;
    }
    document.execCommand('styleWithCSS', false, false);
    document.execCommand('fontSize', false, '7');
    page.querySelectorAll('font[size="7"]').forEach(f => {
      const sp = document.createElement('span'); Object.assign(sp.style, styles);
      sp.innerHTML = f.innerHTML; f.replaceWith(sp);
      sp.querySelectorAll('span').forEach(inner => { for (const k in styles) inner.style[k] = ''; });
    });
    changed(); return true;
  }
  let painter = null;
  function formatPainter(btn) {
    if (painter) { const p = painter; painter = null; btn?.classList.remove('on'); if (wrapSelection(p)) toast('Format applied'); return; }
    restore(); const s = getSelection(); if (!s.rangeCount) return toast('Place the cursor in formatted text');
    let n = s.anchorNode; if (n?.nodeType === 3) n = n.parentElement; if (!n || !page.contains(n)) return toast('Place the cursor in formatted text');
    const cs = getComputedStyle(n);
    let bg = ''; for (let e = n; e && e !== page; e = e.parentElement) { const b = getComputedStyle(e).backgroundColor; if (b && !/rgba\(0, 0, 0, 0\)|transparent/.test(b)) { bg = b; break; } if (/^(P|H\d|LI|TD|TH|DIV)$/.test(e.nodeName)) break; }
    let deco = ''; for (let e = n; e && e !== page; e = e.parentElement) { const d = getComputedStyle(e).textDecorationLine; if (d && d !== 'none') { deco = d; break; } }
    painter = { fontWeight: cs.fontWeight, fontStyle: cs.fontStyle, color: cs.color, fontFamily: cs.fontFamily, fontSize: cs.fontSize, textDecoration: deco || 'none', backgroundColor: bg || 'transparent' };
    btn?.classList.add('on'); toast('Format copied — select text, then tap Painter again');
  }
  const STYLES = [
    ['Normal', 'P', {}], ['Title', 'H1', { fontSize: '28pt', color: '#17365D', fontWeight: '300', borderBottom: '1px solid #4F81BD', paddingBottom: '4px' }], ['Subtitle', 'P', { fontSize: '14pt', color: '#4F81BD', fontStyle: 'italic' }],
    ['Heading 1', 'H1', {}], ['Heading 2', 'H2', {}], ['Heading 3', 'H3', {}], ['Heading 4', 'H4', { fontSize: '12pt', color: '#2F5496', fontStyle: 'italic' }],
    ['Quote', 'BLOCKQUOTE', {}], ['Intense quote', 'P', { color: '#2F5496', fontStyle: 'italic', borderTop: '1px solid #4472C4', borderBottom: '1px solid #4472C4', padding: '8px 0', textAlign: 'center' }],
    ['Code', 'PRE', {}], ['Emphasis', 'P', { fontStyle: 'italic', color: '#404040' }], ['Caption', 'P', { fontSize: '9pt', color: '#44546A', fontStyle: 'italic' }],
  ];
  async function stylesGallery() {
    saveSel();
    const k = await sheet('Styles', STYLES.map(([n, tag, st]) => ({ label: n, value: n, html: `<span style="${tag === 'H1' && !st.fontSize ? 'font-size:18px;color:#1F3864;font-weight:700;' : tag === 'H2' ? 'font-size:16px;color:#2F5496;font-weight:700;' : tag === 'H3' ? 'font-size:14px;color:#1F3763;font-weight:700;' : tag === 'PRE' ? 'font-family:monospace;' : tag === 'BLOCKQUOTE' ? 'font-style:italic;color:#666;' : ''}${Object.entries(st).filter(([a]) => /^(color|fontStyle|fontWeight)$/.test(a)).map(([a, v]) => a.replace(/[A-Z]/g, m => '-' + m.toLowerCase()) + ':' + v).join(';')}${st.fontSize ? ';font-size:' + Math.min(22, parseFloat(st.fontSize) * 1.1) + 'px' : ''}">${n}</span>` })));
    if (!k) return; const [, tag, st] = STYLES.find(s => s[0] === k);
    exec('formatBlock', tag); const b = blockAt(); if (b) { b.removeAttribute('style'); Object.assign(b.style, st); } changed();
  }
  async function paragraphDialog() {
    saveSel(); const b = blockAt(); if (!b) return toast('Place the cursor in a paragraph');
    const cs = getComputedStyle(b), pt = (v) => Math.round(parseFloat(v) * 0.75 * 10) / 10;
    const lh = parseFloat(b.style.lineHeight) || 1.4;
    const o = await form('Paragraph', [
      { key: 'al', label: 'Alignment', type: 'select', value: cs.textAlign === 'start' ? 'left' : cs.textAlign, options: [['left', 'Left'], ['center', 'Center'], ['right', 'Right'], ['justify', 'Justify']] },
      { key: 'lh', label: 'Line spacing', type: 'select', value: String(lh), options: [['1', 'Single'], ['1.15', '1.15'], ['1.4', '1.4 (default)'], ['1.5', '1.5 lines'], ['2', 'Double'], ['2.5', '2.5'], ['3', 'Triple']] },
      { key: 'before', label: 'Space before (pt)', type: 'number', value: pt(cs.marginTop) },
      { key: 'after', label: 'Space after (pt)', type: 'number', value: pt(cs.marginBottom) },
      { key: 'left', label: 'Left indent (cm)', type: 'number', value: Math.round(parseFloat(cs.marginLeft) / 37.8 * 10) / 10 },
      { key: 'first', label: 'Special indent', type: 'select', value: parseFloat(cs.textIndent) > 0 ? 'first' : parseFloat(cs.textIndent) < 0 ? 'hang' : 'none', options: [['none', 'None'], ['first', 'First line (1.27 cm)'], ['hang', 'Hanging (1.27 cm)']] },
    ], 'Apply');
    if (!o) return;
    b.style.textAlign = o.al === 'left' ? '' : o.al; b.style.lineHeight = o.lh;
    b.style.marginTop = (+o.before || 0) / 0.75 + 'px'; b.style.marginBottom = (+o.after || 0) / 0.75 + 'px';
    b.style.marginLeft = +o.left ? (+o.left * 37.8) + 'px' : ''; if (o.first === 'hang' && !+o.left) b.style.marginLeft = '48px';
    b.style.textIndent = o.first === 'first' ? '48px' : o.first === 'hang' ? '-48px' : '';
    changed();
  }
  async function headerFooter() {
    const o = await form('Header & footer', [
      { key: 'header', label: 'Header text', value: layout.header || '', placeholder: 'e.g. Company name' },
      { key: 'footer', label: 'Footer text', value: layout.footer || '', placeholder: 'e.g. Confidential — {page}' },
      { key: 'pageNum', label: 'Page numbers', type: 'select', value: layout.pageNum || '', options: [['', 'None'], ['center', 'Bottom center'], ['right', 'Bottom right'], ['left', 'Bottom left'], ['xofy', 'Page X of Y']] },
    ], 'Apply', 'Tip: type {page} or {pages} to show the page number or the total.');
    if (!o) return; Object.assign(layout, o); applyLayout(); changed();
  }
  async function pageNumbers() {
    const v = await sheet('Page numbers', [{ label: 'None', value: 'none' }, { label: 'Bottom center (1)', value: 'center' }, { label: 'Bottom right (1)', value: 'right' }, { label: 'Bottom left (1)', value: 'left' }, { label: 'Page X of Y', value: 'xofy' }]);
    if (!v) return; layout.pageNum = v === 'none' ? '' : v; applyLayout(); changed(); toast('Page numbers appear in PDF, print and Word');
  }
  async function watermarkMenu() {
    const v = await sheet('Watermark', ['CONFIDENTIAL', 'DRAFT', 'DO NOT COPY', 'SAMPLE', 'URGENT', 'ORIGINAL'].map(t => ({ label: t, value: t })).concat(['-', { icon: 'pencil', label: 'Custom text…', value: '_c' }, { icon: 'x', label: 'Remove watermark', value: '_x' }]));
    if (!v) return;
    if (v === '_c') { const t = await prompt('Watermark text', layout.watermark || ''); if (t == null) return; layout.watermark = t.trim().slice(0, 40); }
    else layout.watermark = v === '_x' ? '' : v;
    applyLayout(); changed();
  }
  async function pageColor() { const c = await pickColor('Page color'); if (!c) return; layout.pageColor = c === 'none' || c === '#FFFFFF' ? '' : c; applyLayout(); changed(); }
  function headingsList() { return [...page.querySelectorAll('h1,h2,h3')].filter(h => h.textContent.trim() && !h.closest('.toc')); }
  function buildToc() {
    const hs = headingsList(); if (!hs.length) { toast('Add headings (Heading 1/2/3) first'); return null; }
    hs.forEach((h, i) => { if (!h.id) h.id = 'h-' + Date.now().toString(36) + i; });
    return `<div class="toc" contenteditable="false"><p class="toc-title" style="font-size:16pt;color:#2F5496;font-weight:700;margin-bottom:6pt">Contents</p>${hs.map(h => `<p style="margin:0 0 3pt ${(+h.nodeName[1] - 1) * 24}px"><a href="#${h.id}">${esc(h.textContent.trim())}</a></p>`).join('')}</div>`;
  }
  function insertToc() {
    const old = page.querySelector('.toc'); const t = buildToc(); if (!t) return;
    if (old) { old.outerHTML = t; changed(); toast('Table of contents updated'); return; }
    exec('insertHTML', t + '<p><br></p>'); toast('Table of contents inserted');
  }
  function dropCap() {
    restore(); const b = blockAt(); if (!b) return toast('Place the cursor in a paragraph');
    const ex = b.querySelector('span.dropcap'); if (ex) { ex.replaceWith(...ex.childNodes); b.normalize(); changed(); return; }
    const w = document.createTreeWalker(b, NodeFilter.SHOW_TEXT); let t; while ((t = w.nextNode()) && !t.data.trim());
    if (!t) return; const i = t.data.search(/\S/); const after = t.splitText(i); after.splitText(1);
    const sp = document.createElement('span'); sp.className = 'dropcap'; after.replaceWith(sp); sp.appendChild(after); changed();
  }
  let speaking = false, readBtn = null;
  function readAloud(btn) {
    const ss = window.speechSynthesis; if (!ss) return toast('Read aloud is not supported on this device');
    if (speaking) { ss.cancel(); speaking = false; (btn || readBtn)?.classList.remove('on'); return; }
    restore(); const sel = getSelection(); const text = (sel.rangeCount && !sel.isCollapsed && page.contains(sel.anchorNode) ? sel.toString() : page.innerText).trim();
    if (!text) return toast('Nothing to read');
    const lang = /[ऀ-ॿ]/.test(text) ? (/[ळ]/.test(text) ? 'mr-IN' : 'hi-IN') : 'en-IN';
    const chunks = text.match(/[^.!?।\n]+[.!?।\n]*/g) || [text];
    const voices = ss.getVoices(); const voice = voices.find(v => v.lang === lang) || voices.find(v => v.lang.startsWith(lang.slice(0, 2)));
    speaking = true; readBtn = btn; btn?.classList.add('on');
    chunks.forEach((c, i) => { const u = new SpeechSynthesisUtterance(c); u.lang = lang; if (voice) u.voice = voice; if (i === chunks.length - 1) u.onend = u.onerror = () => { speaking = false; readBtn?.classList.remove('on'); }; ss.speak(u); });
    toast('Reading aloud — tap again to stop');
  }
  async function caseMenu() {
    saveSel();
    const v = await sheet('Change case', [{ label: 'Sentence case.', value: 's' }, { label: 'lowercase', value: 'l' }, { label: 'UPPERCASE', value: 'u' }, { label: 'Capitalize Each Word', value: 't' }, { label: 'tOGGLE cASE', value: 'g' }]);
    if (!v) return;
    changeCase(t => v === 'l' ? t.toLowerCase() : v === 'u' ? t.toUpperCase() : v === 't' ? t.toLowerCase().replace(/(^|[\s\-(/"'])(\p{L})/gu, (m, a, b) => a + b.toUpperCase()) : v === 'g' ? [...t].map(ch => (ch === ch.toUpperCase() ? ch.toLowerCase() : ch.toUpperCase())).join('') : t.toLowerCase().replace(/(^\s*|[.!?।]\s+)(\p{L})/gu, (m, a, b) => a + b.toUpperCase()));
  }
  async function addComment() {
    saveSel(); const s = getSelection(); if (!s.rangeCount || s.isCollapsed) return toast('Select the text to comment on');
    const t = await prompt('Comment', '', { placeholder: 'Write a comment' }); if (!t || !t.trim()) return;
    const cn = Date.now().toString(36); wrapSelection({ backgroundColor: '#FFF2A8' }, 'om-comment');
    page.querySelectorAll('span.om-comment:not([data-c])').forEach(sp => { sp.dataset.c = t.trim(); sp.title = t.trim(); sp.dataset.cn = cn; });
  }
  async function commentsList() {
    const groups = new Map(); // one comment can cover several pieces of text
    page.querySelectorAll('span.om-comment[data-c]').forEach((c, i) => { const k = c.dataset.cid ? 'w' + c.dataset.cid : c.dataset.cn || i; groups.set(k, [...(groups.get(k) || []), c]); });
    const cs = [...groups.values()]; if (!cs.length) return toast('No comments');
    const remove = (list) => { list.forEach(c => c.replaceWith(...c.childNodes)); page.normalize(); changed(); };
    const v = await sheet('Comments', cs.map((g, i) => ({ icon: 'message-square', label: `“${g.map(c => c.textContent).join('').slice(0, 30)}” — ${g[0].dataset.c.slice(0, 60)}`, own: true, value: String(i) })).concat(['-', { icon: 'trash-2', label: 'Delete all comments', value: 'del', danger: true }]));
    if (v == null) return;
    if (v === 'del') return remove(cs.flat());
    const g = cs[+v]; g[0].scrollIntoView({ block: 'center', behavior: 'smooth' });
    if (await sheet(g[0].dataset.c, [{ icon: 'trash-2', label: 'Delete comment', value: 'd', danger: true }])) remove(g);
  }
  function insertFootnote() {
    restore(); saveSel();
    prompt('Footnote', '', { placeholder: 'Footnote text' }).then(t => {
      if (!t || !t.trim()) return;
      let box = page.querySelector('.footnotes:not(.om-note)'); const n = page.querySelectorAll('.footnotes p').length + 1;
      exec('insertHTML', `<sup class="fn-ref">${n}</sup>`);
      if (!box) { box = document.createElement('div'); box.className = 'footnotes'; box.innerHTML = '<hr>'; page.appendChild(box); }
      const p = document.createElement('p'); p.style.fontSize = '9pt'; p.innerHTML = `<sup>${n}</sup> ${esc(t.trim())}`; box.appendChild(p); changed();
    });
  }
  function insertTextBox() { exec('insertHTML', '<div class="textbox" style="border:1.5px solid #4472C4;padding:8px 12px;margin:8pt 0;border-radius:4px;background:#F2F6FC"><p>Text box</p></div><p><br></p>'); }
  async function insertSignature() {
    saveSel();
    const src = await dialog({
      title: 'Draw signature', body: '<canvas width="600" height="220" style="width:100%;height:160px;border:1px dashed var(--border);border-radius:10px;background:#fff;touch-action:none"></canvas>',
      buttons: [{ label: 'Clear', value: 'clear' }, { label: 'Cancel', value: null }, { label: 'Insert', value: 'ok', kind: 'primary' }],
      onOpen: (el, fin) => {
        const c = el.querySelector('canvas'), g = c.getContext('2d'); g.lineWidth = 4; g.lineCap = g.lineJoin = 'round'; g.strokeStyle = '#0B2A6F'; let down = false, any = false;
        const pt = (e) => { const r = c.getBoundingClientRect(); return [(e.clientX - r.left) * c.width / r.width, (e.clientY - r.top) * c.height / r.height]; };
        c.onpointerdown = (e) => { down = true; any = true; c.setPointerCapture(e.pointerId); g.beginPath(); g.moveTo(...pt(e)); };
        c.onpointermove = (e) => { if (!down) return; g.lineTo(...pt(e)); g.stroke(); };
        c.onpointerup = () => { down = false; };
        const btns = el.querySelectorAll('.dialog-actions button');
        btns[0].onclick = (e) => { e.stopPropagation(); g.clearRect(0, 0, c.width, c.height); any = false; };
        btns[2].onclick = (e) => { e.stopPropagation(); fin(any ? c.toDataURL('image/png') : null); };
      },
    });
    if (src && src.startsWith('data:')) exec('insertHTML', `<img src="${src}" style="width:35%">`);
  }
  async function columnsMenu() {
    const v = await sheet('Columns', [{ label: 'One', value: '1' }, { label: 'Two', value: '2' }, { label: 'Three', value: '3' }]);
    if (!v) return; layout.columns = +v; applyLayout(); changed();
  }

  function blockAt() {
    const s = getSelection(); if (!s.rangeCount) return null;
    let n = s.anchorNode; while (n && n !== page && !(n.nodeType === 1 && /^(P|H[1-6]|LI|DIV|BLOCKQUOTE|TD|TH)$/.test(n.nodeName))) n = n.parentNode;
    return n === page ? null : n;
  }
  function cellAt() { const s = getSelection(); let n = s.anchorNode; while (n && n !== page) { if (n.nodeName === 'TD' || n.nodeName === 'TH') return n; n = n.parentNode; } return null; }

  const shell = createShell(container, {
    kind: 'word', ctx, undo: () => exec('undo'), redo: () => exec('redo'),
    actions: [`<button class="icon-btn" data-a="read">${icon('book-open')}</button>`],
    build: async () => { const kept = await patchOriginal(); ctx.patched = !!kept; return { ext: 'docx', blob: kept || await htmlToDocx(cleanHtml(), { ...layout, title: baseName(ctx.name), author: settings.author, keywords: 'om-layout:' + JSON.stringify(layout) }) }; },
    exports: [
      { label: 'Export as PDF', icon: 'file-type', run: exportPdf },
      { label: 'Export as Text (.txt)', icon: 'file-text', run: () => shell.exportFile(new Blob([page.innerText], { type: 'text/plain' }), baseName(ctx.name) + '.txt') },
      { label: 'Export as Web page (.html)', icon: 'code', run: () => shell.exportFile(new Blob([`<!DOCTYPE html><html><head><meta charset="utf-8"><title>${esc(baseName(ctx.name))}</title></head><body style="font-family:Calibri,Arial;max-width:800px;margin:auto">${cleanHtml()}</body></html>`], { type: 'text/html' }), baseName(ctx.name) + '.html') },
      { label: 'Print', icon: 'printer', run: () => window.print() },
    ],
    extraMenu: [
      { label: 'Find & replace', icon: 'search', run: () => openFind() },
      { label: 'Word count', icon: 'hash', run: () => wordCount() },
      { label: 'Navigation (headings)', icon: 'list-tree', run: () => navPane() },
      { label: 'Page setup', icon: 'ruler', run: () => pageSetup() },
      { label: 'Table of contents', icon: 'list-tree', run: () => insertToc() },
      { label: 'Insert template block', icon: 'layout-template', run: () => insertBlock() },
    ],
    tabs: {
      Home(r) {
        const pb = tb(r, { icon: 'paintbrush', label: 'Painter', title: 'Format painter', onClick: () => formatPainter(pb) });
        tb(r, { icon: 'swatch-book', label: 'Styles', onClick: stylesGallery });
        sep(r);
        sel(r, FONTS, 'Calibri', v => styleSelection('fontFamily', v), 118);
        sel(r, SIZES.map(s => [s, s + ' pt']), 11, v => styleSelection('fontSize', v + 'pt'), 74);
        tb(r, { icon: 'bold', title: 'Bold', onClick: () => exec('bold') });
        tb(r, { icon: 'italic', title: 'Italic', onClick: () => exec('italic') });
        tb(r, { icon: 'underline', title: 'Underline', onClick: () => exec('underline') });
        tb(r, { icon: 'strikethrough', title: 'Strikethrough', onClick: () => exec('strikeThrough') });
        tb(r, { icon: 'baseline', title: 'Font color', onClick: async () => { const c = await pickColor('Font color', false); if (c) { exec('styleWithCSS', true); exec('foreColor', c); } } });
        tb(r, { icon: 'highlighter', title: 'Highlight', onClick: async () => { const c = await pickColor('Highlight'); if (c) { exec('styleWithCSS', true); exec('hiliteColor', c === 'none' ? 'transparent' : c); } } });
        tb(r, { icon: 'remove-formatting', title: 'Clear formatting', onClick: () => exec('removeFormat') });
        sep(r);
        sel(r, [['P', 'Normal'], ['H1', 'Heading 1'], ['H2', 'Heading 2'], ['H3', 'Heading 3'], ['H4', 'Heading 4'], ['BLOCKQUOTE', 'Quote'], ['PRE', 'Code']], 'P', v => exec('formatBlock', v), 104);
        tb(r, { icon: 'align-left', onClick: () => exec('justifyLeft') });
        tb(r, { icon: 'align-center', onClick: () => exec('justifyCenter') });
        tb(r, { icon: 'align-right', onClick: () => exec('justifyRight') });
        tb(r, { icon: 'align-justify', onClick: () => exec('justifyFull') });
        sep(r);
        tb(r, { icon: 'list', title: 'Bullets', onClick: () => exec('insertUnorderedList') });
        tb(r, { icon: 'list-ordered', title: 'Numbering', onClick: () => exec('insertOrderedList') });
        tb(r, { icon: 'indent-decrease', onClick: () => exec('outdent') });
        tb(r, { icon: 'indent-increase', onClick: () => exec('indent') });
        sel(r, [['1', '1.0'], ['1.15', '1.15'], ['1.4', '1.4'], ['1.5', '1.5'], ['2', '2.0']], '1.4', v => { const b = blockAt(); if (b) { b.style.lineHeight = v; changed(); } else page.style.lineHeight = v; }, 64);
        tb(r, { icon: 'superscript', onClick: () => exec('superscript') });
        tb(r, { icon: 'subscript', onClick: () => exec('subscript') });
        tb(r, { icon: 'pilcrow', label: 'Paragraph', onClick: paragraphDialog });
        tb(r, { icon: 'case-sensitive', label: 'Case', onClick: caseMenu });
      },
      Insert(r) {
        tb(r, { icon: 'image', label: 'Picture', onClick: insertImage });
        tb(r, { icon: 'table', label: 'Table', onClick: insertTable });
        tb(r, { icon: 'link', label: 'Link', onClick: insertLink });
        tb(r, { icon: 'list-checks', label: 'Checklist', onClick: () => exec('insertHTML', '<ul class="checklist"><li>☐ </li></ul>') });
        tb(r, { icon: 'minus', label: 'Line', onClick: () => exec('insertHorizontalRule') });
        tb(r, { icon: 'file-plus', label: 'Page break', onClick: () => exec('insertHTML', '<hr class="pagebreak"><p><br></p>') });
        tb(r, { icon: 'calendar', label: 'Date', onClick: () => exec('insertText', new Date().toLocaleDateString([], { day: 'numeric', month: 'long', year: 'numeric' })) });
        tb(r, { icon: 'clock', label: 'Time', onClick: () => exec('insertText', new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })) });
        tb(r, { icon: 'omega', label: 'Symbol', onClick: insertSymbol });
        sep(r);
        tb(r, { icon: 'list-tree', label: 'Contents', onClick: insertToc });
        tb(r, { icon: 'panel-top', label: 'Header/Footer', onClick: headerFooter });
        tb(r, { icon: 'hash', label: 'Page no.', onClick: pageNumbers });
        tb(r, { icon: 'square-pen', label: 'Text box', onClick: insertTextBox });
        tb(r, { icon: 'signature', label: 'Signature', onClick: insertSignature });
        tb(r, { icon: 'superscript', label: 'Footnote', onClick: insertFootnote });
        tb(r, { icon: 'message-square-plus', label: 'Comment', onClick: addComment });
        tb(r, { icon: 'type', label: 'Drop cap', onClick: dropCap });
        sep(r);
        tb(r, { icon: 'mails', label: 'Mail merge', onClick: mailMerge });
        tb(r, { icon: 'qr-code', label: 'QR code', onClick: insertQr });
        tb(r, { icon: 'whole-word', label: 'Number to words', onClick: numWords });
        tb(r, { icon: 'table-2', label: 'Text to table', onClick: textToTable });
      },
      Table(r) {
        const need = (fn) => () => { restore(); const c = cellAt(); if (!c) return toast('Place the cursor inside a table'); fn(c); changed(); };
        tb(r, { icon: 'table', label: 'Insert table', onClick: insertTable });
        tb(r, { icon: 'arrow-up-to-line', label: 'Row above', onClick: need(c => { const tr = c.parentNode; tr.before(blankRow(tr)); }) });
        tb(r, { icon: 'arrow-down-to-line', label: 'Row below', onClick: need(c => { const tr = c.parentNode; tr.after(blankRow(tr)); }) });
        tb(r, { icon: 'arrow-left-to-line', label: 'Column left', onClick: need(c => colOp(c, 'before')) });
        tb(r, { icon: 'arrow-right-to-line', label: 'Column right', onClick: need(c => colOp(c, 'after')) });
        tb(r, { icon: 'trash', label: 'Delete row', onClick: need(c => { const t = c.closest('table'); c.parentNode.remove(); if (!t.rows.length) t.remove(); }) });
        tb(r, { icon: 'trash-2', label: 'Delete column', onClick: need(c => colOp(c, 'del')) });
        tb(r, { icon: 'x', label: 'Delete table', onClick: need(c => c.closest('table').remove()) });
        tb(r, { icon: 'paint-bucket', label: 'Shading', onClick: need(async c => { const col = await pickColor('Cell shading'); if (col) c.style.background = col === 'none' ? '' : col; changed(); }) });
      },
      Layout(r) {
        sel(r, Object.keys(PAGES).map(k => [k, 'Size: ' + k]), layout.size, v => { layout.size = v; applyLayout(); changed(); }, 110);
        sel(r, [['portrait', 'Portrait'], ['landscape', 'Landscape']], layout.orient, v => { layout.orient = v; applyLayout(); changed(); }, 100);
        sel(r, [[96, 'Normal margins'], [48, 'Narrow'], [72, 'Moderate'], [144, 'Wide']], layout.margin, v => { layout.margin = +v; applyLayout(); changed(); }, 130);
        const vb = tb(r, { icon: 'smartphone', label: pageView ? 'Mobile view' : 'Page view', onClick: () => { pageView = !pageView; applyLayout(); vb.querySelector('span').textContent = pageView ? 'Mobile view' : 'Page view'; } });
        tb(r, { icon: 'zoom-in', onClick: () => { zoom = Math.min(2, zoom + 0.1); applyLayout(); } });
        tb(r, { icon: 'zoom-out', onClick: () => { zoom = Math.max(0.3, zoom - 0.1); applyLayout(); } });
        tb(r, { icon: 'scan', label: 'Fit', onClick: () => { zoom = 0; applyLayout(); } });
        sep(r);
        tb(r, { icon: 'columns-2', label: 'Columns', onClick: columnsMenu });
        tb(r, { icon: 'panel-top', label: 'Header/Footer', onClick: headerFooter });
        tb(r, { icon: 'hash', label: 'Page no.', onClick: pageNumbers });
        tb(r, { icon: 'stamp', label: 'Watermark', onClick: watermarkMenu });
        tb(r, { icon: 'paint-bucket', label: 'Page color', onClick: pageColor });
        tb(r, { icon: 'file-plus', label: 'Page break', onClick: () => exec('insertHTML', '<hr class="pagebreak"><p><br></p>') });
      },
      Review(r) {
        tb(r, { icon: 'search', label: 'Find & replace', onClick: () => openFind() });
        tb(r, { icon: 'list-tree', label: 'Navigate', onClick: navPane });
        tb(r, { icon: 'wand-sparkles', label: 'AutoCorrect', on: autoCorrectOn(), onClick: function () { const on = !autoCorrectOn(); setSetting('autocorrect', on); this.classList?.toggle('on', on); toast(on ? 'AutoCorrect on: (c) → ©, -> → →, capital letter after a full stop…' : 'AutoCorrect off'); } });
        tb(r, { icon: 'hash', label: 'Word count', onClick: wordCount });
        tb(r, { icon: 'spell-check', label: 'Spelling', on: page.spellcheck, onClick: function () { page.spellcheck = !page.spellcheck; this.classList?.toggle('on'); toast('Spell check ' + (page.spellcheck ? 'on' : 'off')); } });
        tb(r, { icon: 'book-open', label: 'Read mode', onClick: toggleRead });
        tb(r, { icon: 'case-upper', label: 'UPPERCASE', onClick: () => changeCase(s => s.toUpperCase()) });
        tb(r, { icon: 'case-lower', label: 'lowercase', onClick: () => changeCase(s => s.toLowerCase()) });
        tb(r, { icon: 'case-sensitive', label: 'More case', onClick: caseMenu });
        const ra = tb(r, { icon: 'volume-2', label: 'Read aloud', on: speaking, onClick: () => readAloud(ra) });
        tb(r, { icon: 'file-diff', label: 'Track changes', on: !!layout.track, onClick: function () { tcToggle(this); } });
        tb(r, { icon: 'git-compare', label: 'Changes', onClick: tcList });
        tb(r, { icon: 'git-compare-arrows', label: 'Compare', onClick: compareDocs });
        tb(r, { icon: 'message-square-plus', label: 'Comment', onClick: addComment });
        tb(r, { icon: 'messages-square', label: 'Comments', onClick: commentsList });
        tb(r, { icon: 'list-tree', label: 'Update contents', onClick: insertToc });
        tb(r, { icon: 'arrow-down-a-z', label: 'Sort lines', onClick: sortLines });
        tb(r, { icon: 'sparkles', label: 'Clean up text', onClick: cleanupText });
        tb(r, { icon: 'chart-bar', label: 'Statistics', onClick: wordCount });
      },
    },
  });
  container.appendChild(findHost);
  container.appendChild(scroll);
  container.appendChild(status);
  shell.bar.querySelector('[data-a=read]').onclick = toggleRead;

  let zoom = 0; // 0 = fit width
  function applyLayout() {
    let [w, hgt] = PAGES[layout.size];
    if (layout.orient === 'landscape') [w, hgt] = [hgt, w];
    page.classList.toggle('mobile', !pageView);
    page.dataset.hdr = layout.header ? layout.header.replace(/\{pages?\}/g, '#') : '';
    const pn = layout.pageNum === 'xofy' ? 'Page # of #' : layout.pageNum ? '#' : '';
    page.dataset.ftr = [layout.footer ? layout.footer.replace(/\{pages?\}/g, '#') : '', pn].filter(Boolean).join('   ·   ');
    page.style.backgroundColor = layout.pageColor || '';
    page.style.columnCount = layout.columns > 1 ? layout.columns : ''; page.style.columnGap = layout.columns > 1 ? '32px' : '';
    page.style.backgroundImage = layout.watermark ? `url("data:image/svg+xml,${encodeURIComponent(`<svg xmlns='http://www.w3.org/2000/svg' width='600' height='600'><text x='300' y='300' fill='rgba(0,0,0,0.09)' font-family='Arial' font-weight='700' font-size='${Math.min(110, 900 / Math.max(4, layout.watermark.length))}' text-anchor='middle' dominant-baseline='middle' transform='rotate(-35 300 300)'>${esc(layout.watermark)}</text></svg>`)}")` : '';
    page.style.width = w + 'px'; page.style.minHeight = hgt + 'px'; page.style.padding = layout.margin + 'px';
    if (pageView) {
      const avail = scroll.clientWidth - 16;
      const z = zoom || Math.min(1, avail / w);
      page.style.transform = `scale(${z})`;
      wrap.style.width = w * z + 'px'; wrap.style.margin = '0 auto';
      requestAnimationFrame(() => { wrap.style.height = page.offsetHeight * z + 'px'; });
      status.querySelector('.zm').textContent = Math.round(z * 100) + '%';
    } else {
      page.style.transform = ''; wrap.style.width = ''; wrap.style.height = ''; status.querySelector('.zm').textContent = 'Mobile view';
    }
  }
  const ro = new ResizeObserver(() => applyLayout()); ro.observe(scroll);
  const resizeObs = new ResizeObserver(() => { if (pageView) wrap.style.height = page.offsetHeight * (zoom || Math.min(1, (scroll.clientWidth - 16) / page.offsetWidth)) + 'px'; });
  resizeObs.observe(page);

  function updateCount() {
    const t = page.innerText.trim();
    const words = t ? t.split(/\s+/).length : 0;
    status.querySelector('.wc').textContent = `${words.toLocaleString()} words`;
  }
  let cntT;
  function changed() { shell.markDirty(); clearTimeout(cntT); cntT = setTimeout(updateCount, 400); }
  page.addEventListener('input', changed);

  /* ---------- Track changes ---------- */
  const tcAuthor = () => (getSettings().author || '').trim() || 'OfficeMate user';
  const mkTc = (tag) => { const el = document.createElement(tag); el.className = 'tc'; el.dataset.au = tcAuthor(); el.dataset.dt = new Date().toISOString(); return el; };
  const tracking = () => !!layout.track;
  /* ---- Navigation pane: jump to any heading ---- */
  async function navPane() {
    const hs = [...page.querySelectorAll('h1, h2, h3, h4')].filter(el => el.textContent.trim());
    const items = [{ icon: 'arrow-up-to-line', label: 'Top of document', value: 'top' }];
    if (!hs.length) items.push({ icon: 'info', label: 'No headings yet: use Heading 1–4 from Home → Styles', value: '' });
    hs.slice(0, 120).forEach((el, i) => { const lvl = +el.tagName[1]; items.push({ icon: lvl === 1 ? 'heading-1' : lvl === 2 ? 'heading-2' : lvl === 3 ? 'heading-3' : 'heading-4', label: '\u2003'.repeat(lvl - 1) + el.textContent.trim().slice(0, 70), own: true, value: 'h' + i }); });
    items.push({ icon: 'arrow-down-to-line', label: 'End of document', value: 'end' });
    const v = await sheet(`Navigation · ${hs.length} heading${hs.length === 1 ? '' : 's'}`, items); if (!v) return;
    if (v === 'top') return scroll.scrollTo({ top: 0, behavior: 'smooth' });
    if (v === 'end') return scroll.scrollTo({ top: scroll.scrollHeight, behavior: 'smooth' });
    const el = hs[+v.slice(1)]; el.scrollIntoView({ block: 'start', behavior: 'smooth' });
    el.classList.add('nav-flash'); setTimeout(() => el.classList.remove('nav-flash'), 1600);
    const r = document.createRange(); r.selectNodeContents(el); r.collapse(false); const sl = getSelection(); sl.removeAllRanges(); sl.addRange(r);
  }
  /* ---- AutoCorrect: fixes as you type (after a space or punctuation) ---- */
  function autoCorrectOn() { return getSettings().autocorrect !== false; }
  const AC = { '(c)': '©', '(r)': '®', '(tm)': '™', '->': '→', '<-': '←', '=>': '⇒', '<=>': '⇔', '--': '—', '1/2': '½', '1/4': '¼', '3/4': '¾', '+-': '±', 'i': 'I', "i'm": "I'm", "i'll": "I'll", "i've": "I've", "i'd": "I'd", 'teh': 'the', 'adn': 'and', 'thier': 'their', 'recieve': 'receive', 'seperate': 'separate', 'occured': 'occurred', 'untill': 'until', 'wich': 'which', 'becuase': 'because', 'dont': "don't", 'cant': "can't", 'wont': "won't", 'didnt': "didn't", 'doesnt': "doesn't", 'isnt': "isn't" };
  page.addEventListener('input', (e) => {
    if (!autoCorrectOn() || tracking() || readMode) return;
    if (e.inputType !== 'insertText' || !e.data || !/^[\s.,!?;:)]$/.test(e.data)) return;
    const sl = getSelection(); if (!sl.rangeCount || !sl.isCollapsed) return;
    const node = sl.anchorNode, off = sl.anchorOffset; if (!node || node.nodeType !== 3 || node.parentElement.closest('pre, code, a, .toc, [contenteditable=false]')) return;
    const before = node.data.slice(0, off - 1), m = /(\S+)$/.exec(before); if (!m) return;
    const word = m[1], start = off - 1 - word.length;
    let rep = AC[word] ?? AC[word.toLowerCase()];
    if (rep && /^[a-z]/i.test(word) && word[0] === word[0].toUpperCase() && rep[0] !== rep[0].toUpperCase()) rep = rep[0].toUpperCase() + rep.slice(1);
    const cand = rep || word;
    if (/^[a-z]/.test(cand) && (rep || (word.length > 1 && /^[a-z'’-]+[.,!?;:]?$/.test(word)))) { // capital letter to start a sentence
      const prev = node.data.slice(0, start); const atStart = !prev.trim() && !node.previousSibling;
      if (atStart || /[.!?]\s+$/.test(prev)) rep = cand[0].toUpperCase() + cand.slice(1);
    }
    if (!rep || rep === word) return;
    const r = document.createRange(); r.setStart(node, start); r.setEnd(node, start + word.length);
    sl.removeAllRanges(); sl.addRange(r); document.execCommand('insertText', false, rep);
    const c = document.createRange(); const n2 = sl.anchorNode, o2 = sl.anchorOffset; c.setStart(n2, Math.min(o2 + 1, n2.length ?? o2)); c.collapse(true); sl.removeAllRanges(); sl.addRange(c);
  });
  const elOf = (n) => (n.nodeType === 3 ? n.parentElement : n);
  function tcMarkRange(rg) {
    // split boundary text nodes; own insertions are really removed, other text is wrapped in <del>
    if (rg.collapsed) return null;
    if (rg.endContainer.nodeType === 3 && rg.endOffset < rg.endContainer.length) rg.endContainer.splitText(rg.endOffset);
    if (rg.startContainer.nodeType === 3 && rg.startOffset > 0) { const t = rg.startContainer.splitText(rg.startOffset); rg.setStart(t, 0); }
    const root = elOf(rg.commonAncestorContainer);
    const nodes = []; const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    for (let n = w.nextNode(); n; n = w.nextNode()) if (rg.intersectsNode(n) && n.length && page.contains(n)) nodes.push(n);
    if (root.nodeType === 1 && !nodes.length && rg.startContainer.nodeType === 3 && rg.intersectsNode(rg.startContainer)) nodes.push(rg.startContainer);
    let first = null, last = null;
    for (const n of nodes) {
      const ins = n.parentElement.closest('ins.tc');
      if (ins) { const par = n.parentNode; n.remove(); if (!ins.textContent) ins.remove(); else if (par !== ins && !par.textContent) par.remove(); continue; }
      let d = n.parentElement.closest('del.tc');
      if (!d) {
        const prev = n.previousSibling, next = n.nextSibling, isDel = (x) => x && x.nodeName === 'DEL' && x.classList.contains('tc');
        if (isDel(prev)) { prev.appendChild(n); d = prev; if (isDel(n.nextSibling) && n.nextSibling !== prev) { const nx = n.nextSibling; prev.append(...nx.childNodes); nx.remove(); } }
        else if (isDel(next)) { next.prepend(n); d = next; }
        else { d = mkTc('del'); n.replaceWith(d); d.appendChild(n); }
      }
      first = first || d; last = d;
    }
    return { first, last };
  }
  function tcInsert(text) {
    const s = getSelection(); if (!s.rangeCount) return;
    let rg = s.getRangeAt(0);
    if (!rg.collapsed) { const r = tcMarkRange(rg); const c = document.createRange(); if (r && r.last) c.setStartAfter(r.last); else c.setStart(rg.startContainer, rg.startOffset); rg = c; rg.collapse(true); }
    const node = rg.startContainer, host = elOf(node).closest('ins.tc');
    if (host && page.contains(host)) {
      if (node.nodeType === 3) { const o = rg.startOffset; node.insertData(o, text); rg.setStart(node, o + text.length); }
      else { const t = document.createTextNode(text); rg.insertNode(t); rg.setStartAfter(t); }
    } else {
      const inDel = elOf(node).closest('del.tc');
      if (inDel) rg.setStartAfter(inDel);
      else { // insertion goes after a deletion right next to the caret, like Word (~~old~~new)
        const nx = rg.startContainer.nodeType === 3 ? (rg.startOffset === rg.startContainer.length ? rg.startContainer.nextSibling : null) : rg.startContainer.childNodes[rg.startOffset];
        if (nx && nx.nodeName === 'DEL' && nx.classList.contains('tc')) rg.setStartAfter(nx);
      }
      const ins = mkTc('ins'); const t = document.createTextNode(text); ins.appendChild(t); rg.insertNode(ins); rg.setStart(t, t.length);
    }
    rg.collapse(true); s.removeAllRanges(); s.addRange(rg); changed();
  }
  function tcDelete(backward) {
    const s = getSelection(); if (!s.rangeCount) return;
    if (s.isCollapsed) {
      // step over text that is already deleted, so each Backspace marks one more character
      for (let k = 0; k < 300; k++) {
        s.modify('extend', backward ? 'backward' : 'forward', 'character');
        const r = s.getRangeAt(0); if (r.collapsed) return;
        const both = elOf(r.startContainer).closest('del.tc') && elOf(r.endContainer).closest('del.tc');
        const frag = r.cloneContents(); const delTxt = [...frag.querySelectorAll('del.tc')].map(d => d.textContent).join('');
        if (!(both || (delTxt && delTxt.length === frag.textContent.length))) break;
      }
    }
    const rg = s.getRangeAt(0); const r = tcMarkRange(rg);
    const c = document.createRange();
    if (r && r.first) { if (backward) c.setStartBefore(r.first); else c.setStartAfter(r.last); }
    else c.setStart(rg.startContainer, rg.startOffset);
    c.collapse(true); s.removeAllRanges(); s.addRange(c); changed();
  }
  let compStart = null;
  page.addEventListener('compositionstart', () => { if (!tracking()) return; const s = getSelection(); if (s.rangeCount) { const r = s.getRangeAt(0); compStart = { node: r.startContainer, off: r.startOffset }; } });
  page.addEventListener('compositionend', () => {
    if (!tracking() || !compStart) return; const cs = compStart; compStart = null;
    setTimeout(() => {
      const s = getSelection(); if (!s.rangeCount) return; const r = s.getRangeAt(0);
      if (r.startContainer !== cs.node || cs.node.nodeType !== 3 || r.startOffset <= cs.off) return;
      if (cs.node.parentElement.closest('ins.tc')) return;
      const end = r.startOffset; const mid = cs.node.splitText(cs.off); mid.splitText(end - cs.off);
      const ins = mkTc('ins'); mid.replaceWith(ins); ins.appendChild(mid);
      const c = document.createRange(); c.setStart(mid, mid.length); c.collapse(true); s.removeAllRanges(); s.addRange(c); changed();
    }, 0);
  });
  page.addEventListener('beforeinput', (e) => {
    if (!tracking()) return;
    const t = e.inputType;
    if (t === 'insertText' || t === 'insertReplacementText') { const d = e.data ?? e.dataTransfer?.getData('text/plain'); if (d == null || !e.cancelable) return; e.preventDefault(); tcInsert(d); }
    else if (t === 'deleteContentBackward' || t === 'deleteWordBackward') { if (!e.cancelable) return; e.preventDefault(); tcDelete(true); }
    else if (t === 'deleteContentForward' || t === 'deleteWordForward') { if (!e.cancelable) return; e.preventDefault(); tcDelete(false); }
  });
  function tcAll(accept) {
    page.querySelectorAll('ins.tc').forEach(n => accept ? n.replaceWith(...n.childNodes) : n.remove());
    page.querySelectorAll('del.tc').forEach(n => accept ? n.remove() : n.replaceWith(...n.childNodes));
    page.normalize(); changed();
  }
  function tcToggle(btn) {
    layout.track = !layout.track; btn?.classList?.toggle('on', layout.track); changed();
    toast(layout.track ? 'Track changes on — your edits are marked' : 'Track changes off');
  }
  /* Compare with another version of the document: a new document shows what changed, as tracked changes */
  async function compareDocs() {
    const [f] = await pickFiles('.docx,.doc,.odt,.rtf,.txt,.html,.htm,.md,application/vnd.openxmlformats-officedocument.wordprocessingml.document,application/msword,text/plain,text/html');
    if (!f) return;
    const dir = await sheet(`Compare with “${f.name}”`, [
      { icon: 'history', label: 'That file is the older version', value: 'old' },
      { icon: 'sparkles', label: 'That file is the newer version', value: 'new' },
    ]);
    if (!dir) return;
    let r;
    try {
      r = await withLoading('Comparing…', async () => {
        const d = extOf(f.name) === 'docx' ? await openDocx(f) : null;
        const other = document.createElement('div'); other.innerHTML = safeHtml(d ? d.html : await loadContent(f, {}));
        const mine = page.cloneNode(true); // this document as it reads now: tracked deletions gone, insertions kept
        mine.querySelectorAll('del.tc').forEach(n => n.remove()); mine.querySelectorAll('ins.tc').forEach(n => n.replaceWith(...n.childNodes));
        const A = blocksOf(other), B = blocksOf(mine);
        return dir === 'old' ? compareBlocks(A, B) : compareBlocks(B, A);
      });
    } catch (e) { console.error(e); return toast('Could not read that file: ' + (e.message || e)); }
    if (!r.added && !r.removed && !r.changed) return toast('Both documents have the same text');
    const name = `Compare – ${baseName(ctx.name)} vs ${baseName(f.name)}.docx`.replace(/[\\/:*?"<>|]/g, '-');
    if ((await ctx.close()) === false) return;
    await ctx.openEditor('word', { template: { html: () => r.html }, name });
    toast(`${r.changed} changed, ${r.added} added, ${r.removed} removed. Review → Changes to accept or reject`, 6000);
  }
  async function tcList() {
    const all = [...page.querySelectorAll('ins.tc,del.tc')];
    if (!all.length) return toast('No tracked changes');
    const when = (d) => { const t = d ? new Date(d) : null; return t && !isNaN(t) ? t.toLocaleString([], { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' }) : ''; };
    const v = await sheet(`Changes (${all.length})`, [{ icon: 'check-check', label: 'Accept all', value: 'acc' }, { icon: 'x', label: 'Reject all', value: 'rej', danger: true }, '-'].concat(all.slice(0, 60).map((n, k) => ({ icon: n.nodeName === 'INS' ? 'plus' : 'minus', label: [`${n.nodeName === 'INS' ? 'Inserted' : 'Deleted'}: “${n.textContent.slice(0, 40)}”`, n.dataset.au, when(n.dataset.dt)].filter(Boolean).join(' · '), value: 'c' + k }))));
    if (v === 'acc') { tcAll(true); toast('All changes accepted'); }
    else if (v === 'rej') { tcAll(false); toast('All changes rejected'); }
    else if (v && v.startsWith('c')) {
      const n = all[+v.slice(1)]; n.scrollIntoView({ block: 'center', behavior: 'smooth' }); n.classList.add('tc-focus'); setTimeout(() => n.classList.remove('tc-focus'), 1800);
      const a = await sheet(`${n.nodeName === 'INS' ? 'Inserted' : 'Deleted'} “${n.textContent.slice(0, 40)}”`, [{ icon: 'check', label: 'Accept', value: 'a' }, { icon: 'x', label: 'Reject', value: 'r', danger: true }]);
      if (a) {
        const acc = a === 'a';
        if ((n.nodeName === 'INS') === acc) n.replaceWith(...n.childNodes); else n.remove();
        page.normalize(); changed();
        if (page.querySelector('ins.tc,del.tc')) tcList(); else toast('All changes reviewed');
      }
    }
  }
  page.addEventListener('paste', (e) => {
    if (tracking()) { const t = e.clipboardData?.getData('text/plain'); if (t) { e.preventDefault(); tcInsert(t); } return; }
    // Paste images as data URLs; strip dangerous markup from HTML
    const items = [...(e.clipboardData?.items || [])];
    const img = items.find(i => i.type.startsWith('image/'));
    if (img) { e.preventDefault(); blobToDataURL(img.getAsFile()).then(src => exec('insertHTML', `<img src="${src}">`)); return; }
    const htmlData = e.clipboardData?.getData('text/html');
    if (htmlData) {
      e.preventDefault();
      const d = new DOMParser().parseFromString(htmlData, 'text/html');
      d.querySelectorAll('script,style,meta,link,iframe,o\\:p').forEach(n => n.remove());
      d.querySelectorAll('*').forEach(n => { [...n.attributes].forEach(a => { if (/^on|^class$|^id$/i.test(a.name)) n.removeAttribute(a.name); }); });
      exec('insertHTML', safeHtml(d.body.innerHTML));
    }
  });
  page.addEventListener('keydown', (e) => {
    if (isComposing(e)) return;
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') { e.preventDefault(); shell.save(); }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') { e.preventDefault(); openFind(); }
    if (e.key === 'Tab') { e.preventDefault(); const c = cellAt(); if (c) { const cells = [...c.closest('table').querySelectorAll('td,th')]; const n = cells[cells.indexOf(c) + (e.shiftKey ? -1 : 1)]; if (n) { const rg = document.createRange(); rg.selectNodeContents(n); rg.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(rg); } } else exec(e.shiftKey ? 'outdent' : 'insertText', e.shiftKey ? null : '    '); }
  });
  // Tap a checklist box to toggle; tap image to resize
  page.addEventListener('click', async (e) => {
    const a = e.target.closest('a[href^="#"]'); if (a) { e.preventDefault(); const t = page.querySelector(CSS.escape ? '#' + CSS.escape(a.getAttribute('href').slice(1)) : a.getAttribute('href')); t?.scrollIntoView({ block: 'start', behavior: 'smooth' }); return; }
    const li = e.target.closest('ul.checklist li');
    if (li && e.offsetX < 22) { li.firstChild.textContent = li.firstChild.textContent.replace(/^[☐☑]/, m => (m === '☐' ? '☑' : '☐')); changed(); }
    if (e.target.tagName === 'IMG' && !readMode) {
      page.querySelectorAll('img.sel').forEach(i => i.classList.remove('sel'));
      const img = e.target; img.classList.add('sel');
      const r = await sheet('Picture', [{ label: 'Small (25%)', value: '25%', icon: 'minimize-2' }, { label: 'Medium (50%)', value: '50%', icon: 'square' }, { label: 'Large (75%)', value: '75%', icon: 'maximize-2' }, { label: 'Full width', value: '100%', icon: 'maximize' },
        '-', { label: 'Align left', value: 'left', icon: 'align-left' }, { label: 'Center', value: 'center', icon: 'align-center' }, { label: 'Align right', value: 'right', icon: 'align-right' }, { label: 'Delete picture', value: 'del', icon: 'trash-2', danger: true }]);
      img.classList.remove('sel');
      if (!r) return;
      if (r === 'del') img.remove();
      else if (r.endsWith('%')) { img.style.width = r; img.removeAttribute('width'); img.removeAttribute('height'); }
      else { const p = img.closest('p,div') || img.parentNode; if (p !== page) p.style.textAlign = r; else img.style.display = 'block', img.style.margin = r === 'center' ? '0 auto' : r === 'right' ? '0 0 0 auto' : '0'; }
      changed();
    }
  });

  if (src) src.html0 = cleanHtml();
  /** Save into the opened file itself, so headers, comments, charts and styles stay. null: not possible. */
  async function patchOriginal() {
    if (!src) return null;
    try {
      const { patchDocx } = await import('./docx-patch.js');
      const own = ownKeys || ['pageNum', 'watermark', 'track'].some(k => layout[k]);
      return new Blob([await patchDocx(src, cleanHtml(), { page0: layout0, page: { ...layout }, keywords: own ? 'om-layout:' + JSON.stringify(layout) : null })], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
    } catch (e) { console.warn('docx patch', e); return null; }
  }
  function cleanHtml() {
    const c = page.cloneNode(true);
    c.querySelectorAll('mark.om-find').forEach(m => m.replaceWith(...m.childNodes));
    c.querySelectorAll('.sel').forEach(n => n.classList.remove('sel'));
    return c.innerHTML;
  }
  function blankRow(tr) { const n = tr.cloneNode(true); n.querySelectorAll('td,th').forEach(c => { c.innerHTML = '<br>'; }); return n; }
  function colOp(cell, op) {
    const idx = [...cell.parentNode.children].indexOf(cell);
    const t = cell.closest('table');
    [...t.rows].forEach(row => {
      const c = row.children[idx]; if (!c) return;
      if (op === 'del') c.remove();
      else { const n = document.createElement(c.nodeName); n.innerHTML = '<br>'; c[op](n); }
    });
    if (![...t.rows].some(r => r.children.length)) t.remove();
  }
  async function insertImage() {
    saveSel();
    const [f] = await pickFiles(ACCEPT.image);
    if (!f) return;
    const src = await downscale(f);
    exec('insertHTML', `<img src="${src}" style="width:60%">`);
  }
  async function insertTable() {
    saveSel();
    const r = await form('Insert table', [{ key: 'rows', label: 'Rows', type: 'number', value: 3, min: 1 }, { key: 'cols', label: 'Columns', type: 'number', value: 3, min: 1 }, { key: 'header', label: 'Header row', type: 'checkbox', value: true }], 'Insert');
    if (!r) return;
    const rows = Math.min(100, +r.rows || 3), cols = Math.min(20, +r.cols || 3);
    let t = '<table><tbody>';
    for (let i = 0; i < rows; i++) { t += '<tr>' + Array.from({ length: cols }, () => (i === 0 && r.header ? '<th style="background:#D9E2F3"><br></th>' : '<td><br></td>')).join('') + '</tr>'; }
    exec('insertHTML', t + '</tbody></table><p><br></p>');
  }
  async function insertLink() {
    saveSel();
    const text = getSelection().toString();
    const r = await form('Insert link', [{ key: 'url', label: 'Address', value: 'https://' }, { key: 'text', label: 'Text to display', value: text }], 'Insert');
    if (!r || !r.url) return;
    if (text) exec('createLink', r.url); else exec('insertHTML', `<a href="${esc(r.url)}">${esc(r.text || r.url)}</a>`);
  }
  async function insertSymbol() {
    saveSel();
    const syms = '₹ € £ $ ¥ © ® ™ ° ± × ÷ ≠ ≤ ≥ ∞ √ π Σ µ → ← ↑ ↓ ✓ ✗ ★ • § ¶ … – — « » ½ ¼ ¾'.split(' ');
    const r = await dialog({ title: 'Symbol', body: `<div style="display:grid;grid-template-columns:repeat(8,1fr);gap:6px">${syms.map(s => `<button class="btn tonal" style="padding:10px 0" data-s="${s}">${s}</button>`).join('')}</div>`, buttons: [{ label: 'Close', value: null }], onOpen: (el, fin) => el.querySelectorAll('[data-s]').forEach(b => b.onclick = () => fin(b.dataset.s)) });
    if (r) exec('insertText', r);
  }
  function changeCase(fn) {
    restore(); const s = getSelection(); if (!s.rangeCount || s.isCollapsed) return toast('Select some text first');
    exec('insertText', fn(s.toString()));
  }
  function insertToc() {
    const hs = [...page.querySelectorAll('h1, h2, h3')].filter(el => el.textContent.trim());
    if (!hs.length) { toast('Add Heading 1, 2 or 3 first'); return; }
    const rows = hs.map(el => {
      const lvl = el.tagName === 'H1' ? 0 : el.tagName === 'H2' ? 18 : 36;
      return `<div style="margin-left:${lvl}px;padding:3px 0;font-size:${lvl === 0 ? 11.5 : 10.5}pt;font-weight:${lvl === 0 ? 600 : 400};color:#1e293b;border-bottom:1px dotted #cbd5e1">${esc(el.textContent.trim())}</div>`;
    }).join('');
    const toc = `<div contenteditable="false" style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:14px 18px;margin:0 0 18px"><div style="font-size:13pt;font-weight:700;color:#0f172a;margin-bottom:8px">Table of Contents</div>${rows}</div><p></p>`;
    page.insertAdjacentHTML('afterbegin', toc);
    shell.markDirty(); toast('Table of contents inserted');
  }
  async function insertBlock() {
    const v = await sheet('Insert block', [
      { icon: 'calendar-check', label: 'Meeting agenda', value: 'agenda' },
      { icon: 'file-signature', label: 'Approval / Sign-off table', value: 'signoff' },
      { icon: 'receipt-indian-rupee', label: 'GST summary box', value: 'gst' },
      { icon: 'message-square-text', label: 'Callout highlight box', value: 'callout' },
    ]);
    if (!v) return;
    const blocks = {
      agenda: `<h2>Meeting Agenda</h2><p><b>Date:</b> ${new Date().toLocaleDateString('en-GB')} &nbsp;|&nbsp; <b>Venue:</b> —</p><ul><li>Opening &amp; previous action items (5 min)</li><li>Key updates &amp; blockers (15 min)</li><li>Decisions &amp; next steps (10 min)</li></ul><p></p>`,
      signoff: `<table style="width:100%;border-collapse:collapse;margin:14px 0"><tr><th style="border:1px solid #cbd5e1;padding:8px;background:#f1f5f9">Role</th><th style="border:1px solid #cbd5e1;padding:8px;background:#f1f5f9">Name</th><th style="border:1px solid #cbd5e1;padding:8px;background:#f1f5f9">Signature &amp; Date</th></tr><tr><td style="border:1px solid #cbd5e1;padding:12px">Prepared by</td><td style="border:1px solid #cbd5e1;padding:12px"></td><td style="border:1px solid #cbd5e1;padding:12px"></td></tr><tr><td style="border:1px solid #cbd5e1;padding:12px">Approved by</td><td style="border:1px solid #cbd5e1;padding:12px"></td><td style="border:1px solid #cbd5e1;padding:12px"></td></tr></table><p></p>`,
      gst: `<table style="width:60%;margin-left:auto;border-collapse:collapse;margin-top:12px"><tr><td style="border:1px solid #cbd5e1;padding:6px 10px">Subtotal</td><td style="border:1px solid #cbd5e1;padding:6px 10px;text-align:right">₹ 0.00</td></tr><tr><td style="border:1px solid #cbd5e1;padding:6px 10px">CGST (9%)</td><td style="border:1px solid #cbd5e1;padding:6px 10px;text-align:right">₹ 0.00</td></tr><tr><td style="border:1px solid #cbd5e1;padding:6px 10px">SGST (9%)</td><td style="border:1px solid #cbd5e1;padding:6px 10px;text-align:right">₹ 0.00</td></tr><tr><th style="border:1px solid #cbd5e1;padding:6px 10px;background:#eff6ff;text-align:left">Grand Total</th><th style="border:1px solid #cbd5e1;padding:6px 10px;background:#eff6ff;text-align:right">₹ 0.00</th></tr></table><p></p>`,
      callout: `<div style="background:#eff6ff;border-left:4px solid #2563eb;border-radius:6px;padding:12px 16px;margin:12px 0"><b>Key Note:</b> Write your important highlight here.</div><p></p>`,
    };
    document.execCommand('insertHTML', false, blocks[v]);
    shell.markDirty();
  }
  function wordCount() {
    const t = page.innerText, words = t.trim() ? t.trim().split(/\s+/) : [], n = words.length;
    const paras = [...page.querySelectorAll('p,h1,h2,h3,h4,li')].filter(p => p.textContent.trim()).length;
    const sentences = Math.max(n ? 1 : 0, (t.match(/[.!?।]+(\s|$)/g) || []).length);
    const syl = (w) => { w = w.toLowerCase().replace(/[^a-z]/g, ''); if (!w) return 0; if (w.length <= 3) return 1; return Math.max(1, (w.replace(/(?:[^laeiouy]es|ed|[^laeiouy]e)$/, '').replace(/^y/, '').match(/[aeiouy]{1,2}/g) || []).length); };
    const latin = words.filter(w => /[a-z]/i.test(w)), sy = latin.reduce((a, w) => a + syl(w), 0);
    const flesch = latin.length > 20 && latin.length / n > 0.6 ? Math.round(206.835 - 1.015 * (latin.length / sentences) - 84.6 * (sy / latin.length)) : null;
    const ease = flesch == null ? '' : flesch >= 70 ? 'Easy' : flesch >= 50 ? 'Fairly difficult' : 'Difficult';
    const STOP = new Set('the a an and or but of to in on at for with is are was were be been it this that as by from i you he she we they my your his her our their not no so if then than there here have has had do does did will would can could should may might also into about over just very more most all any some such only its which who what when where why how la ani ahe ani te ha hi he ki va'.split(' '));
    const freq = new Map(); words.forEach(w => { const k = w.toLowerCase().replace(/^[^\p{L}\p{N}]+|[^\p{L}\p{N}]+$/gu, ''); if (k.length > 2 && !STOP.has(k)) freq.set(k, (freq.get(k) || 0) + 1); });
    const top = [...freq].sort((x, y) => y[1] - x[1]).slice(0, 8);
    const mins = (wpm) => { const m = n / wpm; return m < 1 ? `${Math.max(1, Math.round(m * 60))} sec` : `${Math.round(m)} min`; };
    const row = (k, v) => `<span>${k}</span><b>${v}</b>`;
    dialog({
      title: 'Document statistics',
      body: `<div class="stat-grid">${row('Words', n.toLocaleString())}${row('Characters (with spaces)', t.length.toLocaleString())}${row('Characters (no spaces)', t.replace(/\s/g, '').length.toLocaleString())}${row('Sentences', sentences.toLocaleString())}${row('Paragraphs', paras.toLocaleString())}${row('Pages (approx.)', Math.max(1, Math.ceil(n / 450)))}${row('Words per sentence', sentences ? (n / sentences).toFixed(1) : 0)}${row('Reading time', mins(230))}${row('Speaking time', mins(130))}${flesch == null ? '' : row('Readability', `${Math.max(0, Math.min(100, flesch))} · ${ease}`)}</div>
        ${top.length ? `<div class="section-title" style="margin:14px 0 6px">Most used words</div><div class="mm-chips">${top.map(([w, k]) => `<span class="chip">${esc(w)} <b>${k}</b></span>`).join('')}</div>` : ''}`,
      buttons: [{ label: 'Close', value: true, kind: 'primary' }],
    });
  }
  /* ---------- v2.12 tools ---------- */
  const domEdit = (msg, fn) => {
    if (layout.track) { toast('Turn off Track changes first'); return false; }
    const before = page.innerHTML; if (fn() === false) return false;
    changed(); toast(msg, 6000, { label: 'Undo', run: () => { page.innerHTML = before; changed(); } }); return true;
  };
  const BLOCK = 'P,H1,H2,H3,H4,H5,H6,LI,DIV,BLOCKQUOTE,PRE';
  // top-level blocks touched by the selection (or all of them)
  function selBlocks({ all = true } = {}) {
    const s = getSelection(); const r = s.rangeCount && page.contains(s.anchorNode) && !s.isCollapsed ? s.getRangeAt(0) : (savedRange && !savedRange.collapsed ? savedRange : null);
    const kids = [...page.children];
    if (!r) return all ? { blocks: kids, whole: true } : { blocks: [], whole: false };
    return { blocks: kids.filter(k => r.intersectsNode(k)), whole: false, range: r };
  }
  function sortLines() {
    restore();
    const { blocks, range } = selBlocks();
    // inside a single list → sort its items
    const anc = range ? (range.commonAncestorContainer.nodeType === 1 ? range.commonAncestorContainer : range.commonAncestorContainer.parentElement) : null;
    const inList = anc?.closest('ul,ol');
    const list = inList && page.contains(inList) ? inList : (blocks.length === 1 && /^(UL|OL)$/.test(blocks[0].tagName) ? blocks[0] : null);
    const items = list ? [...list.children].filter(x => x.tagName === 'LI') : blocks.filter(b => b.textContent.trim() || b.querySelector('img'));
    if (!list && items.some(b => !BLOCK.split(',').includes(b.tagName) || b.querySelector('table,img'))) return toast('Select the lines (paragraphs or a list) you want to sort');
    if (items.length < 2) return toast('Select at least 2 lines to sort');
    sheet('Sort lines', [{ label: 'A → Z', icon: 'arrow-down-a-z', value: 1 }, { label: 'Z → A', icon: 'arrow-down-z-a', value: -1 }, { label: 'A → Z and remove repeated lines', icon: 'copy-x', value: 2 }]).then(dir => {
      if (!dir) return;
      domEdit(`Sorted ${items.length} lines`, () => {
        const coll = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });
        let order = items.map(b => ({ html: b.innerHTML, text: b.textContent.trim(), tag: b.tagName, attrs: [...b.attributes] }));
        order.sort((x, y) => coll.compare(x.text, y.text) * (dir === -1 ? -1 : 1));
        if (dir === 2) { const seen = new Set(); order = order.filter(o => { const k = o.text.toLowerCase(); if (seen.has(k)) return false; seen.add(k); return true; }); }
        items.forEach((b, i) => { if (i < order.length) b.innerHTML = order[i].html; else b.remove(); });
      });
    });
  }
  async function cleanupText() {
    const o = await form('Clean up text', [
      { key: 'sp', label: 'Remove double spaces', type: 'checkbox', value: true },
      { key: 'empty', label: 'Remove empty lines', type: 'checkbox', value: true },
      { key: 'punct', label: 'Fix spaces around , . ; : ! ?', type: 'checkbox', value: true },
      { key: 'caps', label: 'Capital letter at the start of sentences', type: 'checkbox', value: false },
      { key: 'quotes', label: 'Curly quotes “ ” instead of " "', type: 'checkbox', value: false },
    ], 'Clean up', 'Works on the selected text, or the whole document when nothing is selected.');
    if (!o) return;
    restore(); const { blocks } = selBlocks();
    let n = 0;
    domEdit('Text cleaned up', () => {
      blocks.forEach(b => {
        const tw = document.createTreeWalker(b, NodeFilter.SHOW_TEXT); const nodes = []; while (tw.nextNode()) nodes.push(tw.currentNode);
        nodes.forEach((tn, idx) => {
          let v = tn.nodeValue; const v0 = v;
          if (o.sp) { v = v.replace(/[ \u00A0]{2,}/g, ' '); if (idx === 0) v = v.replace(/^[ \u00A0]+/, ''); }
          if (o.punct) v = v.replace(/[ \u00A0]+([,.;:!?])/g, '$1').replace(/([,;:!?])(?=[A-Za-z\u0900-\u097F])/g, '$1 ');
          if (o.quotes) v = v.replace(/(^|[\s(\[{])"/g, '$1“').replace(/"/g, '”').replace(/(^|[\s(\[{])'/g, '$1‘').replace(/'/g, '’');
          if (o.caps) v = v.replace(/(^|[.!?]\s+)([a-z])/g, (m, p1, c) => (idx === 0 || p1 ? p1 + c.toUpperCase() : m));
          if (v !== v0) { tn.nodeValue = v; n++; }
        });
        if (o.empty && /^(P|DIV|H[1-6])$/.test(b.tagName) && !b.textContent.replace(/\u200B/g, '').trim() && !b.querySelector('img,table,hr,svg') && page.children.length > 1) { b.remove(); n++; }
      });
      if (!n) { toast('Nothing to clean up'); return false; }
    });
  }
  async function textToTable() {
    restore(); const { blocks, whole } = selBlocks({ all: false });
    const lines = blocks.filter(b => /^(P|DIV)$/.test(b.tagName) && b.textContent.trim());
    if (whole || lines.length < 1) return toast('Select the lines to turn into a table');
    const o = await form('Text to table', [
      { key: 'sep', label: 'Columns are separated by', type: 'select', value: 'auto', options: [['auto', 'Detect automatically'], ['\t', 'Tabs'], [',', 'Commas'], [';', 'Semicolons'], ['|', 'Pipes |'], ['  ', 'Two or more spaces']] },
      { key: 'hdr', label: 'First line is a header row', type: 'checkbox', value: true },
    ], 'Convert');
    if (!o) return;
    const texts = lines.map(b => b.innerText.replace(/\n+$/, ''));
    let sep = o.sep; if (sep === 'auto') sep = ['\t', '|', ';', ','].find(c => texts.every(t => t.includes(c))) || '  ';
    const split = (t) => (sep === '  ' ? t.trim().split(/\s{2,}/) : t.split(sep)).map(x => x.trim());
    const rows = texts.map(split), cols = Math.max(...rows.map(r => r.length));
    const html = `<table><tbody>${rows.map((r, i) => `<tr>${Array.from({ length: cols }, (_, c) => { const v = esc(r[c] ?? '') || '<br>'; return i === 0 && o.hdr ? `<th style="background:#D9E2F3">${v}</th>` : `<td>${v}</td>`; }).join('')}</tr>`).join('')}</tbody></table>`;
    domEdit(`Made a ${rows.length}×${cols} table`, () => { const t = h(html); lines[0].before(t); lines.forEach(b => b.remove()); if (!t.nextElementSibling) t.after(h('<p><br></p>')); });
  }
  async function insertQr() {
    saveSel();
    const o = await form('Insert QR code', [
      { key: 't', label: 'Link or text', type: 'textarea', value: '', placeholder: 'https://…  or  upi://pay?pa=name@bank' },
      { key: 'size', label: 'Size', type: 'select', value: '25', options: [['15', 'Small'], ['25', 'Medium'], ['40', 'Large']] },
    ], 'Insert');
    if (!o || !o.t.trim()) return;
    const QR = (await import('qrcode')).default;
    const src = await QR.toDataURL(o.t.trim(), { width: 600, margin: 2, errorCorrectionLevel: 'M' });
    exec('insertHTML', `<img src="${src}" alt="QR code" style="width:${o.size}%">`);
  }
  async function numWords() {
    restore(); const s = getSelection(); const txt = s.rangeCount ? s.toString().trim() : '';
    const val = parseFloat(txt.replace(/[₹$,\s]|Rs\.?|INR/gi, ''));
    const o = await form('Number to words', [
      { key: 'n', label: 'Number', type: 'number', value: Number.isFinite(val) ? val : '' },
      { key: 'style', label: 'Style', type: 'select', value: 'inr', options: [['inr', 'Rupees … Only (cheques & invoices)'], ['plain', 'Plain words']] },
      { key: 'sys', label: 'Number system', type: 'select', value: 'indian', options: [['indian', 'Indian (Lakh, Crore)'], ['intl', 'International (Million)']] },
      { key: 'how', label: 'Insert', type: 'select', value: txt && Number.isFinite(val) ? 'after' : 'words', options: [['after', 'Number followed by (words)'], ['words', 'Words only']] },
    ], 'Insert', txt && Number.isFinite(val) ? '' : 'Tip: select a number in your text first.');
    if (!o || o.n === '') return;
    const w = numberToWords(+o.n, { style: o.style, system: o.sys });
    const num = (+o.n).toLocaleString('en-IN', { maximumFractionDigits: 2 });
    exec('insertText', o.how === 'after' ? `${txt && Number.isFinite(val) ? txt : num} (${w})` : w);
  }
  let mm = null;
  async function mmLoad() {
    const [f] = await pickFiles('.xlsx,.xls,.csv,.ods,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'); if (!f) return;
    const XLSX = (await import('xlsx-js-style')).default;
    const wbk = extOf(f.name) === 'csv' ? await readBook(await f.text(), { type: 'string' }) : await readBook(await f.arrayBuffer(), { type: 'array', cellDates: true });
    const rows = XLSX.utils.sheet_to_json(wbk.Sheets[wbk.SheetNames[0]], { header: 1, raw: false, defval: '' }).filter(r => r.some(v => String(v).trim()));
    if (rows.length < 2) return toast('The sheet needs a header row and at least one data row');
    mm = { name: f.name, fields: rows[0].map((v, i) => String(v).trim() || `Column ${i + 1}`), rows: rows.slice(1).map(r => r.map(v => String(v))) };
  }
  async function mailMerge() {
    saveSel();
    if (!mm) {
      const ok = await dialog({ title: 'Mail merge', body: `<p>Make many personalised letters, certificates or invoices from one document.</p><ol class="mm-steps"><li>Choose an Excel or CSV file — the first row has the field names (Name, Address…).</li><li>Put the fields into your document.</li><li>Tap <b>Create</b> — you get one page for every row.</li></ol>`, buttons: [{ label: 'Cancel', value: null }, { label: 'Choose data file', value: true, kind: 'primary' }] });
      if (!ok) return; await mmLoad(); if (!mm) return;
    }
    const w = await dialog({
      title: 'Mail merge',
      body: `<p class="hint" style="margin-top:0">Data: <b>${esc(mm.name)}</b> · ${mm.rows.length} row(s). Tap a field to put it at the cursor.</p><div class="mm-chips">${mm.fields.map((f, i) => `<button class="chip" data-i="${i}">${icon('plus', 'sm')} ${esc(f)}</button>`).join('')}</div>
        <p class="hint">Fields in the document: <b>${page.querySelectorAll('.mm-field').length}</b></p>`,
      buttons: [{ label: 'Change data', value: 'data' }, { label: 'Close', value: null }, { label: 'Create', value: 'go', kind: 'primary' }],
      onOpen(el, finish) { el.querySelectorAll('[data-i]').forEach(b => b.onclick = () => finish({ f: mm.fields[+b.dataset.i] })); },
    });
    if (!w) return;
    if (w === 'data') { mm = null; await mmLoad(); return mm && mailMerge(); }
    if (w.f) { exec('insertHTML', `<span class="mm-field" contenteditable="false" data-f="${esc(w.f)}">«${esc(w.f)}»</span>&#8203;`); toast(`Added «${w.f}»`, 1500); return; }
    if (!page.querySelector('.mm-field')) return toast('Put at least one field into the document first');
    const tpl = cleanHtml();
    const html = mm.rows.map(row => { const d = document.createElement('div'); d.innerHTML = tpl; d.querySelectorAll('.mm-field').forEach(sp => sp.replaceWith(document.createTextNode(row[mm.fields.indexOf(sp.dataset.f)] ?? ''))); return d.innerHTML; }).join('<hr class="pagebreak">').replace(/\u200B/g, '');
    if (shell.isDirty()) await shell.save(true);
    toast(`Created ${mm.rows.length} page(s)`);
    window.__om.openEditor('word', { template: { html: () => html }, name: `${baseName(ctx.name)} - merged.docx` });
  }
  async function pageSetup() {
    const r = await form('Page setup', [
      { key: 'size', label: 'Paper size', type: 'select', value: layout.size, options: Object.keys(PAGES).map(k => [k, k]) },
      { key: 'orient', label: 'Orientation', type: 'select', value: layout.orient, options: [['portrait', 'Portrait'], ['landscape', 'Landscape']] },
      { key: 'margin', label: 'Margins', type: 'select', value: layout.margin, options: [[96, 'Normal (1")'], [48, 'Narrow (0.5")'], [72, 'Moderate (0.75")'], [144, 'Wide (1.5")']] }], 'Apply');
    if (r) { layout.size = r.size; layout.orient = r.orient; layout.margin = +r.margin; applyLayout(); changed(); }
  }
  function toggleRead() {
    readMode = !readMode;
    page.contentEditable = readMode ? 'false' : 'true';
    container.querySelector('.dock').style.display = readMode ? 'none' : '';
    shell.bar.querySelector('[data-a=read]').classList.toggle('active', readMode);
    toast(readMode ? 'Read mode' : 'Editing');
  }

  // ---- Find & replace ----
  let hits = [], hi = -1;
  function clearMarks() { page.querySelectorAll('mark.om-find').forEach(m => { const p = m.parentNode; m.replaceWith(...m.childNodes); p.normalize(); }); hits = []; hi = -1; }
  function openFind() {
    if (findHost.firstChild) { findHost.querySelector('input').focus(); return; }
    const bar = h(`<div class="find-bar"><input class="q" placeholder="Find"><input class="rp" placeholder="Replace with"><span class="cnt" style="font-size:12px;color:var(--muted);min-width:44px"></span>
      <button class="icon-btn" data-a="prev">${icon('chevron-up')}</button><button class="icon-btn" data-a="next">${icon('chevron-down')}</button>
      <button class="btn tonal" data-a="one">Replace</button><button class="btn tonal" data-a="all">All</button><button class="icon-btn" data-a="close">${icon('x')}</button></div>`);
    findHost.appendChild(bar);
    const q = bar.querySelector('.q'), rp = bar.querySelector('.rp'), cnt = bar.querySelector('.cnt');
    const run = () => {
      clearMarks(); const term = q.value; if (!term) { cnt.textContent = ''; return; }
      const walker = document.createTreeWalker(page, NodeFilter.SHOW_TEXT); const nodes = [];
      while (walker.nextNode()) nodes.push(walker.currentNode);
      const low = term.toLowerCase();
      nodes.forEach(n => {
        let idx, node = n;
        while (node && (idx = node.data.toLowerCase().indexOf(low)) >= 0) {
          const after = node.splitText(idx); node = after.splitText(term.length);
          const m = document.createElement('mark'); m.className = 'om-find'; after.replaceWith(m); m.appendChild(after); hits.push(m);
        }
      });
      cnt.textContent = hits.length ? `1/${hits.length}` : '0'; if (hits.length) go(0);
    };
    const go = (i) => { hits[hi]?.classList.remove('cur'); hi = (i + hits.length) % hits.length; const m = hits[hi]; m.classList.add('cur'); m.scrollIntoView({ block: 'center', behavior: 'smooth' }); cnt.textContent = `${hi + 1}/${hits.length}`; };
    q.oninput = run;
    bar.querySelector('[data-a=next]').onclick = () => hits.length && go(hi + 1);
    bar.querySelector('[data-a=prev]').onclick = () => hits.length && go(hi - 1);
    bar.querySelector('[data-a=one]').onclick = () => { if (!hits.length) return; hits[hi].replaceWith(document.createTextNode(rp.value)); hits.splice(hi, 1); changed(); cnt.textContent = hits.length ? '' : '0'; if (hits.length) go(Math.min(hi, hits.length - 1)); };
    bar.querySelector('[data-a=all]').onclick = () => { const n = hits.length; hits.forEach(m => m.replaceWith(document.createTextNode(rp.value))); hits = []; page.normalize(); changed(); toast(`Replaced ${n}`); cnt.textContent = '0'; };
    bar.querySelector('[data-a=close]').onclick = () => { clearMarks(); page.normalize(); findHost.innerHTML = ''; };
    q.focus();
  }

  async function exportPdf() {
    let [w, hgt] = PAGES[layout.size]; if (layout.orient === 'landscape') [w, hgt] = [hgt, w];
    const blob = await withLoading('Creating PDF…', () => elementToPdf(cleanHtml(), { width: w, height: hgt, margin: layout.margin, css: page.style.cssText, header: layout.header, footer: layout.footer, pageNum: layout.pageNum, watermark: layout.watermark, bg: layout.pageColor, columns: layout.columns }));
    await shell.exportFile(blob, baseName(ctx.name) + '.pdf');
  }

  applyLayout(); updateCount();
  if (opts.file && extOf(opts.file.name) === 'docx') { shell.setDirty(false); shell.status('Opened'); if (!opts.id) ctx.keep(); }
  else if (opts.file) { shell.setDirty(false); if (!opts.id) ctx.keep(); } // only looking at a .txt must not create a .docx
  else shell.setDirty(true);
  setTimeout(() => { if (!opts.file) { page.focus(); } }, 100);

  return {
    save: (...a) => shell.save(...a), isDirty: shell.isDirty,
    onBack: () => { if (findHost.firstChild) { findHost.querySelector('[data-a=close]').click(); return true; } if (readMode && opts.file) { toggleRead(); return true; } return false; },
    destroy() { if (speaking) window.speechSynthesis?.cancel(); shell.destroy(); ro.disconnect(); resizeObs.disconnect(); document.removeEventListener('selectionchange', saveSel); },
  };
}

/** Downscale big photos so documents stay small. */
export async function downscale(file, max = 1600, q = 0.85) {
  const url = URL.createObjectURL(file);
  try {
    const img = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = url; });
    const s = Math.min(1, max / Math.max(img.width, img.height));
    const c = document.createElement('canvas'); c.width = Math.round(img.width * s); c.height = Math.round(img.height * s);
    const g = c.getContext('2d');
    const png = file.type === 'image/png';
    if (!png) { g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); }
    g.drawImage(img, 0, 0, c.width, c.height);
    return c.toDataURL(png ? 'image/png' : 'image/jpeg', q);
  } finally { URL.revokeObjectURL(url); }
}
