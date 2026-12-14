// Word processor: open .docx/.txt/.html/.md, rich editing, save .docx, export PDF/TXT/HTML.
import mammoth from 'mammoth';
import { createShell, tb, sep, sel } from './shell.js';
import { icon, h, esc, toast, pickColor, prompt, form, sheet, withLoading, dialog, isComposing } from '../core/ui.js';
import { pickFiles, ACCEPT, extOf, baseName, blobToDataURL } from '../core/io.js';
import { getSettings } from '../core/store.js';
import { htmlToDocx } from './docx-export.js';
import { elementToPdf } from './pdf-export.js';

const FONTS = ['Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Verdana', 'Courier New', 'Trebuchet MS', 'Garamond', 'Comic Sans MS', 'Noto Sans Devanagari'];
const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 72];
const PAGES = { A4: [794, 1123], Letter: [816, 1056], Legal: [816, 1344], A5: [559, 794] };

async function loadContent(file, opts) {
  if (opts.template) return opts.template.html();
  if (!file) return '<p><br></p>';
  const ext = extOf(file.name);
  if (ext === 'docx') {
    const r = await mammoth.convertToHtml({ arrayBuffer: await file.arrayBuffer() }, {
      styleMap: ["p[style-name='Title'] => h1:fresh", "p[style-name='Subtitle'] => h2:fresh", "u => u", "strike => s", "p[style-name='Quote'] => blockquote:fresh"],
      convertImage: mammoth.images.imgElement(img => img.read('base64').then(b => ({ src: `data:${img.contentType};base64,${b}` }))),
    });
    return r.value || '<p><br></p>';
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
  const html = await loadContent(opts.file, opts);
  const layout = { size: 'A4', orient: 'portrait', margin: 96 };
  let pageView = settings.pageView && window.innerWidth >= 700;
  let readMode = false;
  let savedRange = null;

  const page = h(`<div class="doc-page" contenteditable="true" spellcheck="${settings.spell}"></div>`);
  page.innerHTML = html;
  const scroll = h('<div class="doc-scroll"></div>');
  const wrap = h('<div style="position:relative"></div>');
  wrap.appendChild(page); scroll.appendChild(wrap);
  const findHost = h('<div></div>');
  const status = h('<div class="statusbar"><span class="wc"></span><span class="zm"></span></div>');

  const exec = (cmd, val = null) => { restore(); page.focus(); document.execCommand(cmd, false, val); changed(); };
  const saveSel = () => { const s = getSelection(); if (s.rangeCount && page.contains(s.anchorNode)) savedRange = s.getRangeAt(0).cloneRange(); };
  const restore = () => { if (savedRange && document.activeElement !== page) { const s = getSelection(); s.removeAllRanges(); s.addRange(savedRange); } };
  document.addEventListener('selectionchange', saveSel);

  // Wrap selection in a span with a style (font size / family / colors), robustly.
  function styleSelection(prop, value) {
    restore(); page.focus();
    document.execCommand('styleWithCSS', false, false);
    document.execCommand('fontSize', false, '7');
    page.querySelectorAll('font[size="7"]').forEach(f => {
      const sp = document.createElement('span'); sp.style[prop] = value;
      sp.innerHTML = f.innerHTML; f.replaceWith(sp);
      sp.querySelectorAll('span').forEach(inner => { if (inner.style[prop]) inner.style[prop] = ''; });
    });
    changed();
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
    build: async () => ({ blob: await htmlToDocx(cleanHtml(), { ...layout, title: baseName(ctx.name), author: settings.author }), ext: 'docx' }),
    exports: [
      { label: 'Export as PDF', icon: 'file-type', run: exportPdf },
      { label: 'Export as Text (.txt)', icon: 'file-text', run: () => shell.exportFile(new Blob([page.innerText], { type: 'text/plain' }), baseName(ctx.name) + '.txt') },
      { label: 'Export as Web page (.html)', icon: 'code', run: () => shell.exportFile(new Blob([`<!DOCTYPE html><html><head><meta charset="utf-8"><title>${esc(baseName(ctx.name))}</title></head><body style="font-family:Calibri,Arial;max-width:800px;margin:auto">${cleanHtml()}</body></html>`], { type: 'text/html' }), baseName(ctx.name) + '.html') },
      { label: 'Print', icon: 'printer', run: () => window.print() },
    ],
    extraMenu: [
      { label: 'Find & replace', icon: 'search', run: () => openFind() },
      { label: 'Word count', icon: 'hash', run: () => wordCount() },
      { label: 'Page setup', icon: 'ruler', run: () => pageSetup() },
    ],
    tabs: {
      Home(r) {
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
        sel(r, [['P', 'Normal'], ['H1', 'Heading 1'], ['H2', 'Heading 2'], ['H3', 'Heading 3'], ['BLOCKQUOTE', 'Quote']], 'P', v => exec('formatBlock', v), 104);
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
      },
      Review(r) {
        tb(r, { icon: 'search', label: 'Find & replace', onClick: () => openFind() });
        tb(r, { icon: 'hash', label: 'Word count', onClick: wordCount });
        tb(r, { icon: 'spell-check', label: 'Spelling', on: page.spellcheck, onClick: function () { page.spellcheck = !page.spellcheck; this.classList?.toggle('on'); toast('Spell check ' + (page.spellcheck ? 'on' : 'off')); } });
        tb(r, { icon: 'book-open', label: 'Read mode', onClick: toggleRead });
        tb(r, { icon: 'case-upper', label: 'UPPERCASE', onClick: () => changeCase(s => s.toUpperCase()) });
        tb(r, { icon: 'case-lower', label: 'lowercase', onClick: () => changeCase(s => s.toLowerCase()) });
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
  page.addEventListener('paste', (e) => {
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
      exec('insertHTML', d.body.innerHTML);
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
  function wordCount() {
    const t = page.innerText; const words = t.trim() ? t.trim().split(/\s+/).length : 0;
    const paras = page.querySelectorAll('p,h1,h2,h3,li').length;
    dialog({ title: 'Word count', body: `<table style="width:100%;font-size:15px;line-height:2"><tr><td>Words</td><td align=right><b>${words.toLocaleString()}</b></td></tr><tr><td>Characters (with spaces)</td><td align=right><b>${t.length.toLocaleString()}</b></td></tr><tr><td>Characters (no spaces)</td><td align=right><b>${t.replace(/\s/g, '').length.toLocaleString()}</b></td></tr><tr><td>Paragraphs</td><td align=right><b>${paras}</b></td></tr><tr><td>Reading time</td><td align=right><b>${Math.max(1, Math.round(words / 220))} min</b></td></tr></table>` });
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
    const blob = await withLoading('Creating PDF…', () => elementToPdf(cleanHtml(), { width: w, height: hgt, margin: layout.margin, css: page.style.cssText }));
    await shell.exportFile(blob, baseName(ctx.name) + '.pdf');
  }

  applyLayout(); updateCount();
  if (opts.file && extOf(opts.file.name) === 'docx') { shell.setDirty(false); shell.status('Opened'); if (!opts.id) ctx.persist(opts.file, 'docx'); }
  else shell.setDirty(true);
  setTimeout(() => { if (!opts.file) { page.focus(); } }, 100);

  return {
    save: (silent) => shell.save(silent), isDirty: shell.isDirty,
    onBack: () => { if (findHost.firstChild) { findHost.querySelector('[data-a=close]').click(); return true; } if (readMode && opts.file) { toggleRead(); return true; } return false; },
    destroy() { shell.destroy(); ro.disconnect(); resizeObs.disconnect(); document.removeEventListener('selectionchange', saveSel); },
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
