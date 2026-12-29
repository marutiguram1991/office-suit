// Shared editor chrome: app bar, ribbon tabs, save/export menu, autosave.
import { icon, h, esc, prompt, sheet, toast, withLoading } from '../core/ui.js';
import { saveToDevice, shareFile, baseName, extOf } from '../core/io.js';
import { getSettings } from '../core/store.js';
import { fileIcon } from '../core/art.js';
import { slideIn, reduced } from '../core/motion.js';

const ACCENT = { word: 'var(--word)', excel: 'var(--excel)', ppt: 'var(--ppt)', pdf: 'var(--pdf)', image: 'var(--image)' };

/**
 * opts: { kind, ctx, tabs: {name: renderFn(ribbonEl)}, actions: [extra appbar buttons html], undo, redo,
 *         build(): Promise<{blob, ext}>, exports: [{label, icon, run}], extraMenu: [...] }
 */
export function createShell(container, opts) {
  const { ctx, kind } = opts;
  container.style.setProperty('--accent', ACCENT[kind]);
  let dirty = false, autosaveTimer = null;
  const bar = h(`<div class="appbar editor-bar">
    <button class="icon-btn" data-a="back">${icon('chevron-left')}</button>
    ${fileIcon(kind, 'xs')}
    <div class="title editable"><span class="nm"></span><small class="st"></small></div>
    ${opts.undo ? `<button class="icon-btn" data-a="undo">${icon('undo-2')}</button><button class="icon-btn" data-a="redo">${icon('redo-2')}</button>` : ''}
    ${(opts.actions || []).join('')}
    ${opts.build ? `<button class="icon-btn" data-a="save">${icon('save')}</button><button class="icon-btn" data-a="share">${icon('share-2')}</button>` : ''}
    <button class="icon-btn" data-a="more">${icon('ellipsis-vertical')}</button></div>`);
  container.appendChild(bar);
  const nm = bar.querySelector('.nm'), st = bar.querySelector('.st');
  const showName = () => { nm.textContent = baseName(ctx.name); };
  showName();
  const status = (s) => {
    st.textContent = s;
    if (/^(Saved|Auto-saved|Synced)/.test(s)) { st.classList.remove('st-ok'); void st.offsetWidth; st.classList.add('st-ok'); }
    else st.classList.remove('st-ok');
  };

  bar.querySelector('[data-a=back]').onclick = () => ctx.close();
  bar.querySelector('.title').onclick = async () => {
    const n = await prompt('Rename file', baseName(ctx.name));
    if (n && n.trim()) { ctx.setName(n.trim() + (extOf(ctx.name) ? '.' + extOf(ctx.name) : '')); showName(); markDirty(); }
  };
  if (opts.undo) {
    bar.querySelector('[data-a=undo]').onclick = opts.undo;
    bar.querySelector('[data-a=redo]').onclick = opts.redo;
  }

  async function save(silent = false, ask = !silent) {
    if (!opts.build) return;
    const { blob, ext } = await opts.build(); // the editor also sets ctx.patched: true when nothing of the original is lost
    if (ask) await ctx.askTarget(ask === 'leaving');
    const where = await ctx.persist(blob, ext);
    const kept = where === 'app' && ctx.needsChoice(); // the original was left alone
    showName();
    const CL = { google: 'Google', microsoft: 'OneDrive' }[ctx.cloud?.p];
    dirty = false; status(where === 'cloud' ? (silent ? 'Synced to ' : 'Saved to ') + CL : where === 'phone' ? (silent ? 'Auto-saved to phone' : 'Saved to phone') : kept ? 'Saved in OfficeMate only' : silent ? 'Auto-saved' : 'Saved');
    if (kept) ctx.tellKept();
    if (!silent && !kept) toast(where === 'cloud' ? `Saved — synced to ${CL}` : where === 'phone' ? 'Saved — the file on your phone is updated' : 'Saved in OfficeMate');
    return { blob, ext };
  }
  function markDirty() {
    dirty = true; status('Edited');
    if (getSettings().autosave && opts.build) {
      clearTimeout(autosaveTimer);
      autosaveTimer = setTimeout(() => save(true).catch(() => status('Auto-save failed')), 4000);
    }
  }
  if (opts.build) bar.querySelector('[data-a=share]').onclick = async () => {
    try { const out = await withLoading('Preparing…', () => save(true)); await shareFile(out.blob, ctx.name); } catch (e) { toast('Failed: ' + (e.message || e)); }
  };
  if (opts.build) bar.querySelector('[data-a=save]').onclick = () => withLoading('Saving…', () => save()).catch(e => toast('Save failed: ' + e.message));

  bar.querySelector('[data-a=more]').onclick = async () => {
    const items = [
      opts.build && { icon: 'download', label: 'Save to phone', value: 'device' },
      opts.build && { icon: 'share-2', label: 'Share', value: 'share' },
      opts.build && ctx.saveToCloud && !ctx.cloud && { icon: 'cloud-upload', label: 'Save to Google / OneDrive…', value: 'cloud' },
      ...(opts.exports || []).map((e, i) => ({ icon: e.icon || 'file-output', label: e.label, value: 'x' + i })),
      ctx.canRestore() && { icon: 'history', label: 'Restore original file', value: 'restore' },
      ctx.versions?.().length && { icon: 'history', label: `Version history (${ctx.versions().length})`, value: 'versions' },
      (opts.extraMenu || []).length ? '-' : null,
      ...(opts.extraMenu || []).map((e, i) => ({ icon: e.icon, label: e.label, value: 'm' + i })),
    ];
    const r = await sheet(baseName(ctx.name), items);
    if (!r) return;
    try {
      if (r === 'restore') await ctx.restoreOriginal();
      else if (r === 'versions') { if (dirty) await withLoading('Saving…', () => save(true)); await ctx.showVersions(); }
      else if (r === 'device') {
        const out = await withLoading('Saving…', () => save(true));
        const s = await saveToDevice(out.blob, ctx.name); toast(`Saved to ${s.where}/${s.name}`);
      } else if (r === 'cloud') {
        const out = await withLoading('Saving…', () => save(true));
        await ctx.saveToCloud(out.blob, out.ext); status(ctx.cloud ? 'Synced' : st.textContent);
      } else if (r === 'share') {
        const out = await withLoading('Preparing…', () => save(true));
        await shareFile(out.blob, ctx.name);
      } else if (r[0] === 'x') {
        await opts.exports[+r.slice(1)].run();
      } else if (r[0] === 'm') {
        await opts.extraMenu[+r.slice(1)].run();
      }
    } catch (e) { console.error(e); toast('Failed: ' + (e.message || e)); }
  };

  // Bottom tool dock (WPS-style): panel of tools above a tab strip; tap the active tab to hide/show.
  let ribbon = null, reshow = () => {};
  if (opts.tabs) {
    const names = Object.keys(opts.tabs);
    const dock = h('<div class="dock"></div>');
    const tabsEl = h(`<div class="ribbon-tabs"><button class="dock-toggle" title="Show / hide tools">${icon('chevron-down', 'sm')}</button>${names.map((n, i) => `<button class="${i ? '' : 'on'}" data-t="${esc(n)}">${esc(n)}</button>`).join('')}</div>`);
    ribbon = h('<div class="ribbon"></div>');
    dock.append(ribbon, tabsEl);
    container.appendChild(dock);
    let current = names[0];
    const setOpen = (open) => {
      dock.classList.toggle('collapsed', !open);
      tabsEl.querySelector('.dock-toggle').innerHTML = icon(open ? 'chevron-down' : 'chevron-up', 'sm');
    };
    // Closing: the page takes the space at once and a copy of the tool row sinks behind the tab strip.
    const fold = () => {
      if (!reduced()) {
        const g = ribbon.cloneNode(true); g.className = 'ribbon ribbon-out'; g.inert = true; g.style.bottom = tabsEl.offsetHeight + 'px';
        dock.appendChild(g); g.scrollLeft = ribbon.scrollLeft;
        g.animate([{ transform: 'none', opacity: 1 }, { transform: 'translateY(100%)', opacity: 0.4 }], { duration: 220, easing: 'cubic-bezier(.3,0,.8,.15)', fill: 'forwards' });
        setTimeout(() => g.remove(), 230);
      }
      setOpen(false);
    };
    const show = (n) => {
      current = n;
      tabsEl.querySelectorAll('button[data-t]').forEach(b => b.classList.toggle('on', b.dataset.t === n));
      ribbon.innerHTML = ''; opts.tabs[n](ribbon); ribbon.scrollLeft = 0;
      setOpen(true);
    };
    tabsEl.querySelectorAll('button').forEach(b => b.onmousedown = (e) => e.preventDefault());
    tabsEl.querySelectorAll('button[data-t]').forEach(b => b.onclick = () => {
      const shut = dock.classList.contains('collapsed'), d = names.indexOf(b.dataset.t) - names.indexOf(current);
      if (!d && !shut) return fold();
      show(b.dataset.t); slideIn(ribbon, shut ? 0 : Math.sign(d));
      b.scrollIntoView({ block: 'nearest', inline: 'nearest', behavior: reduced() ? 'auto' : 'smooth' });
    });
    tabsEl.querySelector('.dock-toggle').onclick = () => { if (dock.classList.contains('collapsed')) { setOpen(true); slideIn(ribbon, 0); } else fold(); };
    show(names[0]);
    reshow = () => { const c = dock.classList.contains('collapsed'); show(current); setOpen(!c); };
  }

  // Soft keyboard: give the writing area the room (hide tab strip + status bar, keep one tool row)
  const baseH = { v: window.innerHeight };
  const onResize = () => {
    const kbGuess = document.documentElement.classList.contains('kb-guess') ? parseInt(document.documentElement.style.getPropertyValue('--kb')) || 0 : 0;
    const vh = (window.visualViewport ? window.visualViewport.height : window.innerHeight) - kbGuess;
    if (window.innerHeight > baseH.v) baseH.v = window.innerHeight;
    const open = kbGuess > 0 || baseH.v - vh > 150 || (document.activeElement && container.contains(document.activeElement) && baseH.v - window.innerHeight > 150);
    container.classList.toggle('kb-open', !!open);
    if (open) setTimeout(() => {
      const s = getSelection();
      if (s.rangeCount && container.contains(s.anchorNode)) {
        const r = s.getRangeAt(0).getBoundingClientRect(); const n = s.anchorNode.nodeType === 1 ? s.anchorNode : s.anchorNode.parentElement;
        if (!r.height || r.bottom > vh - 60 || r.top < 60) n?.scrollIntoView({ block: 'center' });
      } else document.activeElement?.scrollIntoView?.({ block: 'nearest' });
    }, 120);
  };
  window.addEventListener('resize', onResize);
  window.visualViewport?.addEventListener('resize', onResize);
  window.addEventListener('om-kb', onResize);
  return {
    bar, ribbon, save, markDirty, status, showName, refreshRibbon: () => reshow(),
    isDirty: () => dirty, setDirty: (d) => { dirty = d; },
    exportFile: async (blob, filename) => {
      const r = await sheet(filename, [{ icon: 'download', label: 'Save to phone', value: 'save' }, { icon: 'share-2', label: 'Share', value: 'share' }]);
      if (r === 'save') { const s = await saveToDevice(blob, filename); toast(`Saved to ${s.where}/${s.name}`); }
      else if (r === 'share') await shareFile(blob, filename);
    },
    destroy() { clearTimeout(autosaveTimer); window.removeEventListener('resize', onResize); window.visualViewport?.removeEventListener('resize', onResize); window.removeEventListener('om-kb', onResize); },
  };
}

/** Ribbon button helper. Prevents focus loss from editors (mousedown preventDefault). */
export function tb(parent, { icon: ic, label, title, on, onClick, html, cls = '' }) {
  const b = h(`<button class="tbtn ${on ? 'on' : ''} ${cls}" title="${esc(title || label || '')}">${html || ''}${ic ? icon(ic) : ''}${label ? `<span>${esc(label)}</span>` : ''}</button>`);
  b.addEventListener('mousedown', e => e.preventDefault());
  b.addEventListener('pointerdown', e => { if (e.pointerType === 'mouse') e.preventDefault(); });
  b.onclick = onClick;
  parent.appendChild(b);
  return b;
}
export function sep(parent) { parent.appendChild(h('<div class="sep"></div>')); }
export function sel(parent, options, value, onChange, width) {
  const s = h(`<select ${width ? `style="width:${width}px"` : ''}>${options.map(o => { const [v, l] = Array.isArray(o) ? o : [o, o]; return `<option value="${esc(v)}" ${String(v) === String(value) ? 'selected' : ''}>${esc(l)}</option>`; }).join('')}</select>`);
  s.onchange = () => onChange(s.value);
  parent.appendChild(s);
  return s;
}
