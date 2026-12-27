// Shows the app in another language. The screens are written in English; whatever text appears in them is looked up in
// a dictionary (src/lang) just before it is painted. Text without a translation stays English. What people write
// themselves (documents, cells, slides, file names) is never touched.
const LANGS = { mr: () => import('../lang/mr.js') };
const OWN = '.doc-page,.stage,.name,.nm,.fx-bar,.sheet-tabs,.grid-wrap,.textLayer,.inv-doc,.toc,[contenteditable],textarea,script,style,svg,.no-tr';
const ATTRS = ['placeholder', 'title', 'aria-label'];

let exact = null, rules = [], seen = new Map(), eye = null;

function compile(dict) {
  exact = new Map(); rules = []; seen = new Map();
  for (const [en, to] of Object.entries(dict)) {
    if (!en.includes('{}')) { exact.set(en, to); continue; }
    const re = new RegExp('^' + en.split('{}').map(s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('([^]*?)') + '$');
    rules.push([re, to, en.length]);
  }
  rules.sort((a, b) => b[2] - a[2]); // the most specific one first
}

/** English → the chosen language, or the same text when there is no translation. */
export function t(text, deep = 0) {
  if (!exact || !/[A-Za-z]{2}/.test(text) || /[\u0900-\u097f]/.test(text)) return text;
  const [, lead, core, tail] = /^(\s*)([^]*?)(\s*)$/.exec(text), key = core.replace(/\s+/g, ' ');
  let out = exact.get(key) ?? seen.get(key);
  if (out === undefined && key.length < 600) {
    for (const [re, to] of rules) {
      const m = re.exec(key); if (!m) continue;
      let i = 0; out = to.replace(/\{(\d?)\}/g, (_, n) => { const v = m[n || ++i] || ''; return deep < 2 ? t(v, deep + 1) : v; }); break;
    }
    if (seen.size > 3000) seen.clear();
    seen.set(key, out ?? null);
  }
  if (out == null) { window.__omUntranslated?.(key); return text; }
  return lead + out + tail;
}

function attrs(el) {
  for (const a of ATTRS) { const v = el.getAttribute(a); if (v) { const n = t(v); if (n !== v) el.setAttribute(a, n); } }
}
function walk(node) {
  if (node.nodeType === 3) {
    const n = t(node.data);
    if (n !== node.data) { const p = node.parentNode; if (p?.nodeName === 'OPTION' && !p.hasAttribute('value')) p.setAttribute('value', p.text); node.data = n; }
    return;
  }
  if (node.nodeType !== 1) return;
  attrs(node); // a tooltip is ours, also on something that holds the person's own text
  if (node.matches(OWN)) return;
  for (let c = node.firstChild; c; c = c.nextSibling) walk(c);
}
const ours = (node) => { const el = node.nodeType === 1 ? node : node.parentElement; return !!el?.isConnected && !el.closest(OWN); };

export async function setLanguage(lang) {
  eye?.disconnect(); eye = null; exact = null;
  document.documentElement.lang = lang || 'en';
  if (!LANGS[lang]) return;
  compile((await LANGS[lang]()).default);
  eye = new MutationObserver((list) => {
    for (const m of list) {
      if (!ours(m.target)) continue;
      if (m.type === 'childList') m.addedNodes.forEach(n => { if (n.isConnected) walk(n); });
      else if (m.type === 'attributes') attrs(m.target); else walk(m.target);
    }
    eye.takeRecords(); // our own changes
  });
  eye.observe(document.body, { childList: true, subtree: true, characterData: true, attributes: true, attributeFilter: ATTRS });
  walk(document.body);
}
