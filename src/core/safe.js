// Everything that comes out of a file is untrusted: clean it before it reaches innerHTML.
import DOMPurify from 'dompurify';

const CFG = {
  USE_PROFILES: { html: true, svg: true },
  FORBID_TAGS: ['style', 'form', 'input', 'button', 'textarea', 'select', 'option', 'dialog', 'audio', 'video', 'source', 'template'],
  FORBID_ATTR: ['action', 'formaction', 'popover', 'popovertarget'],
  ADD_ATTR: ['contenteditable', 'target'],
};
/** HTML from a document, the clipboard or a file's metadata → HTML that cannot run code. */
export const cleanHtml = (html) => DOMPurify.sanitize(String(html ?? ''), CFG);

/** A colour, font name or keyword that will be placed inside an attribute or a style. */
export const cssVal = (v) => String(v ?? '').replace(/[^\p{L}\p{M}\p{N}\s,.#()%_-]/gu, '');

const DATA_IMG = /^data:image\/[\w.+-]+;base64,[A-Za-z0-9+/=\s]*$/;
export const dataImg = (v) => (DATA_IMG.test(String(v ?? '')) ? v : '');

/** Clean one slide element (its own keys only; chart labels are escaped where they are drawn). */
export function cleanSlideEl(el) {
  for (const k of Object.keys(el)) {
    if (typeof el[k] !== 'string') continue;
    if (k === 'html') el[k] = cleanHtml(el[k]);
    else if (k === 'src') el[k] = dataImg(el[k]);
    else if (k !== 'ph') el[k] = cssVal(el[k]); // ph (placeholder text) is escaped on use
  }
  return el;
}

/** Runs a spreadsheet parse and undoes prototype pollution by a crafted file (CVE-2023-30533 in SheetJS 0.18). */
export function guardedParse(fn) {
  const P = Object.prototype, before = new Set(Reflect.ownKeys(P));
  let bad = false, out;
  try { out = fn(); } finally {
    for (const k of Reflect.ownKeys(P)) if (!before.has(k)) { delete P[k]; bad = true; }
  }
  if (bad) throw new Error('This spreadsheet is damaged or unsafe');
  return out;
}
