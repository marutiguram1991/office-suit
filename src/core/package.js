// A Word / PowerPoint / Excel file: a zip of XML parts tied together by relationships.
// Parts are parsed when asked for and written back when the package is saved; the others stay byte for byte.
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export const kids = (el, tag) => (el ? Array.from(el.children).filter(e => e.localName === tag) : []);
export const kid = (el, tag) => (el ? Array.from(el.children).find(e => e.localName === tag) || null : null);
export const deep = (el, tag) => Array.from(el.getElementsByTagNameNS('*', tag));
export const isOn = (v) => v === '1' || v === 'true';
export function parseXml(x) {
  const d = new DOMParser().parseFromString(x, 'application/xml');
  if (d.getElementsByTagName('parsererror').length) throw new Error('Damaged XML part');
  return d;
}
/** "a/b/c.xml" + "../d.xml" → "a/d.xml" */
export function resolvePath(from, target) {
  if (target[0] === '/') return target.slice(1);
  const out = from.split('/').slice(0, -1);
  for (const p of target.split('/')) { if (p === '..') out.pop(); else if (p !== '.') out.push(p); }
  return out.join('/');
}
export const relsPath = (p) => p.replace(/([^/]*)$/, '_rels/$1.rels');
/** A new element with the namespace and prefix of `like`. */
export const make = (like, tag, attrs = {}) => {
  const e = like.ownerDocument.createElementNS(like.namespaceURI, (like.prefix ? like.prefix + ':' : '') + tag);
  for (const k in attrs) if (attrs[k] != null) e.setAttribute(k, attrs[k]);
  return e;
};
export const add = (parent, tag, attrs) => parent.appendChild(make(parent, tag, attrs));
/** Insert in the order the schema asks for. */
export function place(parent, el, order) {
  const i = order.indexOf(el.localName);
  return parent.insertBefore(el, Array.from(parent.children).find(c => order.indexOf(c.localName) > i) || null);
}
export const setAttr = (el, k, v) => (v == null || v === false ? el.removeAttribute(k) : el.setAttribute(k, v));

export async function openPackage(buf) {
  const { default: JSZip } = await import('jszip');
  const zip = await JSZip.loadAsync(buf), docs = new Map();
  const pkg = {
    zip,
    names: () => [...new Set([...Object.keys(zip.files).filter(n => !zip.files[n].dir), ...docs.keys()])],
    has: (p) => docs.has(p) || !!zip.file(p),
    async doc(p) { if (!docs.has(p)) { const f = zip.file(p); docs.set(p, f ? parseXml(await f.async('string')) : null); } return docs.get(p); },
    put(p, xml) { const d = parseXml(xml); docs.set(p, d); return d; },
    text: async (p) => { const f = zip.file(p); return f ? f.async('string') : ''; },
    drop(p) { docs.delete(p); zip.remove(p); },
    /** Relationships of a part: [{ el, id, type, path, ext }] */
    async rels(p) {
      const d = await pkg.doc(relsPath(p));
      return d ? Array.from(d.documentElement.children).map(el => { const ext = el.getAttribute('TargetMode') === 'External', t = el.getAttribute('Target') || ''; return { el, id: el.getAttribute('Id'), type: (el.getAttribute('Type') || '').split('/').pop(), ext, path: ext ? t : resolvePath(p, t) }; }) : [];
    },
    async relate(p, type, target, external) {
      const rp = relsPath(p), d = await pkg.doc(rp) || pkg.put(rp, `<Relationships xmlns="${PKG}"/>`), used = new Set(Array.from(d.documentElement.children).map(e => e.getAttribute('Id')));
      let n = 1; while (used.has('rIdOm' + n)) n++;
      add(d.documentElement, 'Relationship', { Id: 'rIdOm' + n, Type: REL + '/' + type, Target: external ? target : '/' + target, TargetMode: external ? 'External' : null });
      return 'rIdOm' + n;
    },
    async type(path, contentType) {
      const root = (await pkg.doc('[Content_Types].xml')).documentElement, name = '/' + path;
      Array.from(root.children).filter(e => e.getAttribute('PartName') === name).forEach(e => e.remove());
      if (contentType) add(root, 'Override', { PartName: name, ContentType: contentType });
    },
    async defaultType(ext, contentType) {
      const root = (await pkg.doc('[Content_Types].xml')).documentElement;
      if (!Array.from(root.children).some(e => e.localName === 'Default' && e.getAttribute('Extension').toLowerCase() === ext)) root.insertBefore(make(root, 'Default', { Extension: ext, ContentType: contentType }), root.firstChild);
    },
    /** First unused name: free('xl/comments#.xml') */
    free(pattern) { let n = 1; while (pkg.has(pattern.replace('#', n))) n++; return pattern.replace('#', n); },
    bytes(type) {
      const ser = new XMLSerializer();
      for (const [p, d] of docs) if (d) zip.file(p, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ser.serializeToString(d).replace(/^<\?xml[^>]*\?>\s*/, ''));
      return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', ...(type ? { mimeType: type } : {}) });
    },
  };
  return pkg;
}
