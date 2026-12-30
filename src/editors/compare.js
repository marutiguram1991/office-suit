// Compare two versions of a document: which paragraphs and words were added or removed.
// Works on plain text blocks; the result is HTML with <ins class="tc"> / <del class="tc">, the same marks
// Track changes uses, so every difference can be accepted or rejected one by one.

/** Longest common subsequence of two arrays (by key), as pairs of indexes. */
function lcs(a, b, eq = (x, y) => x === y) {
  // the same start and end are matched straight away; only the middle needs the table
  let pre = 0; while (pre < a.length && pre < b.length && eq(a[pre], b[pre])) pre++;
  let suf = 0; while (suf < a.length - pre && suf < b.length - pre && eq(a[a.length - 1 - suf], b[b.length - 1 - suf])) suf++;
  const head = Array.from({ length: pre }, (_, k) => [k, k]), tail = Array.from({ length: suf }, (_, k) => [a.length - suf + k, b.length - suf + k]);
  const A = a.slice(pre, a.length - suf), B = b.slice(pre, b.length - suf);
  const mid = lcsCore(A, B, eq); if (!mid) return null;
  return [...head, ...mid.map(([i, j]) => [i + pre, j + pre]), ...tail];
}
function lcsCore(a, b, eq) {
  const n = a.length, m = b.length;
  if (!n || !m) return [];
  if (n * m > 1.2e7) return null; // too big to compare item by item
  const W = m + 1, t = n < 65535 && m < 65535 ? new Uint16Array((n + 1) * W) : new Uint32Array((n + 1) * W);
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) t[i * W + j] = eq(a[i], b[j]) ? t[(i + 1) * W + j + 1] + 1 : Math.max(t[(i + 1) * W + j], t[i * W + j + 1]);
  const out = []; let i = 0, j = 0;
  while (i < n && j < m) { if (eq(a[i], b[j])) { out.push([i, j]); i++; j++; } else if (t[(i + 1) * W + j] >= t[i * W + j + 1]) i++; else j++; }
  return out;
}

/** [{ op: '=', '+', '-', items }] between two lists. */
export function diffLists(a, b, eq) {
  const pairs = lcs(a, b, eq);
  if (!pairs) return [{ op: '-', items: a }, { op: '+', items: b }];
  const out = []; let i = 0, j = 0;
  const push = (op, items) => { if (!items.length) return; const last = out[out.length - 1]; if (last && last.op === op) last.items.push(...items); else out.push({ op, items: items.slice() }); };
  for (const [pi, pj] of [...pairs, [a.length, b.length]]) {
    push('-', a.slice(i, pi)); push('+', b.slice(j, pj));
    if (pi < a.length) push('=', [b[pj]]);
    i = pi + 1; j = pj + 1;
  }
  return out;
}

const esc = (s) => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const words = (s) => s.split(/(\s+)/).filter(x => x !== '');
const norm = (s) => s.replace(/\s+/g, ' ').trim();

/** Similarity of two paragraphs (share of words in common), 0…1. */
function similar(a, b) {
  const A = norm(a).toLowerCase().split(' '), B = norm(b).toLowerCase().split(' ');
  if (!A[0] && !B[0]) return 1;
  const set = new Map(); for (const w of A) set.set(w, (set.get(w) || 0) + 1);
  let same = 0; for (const w of B) { const k = set.get(w); if (k) { same++; set.set(w, k - 1); } }
  return (2 * same) / (A.length + B.length);
}

function markWords(oldT, newT, tag, mark) {
  const d = diffLists(words(oldT), words(newT));
  return d.map(p => {
    const t = esc(p.items.join(''));
    return p.op === '=' ? t : p.op === '+' ? mark('ins', t) : mark('del', t);
  }).join('');
}

/**
 * blocks: [{ tag: 'p'|'h1'…, text }] of the older and the newer version.
 * Returns { html, added, removed, changed } — counts of paragraphs.
 */
export function compareBlocks(older, newer, { author = 'Compare', date = new Date().toISOString() } = {}) {
  const mark = (k, inner) => inner.trim() ? `<${k} class="tc" data-au="${esc(author)}" data-dt="${date}">${inner}</${k}>` : inner;
  const d = diffLists(older, newer, (x, y) => norm(x.text) === norm(y.text));
  let html = '', added = 0, removed = 0, changed = 0;
  const block = (b, inner) => { const tag = /^(h[1-6]|p|li|blockquote|pre)$/.test(b.tag) ? b.tag : 'p'; return `<${tag}>${inner || '<br>'}</${tag}>`; };
  for (let k = 0; k < d.length; k++) {
    const p = d[k];
    if (p.op === '=') { for (const b of p.items) html += block(b, esc(b.text)); continue; }
    if (p.op === '-' && d[k + 1]?.op === '+') { // a run of removed paragraphs followed by added ones: pair up the ones that look alike
      const rem = p.items, add = d[k + 1].items; k++;
      let i = 0, j = 0;
      while (i < rem.length || j < add.length) {
        if (i < rem.length && j < add.length && similar(rem[i].text, add[j].text) >= 0.4) { html += block(add[j], markWords(rem[i].text, add[j].text, add[j].tag, mark)); changed++; i++; j++; }
        else if (i < rem.length && (j >= add.length || rem.length - i >= add.length - j)) { if (rem[i].text) { html += block(rem[i], mark('del', esc(rem[i].text))); removed++; } i++; }
        else { html += block(add[j], mark('ins', esc(add[j].text))); if (add[j].text) added++; j++; }
      }
      continue;
    }
    for (const b of p.items) {
      if (!b.text) { if (p.op === '+') html += block(b, ''); continue; } // an empty line removed: nothing to show
      html += block(b, mark(p.op === '+' ? 'ins' : 'del', esc(b.text))); if (p.op === '+') added++; else removed++;
    }
  }
  return { html: html || '<p><br></p>', added, removed, changed };
}

/** Text blocks of a document's HTML (headings, paragraphs, list items; a table row becomes one line). */
export function blocksOf(root) {
  const out = [];
  const walk = (el) => {
    for (const n of el.children) {
      const t = n.tagName.toLowerCase();
      if (/^(h[1-6]|p|li|blockquote|pre)$/.test(t)) { out.push({ tag: t, text: n.textContent.replace(/\u00a0/g, ' ').trim() }); continue; }
      if (t === 'tr') { out.push({ tag: 'p', text: [...n.cells].map(c => c.textContent.trim()).join(' | ') }); continue; }
      if (n.children.length) walk(n); else if (n.textContent.trim()) out.push({ tag: 'p', text: n.textContent.trim() });
    }
  };
  walk(root);
  return out.filter((b, i) => b.text || (out[i - 1] && out[i - 1].text)); // no runs of empty lines
}
