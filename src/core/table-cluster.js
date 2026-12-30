// Turns the words read from a photo of a table into rows and columns.
// words: [{ t, x, y, w, h }] in pixels. Returns an array of rows, each an array of cell texts (same length).

const median = (a) => { if (!a.length) return 0; const s = a.slice().sort((x, y) => x - y); return s[s.length >> 1]; };

export function wordsToTable(words) {
  const ws = words.filter(w => w.t && w.t.trim() && w.h > 0);
  if (!ws.length) return [];
  const H = median(ws.map(w => w.h)) || 10;
  // 1. rows: words whose middles are at about the same height
  const byY = ws.slice().sort((a, b) => (a.y + a.h / 2) - (b.y + b.h / 2));
  const rows = [];
  for (const w of byY) {
    const yc = w.y + w.h / 2, last = rows[rows.length - 1];
    if (last && Math.abs(yc - last.yc) <= H * 0.55) { last.ws.push(w); last.yc = last.ws.reduce((s, v) => s + v.y + v.h / 2, 0) / last.ws.length; }
    else rows.push({ yc, ws: [w] });
  }
  // 2. cells inside a row: a gap wider than about one letter height starts a new cell
  const gap = H * 0.95;
  const cellRows = rows.map(r => {
    const s = r.ws.slice().sort((a, b) => a.x - b.x), cells = [];
    for (const w of s) {
      const c = cells[cells.length - 1];
      if (c && w.x - c.x1 <= gap) { c.t += ' ' + w.t; c.x1 = Math.max(c.x1, w.x + w.w); }
      else cells.push({ t: w.t, x0: w.x, x1: w.x + w.w });
    }
    return cells;
  });
  // 3. columns: the most common number of cells per row (2 or more) sets them; their middles are averaged
  const counts = new Map(); for (const r of cellRows) if (r.length >= 2) counts.set(r.length, (counts.get(r.length) || 0) + 1);
  let K = 1, best = 0; for (const [k, n] of counts) if (n > best || (n === best && k > K)) { K = k; best = n; }
  if (K === 1) return cellRows.map(r => [r.map(c => c.t).join(' ')]);
  const ref = cellRows.filter(r => r.length === K);
  const left = Array.from({ length: K }, (_, i) => median(ref.map(r => r[i].x0)));
  const right = Array.from({ length: K }, (_, i) => median(ref.map(r => r[i].x1)));
  const colOf = (c) => { // the column whose span overlaps most, else the nearest one
    let bi = 0, bv = -Infinity;
    for (let i = 0; i < K; i++) { const ov = Math.min(c.x1, right[i]) - Math.max(c.x0, left[i]); const v = ov > 0 ? ov : -Math.min(Math.abs(c.x0 - left[i]), Math.abs(c.x1 - right[i])) - 1e-3; if (v > bv) { bv = v; bi = i; } }
    return bi;
  };
  return cellRows.map(r => {
    const out = Array(K).fill('');
    for (const c of r) { const i = colOf(c); out[i] = out[i] ? out[i] + ' ' + c.t : c.t; }
    return out;
  });
}
