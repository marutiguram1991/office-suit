// Text that can be searched, selected and copied, laid invisibly over pages that are pictures.
// The picture already shows the letters, so no real font is needed: one empty glyph and a table back to Unicode
// serve every script, Marathi included (the way scanners make searchable PDFs).
import { PDFDocument, PDFName, PDFHexString } from 'pdf-lib';

const EMPTY_FONT = 'AAEAAAAKAIAAAwAgT1MvMkUAQ7AAAAEoAAAAYGNtYXAADABzAAABkAAAADRnbHlmAAAAAAAAAcwAAAABaGVhZC3DxIIAAACsAAAANmhoZWEDIgEuAAAA5AAAACRobXR4AfQAAAAAAYgAAAAGbG9jYQAAAAAAAAHEAAAABm1heHAAAwACAAABCAAAACBuYW1lvJeYOgAAAdAAAAB+cG9zdAADAAAAAAJQAAAAIAABAAAAAQAAPJFYzF8PPPUAAwPoAAAAAOdWwdEAAAAA51bB0QAAAAAAAAAAAAAAAwACAAAAAAAAAAEAAAMg/zgAAAH0AAAAAAAAAAEAAAAAAAAAAAAAAAAAAAABAAEAAAACAAAAAAAAAAAAAgAAAAAAAAAAAAAAAAAAAAAAAwH0AZAABQAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABAAAAAAAAAAAAAAAAPz8/PwAAACAAIAMg/zgAAAMgAMgAAAAAAAAAAAAAAAAAAAAgAAAB9AAAAAAAAAAAAAIAAAADAAAAFAADAAEAAAAUAAQAIAAAAAQABAABAAAAIP//AAAAIP///+EAAQAAAAAAAAAAAAAAAAAAAAAAAAAGAE4AAQAAAAAAAQAJAAAAAQAAAAAAAgAHAAkAAQAAAAAABgAJAAAAAwABBAkAAQASABAAAwABBAkAAgAOACIAAwABBAkABgASABBUZXh0TGF5ZXJSZWd1bGFyAFQAZQB4AHQATABhAHkAZQByAFIAZQBnAHUAbABhAHIAAAADAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA';
const UNICODE = `/CIDInit /ProcSet findresource begin
12 dict begin
begincmap
/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def
/CMapName /Adobe-Identity-UCS def
/CMapType 2 def
1 begincodespacerange
<0000> <FFFF>
endcodespacerange
1 beginbfrange
<0000> <FFFF> <0000>
endbfrange
endcmap
CMapName currentdict /CMap defineresource pop
end
end`;

/** The words inside an element that is laid out in the page, with boxes in CSS px from its top left corner. */
export function wordsIn(root) {
  const o = root.getBoundingClientRect(), out = [], range = document.createRange();
  const walk = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  for (let n; (n = walk.nextNode());) {
    if (!n.data.trim() || /^(SCRIPT|STYLE)$/.test(n.parentNode.nodeName) || getComputedStyle(n.parentElement).visibility === 'hidden') continue;
    for (const m of n.data.matchAll(/\S+/g)) {
      range.setStart(n, m.index); range.setEnd(n, m.index + m[0].length);
      const r = range.getBoundingClientRect();
      if (r.width > 0.5 && r.height > 0.5) out.push({ t: m[0], x: r.left - o.left, y: r.top - o.top, w: r.width, h: r.height });
    }
  }
  return out;
}

const hex = (s) => { let o = ''; for (let i = 0; i < s.length; i++) o += s.charCodeAt(i).toString(16).padStart(4, '0'); return o; };
const n2 = (v) => +v.toFixed(2);

/**
 * Lay words over the pages of a PDF. pages[i] = [{ t, x, y, w, h }] in points from the top left corner of page i.
 * Returns the new file as a Blob.
 */
export async function addText(pdf, pages) {
  const doc = await PDFDocument.load(pdf instanceof Blob ? await pdf.arrayBuffer() : pdf), ctx = doc.context;
  const file = ctx.register(ctx.flateStream(Uint8Array.from(atob(EMPTY_FONT), c => c.charCodeAt(0)), { Length1: atob(EMPTY_FONT).length }));
  const map = new Uint8Array(131072); for (let i = 1; i < map.length; i += 2) map[i] = 1; // every letter uses the empty glyph
  const descriptor = ctx.register(ctx.obj({ Type: 'FontDescriptor', FontName: 'TextLayer', Flags: 4, FontBBox: [0, -200, 500, 800], ItalicAngle: 0, Ascent: 800, Descent: -200, CapHeight: 800, StemV: 80, FontFile2: file }));
  const letters = ctx.register(ctx.obj({ Type: 'Font', Subtype: 'CIDFontType2', BaseFont: 'TextLayer', CIDSystemInfo: { Registry: PDFHexString.of('41646f6265'), Ordering: PDFHexString.of('4964656e74697479'), Supplement: 0 }, FontDescriptor: descriptor, DW: 500, CIDToGIDMap: ctx.register(ctx.flateStream(map)) }));
  const font = ctx.register(ctx.obj({ Type: 'Font', Subtype: 'Type0', BaseFont: 'TextLayer', Encoding: 'Identity-H', DescendantFonts: [letters], ToUnicode: ctx.register(ctx.flateStream(UNICODE)) }));
  doc.getPages().forEach((page, i) => {
    const words = pages[i]; if (!words?.length) return;
    const H = page.getHeight(), ops = ['q BT 3 Tr'];
    words.forEach((w, k) => {
      const next = words[k + 1], size = Math.max(1, w.h * 0.8);
      // a space only where the next word really stands apart (bold in the middle of a word splits it in two)
      const apart = !next || Math.abs(next.y - w.y) > w.h / 2 || next.x - (w.x + w.w) > w.h * 0.08 || next.x < w.x;
      ops.push(`/OmText ${n2(size)} Tf ${n2(Math.max(1, w.w / (w.t.length * 0.5 * size) * 100))} Tz 1 0 0 1 ${n2(w.x)} ${n2(H - w.y - w.h * 0.8)} Tm <${hex(w.t + (apart ? ' ' : ''))}> Tj`);
    });
    ops.push('ET Q');
    page.node.setFontDictionary(PDFName.of('OmText'), font);
    page.node.addContentStream(ctx.register(ctx.flateStream(ops.join('\n'))));
  });
  return new Blob([await doc.save()], { type: 'application/pdf' });
}
