// Render HTML/canvases to PDF (jsPDF + html2canvas).
import { jsPDF } from 'jspdf';
import html2canvas from 'html2canvas';
import { addText, wordsIn } from '../core/pdf-text.js';

const PX2PT = 0.75;

function whiteRow(ctx, y, w, bg = [255, 255, 255]) {
  const d = ctx.getImageData(0, y, w, 1).data;
  for (let i = 0; i < d.length; i += 16) if (Math.abs(d[i] - bg[0]) > 20 || Math.abs(d[i + 1] - bg[1]) > 20 || Math.abs(d[i + 2] - bg[2]) > 20) return false;
  return true;
}
const rgbOf = (c) => { const m = /^#?([0-9a-f]{6})$/i.exec(c || ''); if (!m) return [255, 255, 255]; const n = parseInt(m[1], 16); return [n >> 16, (n >> 8) & 255, n & 255]; };

/** HTML document → multi-page PDF. width/height/margin in CSS px (96 dpi). */
export async function elementToPdf(html, { width = 794, height = 1123, margin = 96, css = '', header = '', footer = '', pageNum = '', watermark = '', bg = '', columns = 1 } = {}) {
  const bgc = bg && /^#[0-9a-f]{6}$/i.test(bg) ? bg : '#ffffff', bgRgb = rgbOf(bgc);
  const scale = 2;
  const contentW = width - margin * 2, contentH = height - margin * 2;
  const pdf = new jsPDF({ unit: 'pt', format: [width * PX2PT, height * PX2PT], orientation: width > height ? 'landscape' : 'portrait', compress: true });
  const chunks = html.split(/<hr[^>]*class="pagebreak"[^>]*>/i);
  let first = true; const text = []; // per page: the words on it, in points
  for (const chunk of chunks) {
    const host = document.createElement('div');
    host.className = 'doc-page' + (/ data-p=/.test(html) ? ' om-src' : '');
    host.style.cssText = `position:fixed;left:-10000px;top:0;width:${contentW}px;padding:0;margin:0;min-height:0;box-shadow:none;transform:none;background:${bgc}${columns > 1 ? `;column-count:${columns};column-gap:32px` : ''}`;
    host.innerHTML = chunk;
    document.body.appendChild(host);
    await Promise.all([...host.querySelectorAll('img')].map(i => i.complete ? 0 : new Promise(r => { i.onload = i.onerror = r; })));
    const words = wordsIn(host);
    const canvas = await html2canvas(host, { scale, backgroundColor: bgc, useCORS: true, logging: false, windowWidth: contentW });
    host.remove();
    const g = canvas.getContext('2d', { willReadFrequently: true });
    const pageHpx = Math.floor(contentH * scale);
    let y = 0;
    while (y < canvas.height - 2) {
      let end = Math.min(canvas.height, y + pageHpx);
      if (end < canvas.height) { // nudge the cut up to a blank row so lines are not sliced
        for (let k = 0; k < 80 * scale; k++) if (whiteRow(g, end - k, canvas.width, bgRgb)) { end -= k; break; }
      }
      const slice = document.createElement('canvas'); slice.width = canvas.width; slice.height = end - y;
      slice.getContext('2d').drawImage(canvas, 0, y, canvas.width, end - y, 0, 0, canvas.width, end - y);
      if (!first) pdf.addPage([width * PX2PT, height * PX2PT], width > height ? 'landscape' : 'portrait');
      first = false;
      if (bgc !== '#ffffff') { pdf.setFillColor(...bgRgb); pdf.rect(0, 0, width * PX2PT, height * PX2PT, 'F'); }
      pdf.addImage(slice.toDataURL('image/jpeg', 0.92), 'JPEG', margin * PX2PT, margin * PX2PT, contentW * PX2PT, (slice.height / scale) * PX2PT, undefined, 'FAST');
      text.push(words.filter(w => { const mid = (w.y + w.h / 2) * scale; return mid >= y && mid < end; }).map(w => ({ t: w.t, x: (w.x + margin) * PX2PT, y: (w.y - y / scale + margin) * PX2PT, w: w.w * PX2PT, h: w.h * PX2PT })));
      y = end;
    }
    if (canvas.height <= 2 && first) { first = false; }
  }
  const n = pdf.getNumberOfPages();
  if (header || footer || pageNum || watermark) {
    // text drawn by jsPDF uses a Latin font; Devanagari etc. are rendered to images instead
    const textImg = (t, px, color) => { const c = document.createElement('canvas'); const g2 = c.getContext('2d'); const f = `${px * 3}px Calibri, Arial, "Noto Sans Devanagari", sans-serif`; g2.font = f; c.width = Math.ceil(g2.measureText(t).width) + 4; c.height = Math.ceil(px * 3 * 1.4); g2.font = f; g2.fillStyle = color; g2.textBaseline = 'middle'; g2.fillText(t, 2, c.height / 2); return c; };
    const put = (i, t, y, align, px = 10, color = '#595959') => {
      if (!t) return; const c = textImg(t, px, color); const w = c.width / 3 * PX2PT, hh = c.height / 3 * PX2PT;
      const x = align === 'right' ? (width - margin) * PX2PT - w : align === 'left' ? margin * PX2PT : (width * PX2PT - w) / 2;
      pdf.addImage(c.toDataURL('image/png'), 'PNG', x, y - hh / 2, w, hh, undefined, 'FAST');
      (text[i - 1] ||= []).push({ t, x, y: y - hh / 2, w, h: hh });
    };
    for (let i = 1; i <= n; i++) {
      pdf.setPage(i);
      const sub = (t) => String(t || '').replace(/\{page\}/g, i).replace(/\{pages\}/g, n);
      if (watermark) {
        const c = textImg(watermark, 64, 'rgba(0,0,0,0.12)'); const w = c.width / 3, hh = c.height / 3;
        const r = document.createElement('canvas'); const d = Math.ceil(Math.hypot(w, hh)) * 3; r.width = r.height = d; const rg = r.getContext('2d'); rg.translate(d / 2, d / 2); rg.rotate(-Math.PI / 5); rg.drawImage(c, -c.width / 2, -c.height / 2);
        const s = Math.min(1, (width * 0.9) / (d / 3)); const dw = d / 3 * s * PX2PT;
        pdf.addImage(r.toDataURL('image/png'), 'PNG', (width * PX2PT - dw) / 2, (height * PX2PT - dw) / 2, dw, dw, undefined, 'FAST');
      }
      put(i, sub(header), margin / 2 * PX2PT, 'center');
      put(i, sub(footer), (height - margin / 2) * PX2PT - (pageNum ? 8 : 0), 'center');
      if (pageNum) put(i, pageNum === 'xofy' ? `Page ${i} of ${n}` : String(i), (height - margin / 2) * PX2PT + (footer ? 6 : 0), pageNum === 'right' ? 'right' : pageNum === 'left' ? 'left' : 'center');
    }
  }
  return withText(pdf, text);
}
/** The finished file, with its words on top; without them if that fails. */
async function withText(pdf, text) {
  const blob = pdf.output('blob');
  try { return await addText(blob, text); } catch (e) { console.warn('pdf text', e); return blob; }
}

/** Array of canvases (e.g. slides) → one page each. canvas.words: what wordsIn() found on it. */
export function canvasesToPdf(canvases, wPx, hPx) {
  const pdf = new jsPDF({ unit: 'pt', format: [wPx * PX2PT, hPx * PX2PT], orientation: wPx > hPx ? 'landscape' : 'portrait', compress: true });
  canvases.forEach((c, i) => {
    if (i) pdf.addPage([wPx * PX2PT, hPx * PX2PT], wPx > hPx ? 'landscape' : 'portrait');
    pdf.addImage(c.toDataURL('image/jpeg', 0.92), 'JPEG', 0, 0, wPx * PX2PT, hPx * PX2PT, undefined, 'FAST');
  });
  return withText(pdf, canvases.map(c => (c.words || []).map(w => ({ t: w.t, x: w.x * PX2PT, y: w.y * PX2PT, w: w.w * PX2PT, h: w.h * PX2PT }))));
}

export { html2canvas, wordsIn };
