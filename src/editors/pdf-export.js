// Render HTML/canvases to PDF (jsPDF + html2canvas).
import { jsPDF } from 'jspdf';
import html2canvas from 'html2canvas';

const PX2PT = 0.75;

function whiteRow(ctx, y, w) {
  const d = ctx.getImageData(0, y, w, 1).data;
  for (let i = 0; i < d.length; i += 16) if (d[i] < 235 || d[i + 1] < 235 || d[i + 2] < 235) return false;
  return true;
}

/** HTML document → multi-page PDF. width/height/margin in CSS px (96 dpi). */
export async function elementToPdf(html, { width = 794, height = 1123, margin = 96, css = '' } = {}) {
  const scale = 2;
  const contentW = width - margin * 2, contentH = height - margin * 2;
  const pdf = new jsPDF({ unit: 'pt', format: [width * PX2PT, height * PX2PT], orientation: width > height ? 'landscape' : 'portrait', compress: true });
  const chunks = html.split(/<hr[^>]*class="pagebreak"[^>]*>/i);
  let first = true;
  for (const chunk of chunks) {
    const host = document.createElement('div');
    host.className = 'doc-page';
    host.style.cssText = `position:fixed;left:-10000px;top:0;width:${contentW}px;padding:0;margin:0;min-height:0;box-shadow:none;transform:none;background:#fff`;
    host.innerHTML = chunk;
    document.body.appendChild(host);
    await Promise.all([...host.querySelectorAll('img')].map(i => i.complete ? 0 : new Promise(r => { i.onload = i.onerror = r; })));
    const canvas = await html2canvas(host, { scale, backgroundColor: '#ffffff', useCORS: true, logging: false, windowWidth: contentW });
    host.remove();
    const g = canvas.getContext('2d', { willReadFrequently: true });
    const pageHpx = Math.floor(contentH * scale);
    let y = 0;
    while (y < canvas.height - 2) {
      let end = Math.min(canvas.height, y + pageHpx);
      if (end < canvas.height) { // nudge the cut up to a blank row so lines are not sliced
        for (let k = 0; k < 80 * scale; k++) if (whiteRow(g, end - k, canvas.width)) { end -= k; break; }
      }
      const slice = document.createElement('canvas'); slice.width = canvas.width; slice.height = end - y;
      slice.getContext('2d').drawImage(canvas, 0, y, canvas.width, end - y, 0, 0, canvas.width, end - y);
      if (!first) pdf.addPage([width * PX2PT, height * PX2PT], width > height ? 'landscape' : 'portrait');
      first = false;
      pdf.addImage(slice.toDataURL('image/jpeg', 0.92), 'JPEG', margin * PX2PT, margin * PX2PT, contentW * PX2PT, (slice.height / scale) * PX2PT, undefined, 'FAST');
      y = end;
    }
    if (canvas.height <= 2 && first) { first = false; }
  }
  return pdf.output('blob');
}

/** Array of canvases (e.g. slides) → one page each. */
export function canvasesToPdf(canvases, wPx, hPx) {
  const pdf = new jsPDF({ unit: 'pt', format: [wPx * PX2PT, hPx * PX2PT], orientation: wPx > hPx ? 'landscape' : 'portrait', compress: true });
  canvases.forEach((c, i) => {
    if (i) pdf.addPage([wPx * PX2PT, hPx * PX2PT], wPx > hPx ? 'landscape' : 'portrait');
    pdf.addImage(c.toDataURL('image/jpeg', 0.92), 'JPEG', 0, 0, wPx * PX2PT, hPx * PX2PT, undefined, 'FAST');
  });
  return pdf.output('blob');
}

export { html2canvas };
