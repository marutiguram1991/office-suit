// PDFs made by the app must hold real text, in every script, and not only a picture of it.
import { describe, test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import fs from 'node:fs';
import { start, stop, phone, fixture, DIR } from './device.mjs';

const require = createRequire(import.meta.url);
before(start); after(stop);

/** The text of each page, and the box of every word in points from the top left. */
async function read(bytes) {
  const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const doc = await getDocument({ data: new Uint8Array(bytes), verbosity: 0 }).promise, pages = [];
  for (let i = 1; i <= doc.numPages; i++) {
    const p = await doc.getPage(i), H = p.getViewport({ scale: 1 }).height, { items } = await p.getTextContent();
    pages.push({ text: items.map(t => t.str).join(' ').replace(/\s+/g, ' ').trim(), items: items.filter(t => t.str.trim()).map(t => ({ t: t.str.trim(), x: t.transform[4], y: H - t.transform[5], w: t.width })) });
  }
  return pages;
}
async function toPdf(name, label = 'Export as PDF') {
  const p = await phone({ [DIR + name]: fixture(name) }); await p.open(name.split('.')[0]);
  await p.page.click('[data-a=more]'); await p.wait(400);
  await p.page.locator('.sheet-item', { hasText: label }).click(); await p.wait(500);
  if (label !== 'Export as PDF') await p.page.locator('.dialog-actions button').last().click();
  await p.page.locator('.sheet-item', { hasText: 'Save to phone' }).click({ timeout: 40000 }); await p.wait(1500);
  const f = Object.keys(p.disk).find(k => k.endsWith('.pdf')); assert.ok(f, 'a PDF was saved'); assert.deepEqual(p.errors, []);
  await p.close(); if (process.env.OM_OUT) fs.writeFileSync(`${process.env.OM_OUT}/${name}.pdf`, p.disk[f]);
  return read(p.disk[f]);
}

/** Run "Photo to text" on a picture; pick is called with the page when the language form shows. */
async function photo(p, out, files) {
  await p.page.evaluate(() => window.__om.renderShell()); await p.page.locator('.nav button, .bottom-nav button, nav button').filter({ hasText: 'Apps' }).first().click(); await p.wait(500);
  const chooser = p.page.waitForEvent('filechooser'); await p.page.locator('.tool[data-id=ocr]').last().click(); await (await chooser).setFiles(files);
  await p.page.locator('.actions .btn.primary').click(); await p.wait(500);
  await p.page.locator('.dialog select[data-k=lang]').selectOption('mar+eng'); await p.page.locator('.dialog select[data-k=out]').selectOption(out);
  await p.button('Read text'); await p.wait(500);
}
const scan = { name: 'notice.jpg', mimeType: 'image/jpeg', buffer: fixture('scan.jpg') };

describe('PDF', { concurrency: 4 }, () => {
test('from Word', async () => {
  const [p] = await toPdf('rich.docx');
  for (const s of ['Annual report Big red मराठी', 'Plain para with bold and tail.', 'c21 c22', 'MYHEADER', 'MYFOOTER', 'MYNOTE']) assert.ok(p.text.includes(s), s);
  const at = (t) => p.items.find(i => i.t.startsWith(t)); assert.ok(at('MYHEADER').y < 60 && at('Annual').y > 100 && at('Annual').y < 140 && Math.abs(at('Annual').x - 90) < 8, 'the words lie where the picture shows them');
});
test('from Excel', async () => { const [p] = await toPdf('rich.xlsx', 'Print / Save as PDF'); assert.ok(p.text.includes('वस्तू 8 8 $80.00 640 Yes Sum 2030'), p.text); });
test('from PowerPoint', async () => { const p = await toPdf('rich.pptx'); assert.equal(p.length, 3); assert.equal(p[0].text, 'Yearly plan First point in red दुसरा मुद्दा G1'); });
test('photo to text', { timeout: 120000 }, async () => {
  const p = await phone({}); await photo(p, 'word', scan);
  await p.button('Download'); await p.page.waitForSelector('.editor .doc-page', { timeout: 60000 }); await p.wait(500);
  const t = await p.page.locator('.doc-page').innerText(); for (const x of ['ग्रामपंचायत कार्यालय', 'पाणी पुरवठा उद्या बंद राहील', 'Invoice number 4821 dated 15 August 2026']) assert.ok(t.includes(x), t);
  assert.deepEqual(p.downloads, ['core.gz', 'mar.gz', 'eng.gz']);
  await photo(p, 'pdf', scan); await p.page.locator('.result-card').waitFor({ timeout: 60000 });
  assert.equal(p.downloads.length, 3, 'downloaded once');
  await p.page.locator('.result-card button', { hasText: 'Save to phone' }).click(); await p.wait(1000);
  const f = Object.keys(p.disk).find(k => k.endsWith('.pdf')); if (process.env.OM_OUT) fs.writeFileSync(process.env.OM_OUT + '/scan.pdf', p.disk[f]);
  const [page] = await read(p.disk[f]); assert.ok(page.text.includes('कृपया पाणी साठवून ठेवावे.'), page.text);
  assert.deepEqual(p.errors, []); await p.close();
});
});
