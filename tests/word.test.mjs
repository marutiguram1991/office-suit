// Editing a Word file made elsewhere must keep everything the app has no screen for.
import { describe, test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { start, stop, phone, fixture, DIR } from './device.mjs';

const FILE = DIR + 'rich.docx';
before(start); after(stop);

/** Open the fixture, run the edits, save, and hand back the parts of the saved file. */
async function edit(edits, name = 'out') {
  const p = await phone({ [FILE]: fixture('rich.docx') });
  await p.open('rich');
  /** Select `text` (or put the caret after it) as a finger would. */
  const pick = (text, caret) => p.page.evaluate(([t, c]) => {
    const w = document.createTreeWalker(document.querySelector('.doc-page'), NodeFilter.SHOW_TEXT); let n; while ((n = w.nextNode()) && !n.data.includes(t));
    const r = document.createRange(), i = n.data.indexOf(t); r.setStart(n, c ? i + t.length : i); r.setEnd(n, i + t.length);
    document.querySelector('.doc-page').focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  }, [text, caret]);
  await edits({ ...p, pick, type: (t) => p.page.keyboard.insertText(t), key: (k) => p.page.keyboard.press(k) });
  await p.save();
  assert.equal(await p.dialog(), '', 'no question about lost parts'); assert.deepEqual(p.errors, []);
  assert.equal(Object.keys(p.disk).length, 1, 'saved in place');
  if (process.env.OM_OUT) fs.writeFileSync(`${process.env.OM_OUT}/${name}.docx`, p.disk[FILE]);
  const zip = await JSZip.loadAsync(p.disk[FILE]), old = await JSZip.loadAsync(fixture('rich.docx'));
  for (const n of Object.keys(old.files)) assert.ok(zip.file(n) || old.files[n].dir, n + ' is still there');
  await p.close();
  const doc = await zip.file('word/document.xml').async('string'), was = await old.file('word/document.xml').async('string');
  const paras = [...doc.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map(m => m[0]);
  return { zip, doc, was, read: (n) => zip.file(n).async('string'), para: (t) => paras.find(x => x.replace(/<[^>]+>/g, '').includes(t)) || assert.fail(`paragraph "${t}"`) };
}
const count = (s, re) => (s.match(re) || []).length;

describe('Word', { concurrency: 4 }, () => {
test('typing in one paragraph leaves the rest as it was', async () => {
  const f = await edit(async (p) => { await p.pick('Plain para', true); await p.type(' नवीन'); }, 'type');
  assert.match(f.para('Plain para'), /Plain para नवीन with/); assert.match(f.para('Plain para'), /<w:b\/>/);
  for (const re of [/<w:sectPr/g, /<w:headerReference/g, /<w:drawing>/g, /<w:tbl>/g, /<w:fldChar /g, /<w:footnoteReference/g, /<w:numPr>/g, /<w:commentR/g, /w:orient="landscape"/g, /<w:gridSpan/g, /<w:p[ >]/g]) assert.equal(count(f.doc, re), count(f.was, re), String(re));
  assert.match(f.para('Big red'), /FF0000/); assert.match(f.para('Big red'), /Georgia/); assert.match(f.para('Big red'), /w:val="56"/);
  assert.match(await f.read('word/comments.xml'), /MYCOMMENT/); assert.match(f.doc, /w:author="Asha"/);
});

test('formatting, headings, lists and alignment', async () => {
  const f = await edit(async (p) => {
    await p.pick('Second section'); await p.tool('Home', 'Bold');
    await p.pick('Noted'); await p.page.locator('.ribbon select').nth(2).selectOption('H2'); await p.wait(200);
    await p.pick('Dated'); await p.tool('Home', 'Bullets');
    await p.pick('Third', true); await p.key('Enter'); await p.type('Fourth');
  }, 'format');
  assert.match(f.para('Second section'), /<w:b\/>/); assert.match(f.para('Noted'), /pStyle w:val="Heading2"/); assert.match(f.para('Noted'), /footnoteReference/);
  assert.match(f.para('Dated'), /<w:numPr>/); assert.equal(count(f.para('Dated'), /fldChar /g), 3);
  assert.match(f.para('Fourth'), /pStyle w:val="ListNumber"/);
});

test('comments: add one, delete one', async () => {
  const f = await edit(async (p) => {
    await p.page.evaluate(() => { document.querySelectorAll('.doc-page span.om-comment').forEach(c => c.replaceWith(...c.childNodes)); });
    await p.pick('Big red'); await p.page.locator('.ribbon-tabs button', { hasText: /^Review$/ }).click(); await p.wait(250);
    await p.page.locator('.ribbon button', { hasText: /^Comment$/ }).evaluate(b => b.click()); await p.wait(400); await p.page.locator('.dialog input').fill('नवी टीप'); await p.key('Enter'); await p.wait(300);
  }, 'comment');
  const c = await f.read('word/comments.xml'); assert.match(c, /नवी टीप/); assert.doesNotMatch(c, /MYCOMMENT/);
  assert.equal(count(f.doc, /<w:commentReference/g), 1); assert.match(f.para('Big red'), /commentRangeStart/); assert.match(f.para('Big red'), /w:sz w:val="56"/, 'size kept');
});

test('tables: change a cell, add a row and a column', async () => {
  const f = await edit(async (p) => {
    await p.pick('c11'); await p.type('नवा');
    await p.page.evaluate(() => { const t = document.querySelector('.doc-page table'), r = t.rows[1].cloneNode(true); [...r.cells].forEach(c => { c.innerHTML = '<br>'; }); r.cells[0].textContent = 'extra'; t.rows[1].after(r); [...t.rows].forEach(x => { x.insertCell(-1).textContent = 'z'; }); });
  }, 'table');
  assert.equal(count(f.doc, /<w:tr[ >]/g), 4); assert.equal(count(f.doc, /<w:gridCol /g), 4); assert.match(f.doc, /LightGrid-Accent1/); assert.match(f.doc, /gridSpan w:val="2"/);
  assert.ok(f.para('नवा') && f.para('extra'));
});

test('deleting whole paragraphs keeps section breaks and pairs of marks', async () => {
  const f = await edit(async (p) => { await p.page.evaluate(() => { [...document.querySelectorAll('.doc-page [data-p]')].filter(x => /End of section|Dated|Plain/.test(x.textContent) || !x.textContent).forEach(x => x.remove()); }); }, 'delete');
  assert.equal(count(f.doc, /<w:sectPr/g), 2); assert.equal(count(f.doc, /fldChar /g), 0); assert.equal(count(f.doc, /<w:comment/g), 0);
});

test('page setup and header text', async () => {
  const f = await edit(async (p) => {
    await p.page.locator('.ribbon-tabs button', { hasText: /^Insert$/ }).click(); await p.wait(250); await p.page.locator('.ribbon button', { hasText: 'Header/Footer' }).evaluate(b => b.click()); await p.wait(400);
    await p.page.locator('.dialog input').first().fill('नवे शीर्षक {page}'); await p.page.locator('.dialog-actions button', { hasText: 'Apply' }).click(); await p.wait(300);
  }, 'header');
  const names = Object.keys(f.zip.files).filter(n => /word\/header\d*\.xml/.test(n)), h = (await Promise.all(names.map(f.read))).join('');
  assert.match(h, /नवे शीर्षक/); assert.match(h, /PAGE/); assert.doesNotMatch(h, /MYHEADER/); assert.match(h, /<w:drawing>/, 'the logo stays');
});

test('an old .doc opens with its looks and is saved as a new .docx', async () => {
  const old = fixture('rich.doc'), p = await phone({ [DIR + 'rich.doc']: old }); await p.open('rich');
  const has = (sel, t) => p.page.locator('.doc-page ' + sel, { hasText: t }).count();
  assert.equal(await has('h1', 'Annual report'), 1); assert.equal(await has('span[style*="28pt"]', 'मराठी'), 1); assert.equal(await has('b', 'bold'), 1);
  assert.equal(await has('ol > li', ''), 3); assert.equal(await has('ul > li', 'Dot'), 1); assert.equal(await has('td[colspan="2"]', 'c21'), 1);
  assert.equal(await has('ins', 'added'), 1); assert.equal(await has('.footnotes p', 'MYNOTE'), 1); assert.equal(await p.page.locator('.doc-page img').count(), 1);
  await p.rename('mine'); await p.save(); assert.deepEqual(p.errors, []);
  assert.ok(old.equals(p.disk[DIR + 'rich.doc']), 'the .doc is not touched');
  const made = Object.keys(p.disk).find(k => k.endsWith('.docx')); assert.equal(made, DIR + 'rich.docx');
  await p.close();
});
test('files that cannot be opened say why', async () => {
  const bad = Buffer.from(fixture('rich.doc')), at = bad.indexOf(Buffer.from([0xec, 0xa5])); bad[at + 11] |= 1; // marked as encrypted
  for (const [name, bytes, why] of [['locked.doc', bad, 'password'], ['letter.doc', Buffer.from('{\\rtf1 hello}'), 'RTF']]) {
    const p = await phone({ [DIR + name]: bytes }); await p.page.getByText('On phone', { exact: true }).first().click(); await p.wait(500);
    await p.page.locator('.file-row', { hasText: name.split('.')[0] }).first().click(); await p.page.locator('.toast', { hasText: why }).waitFor({ timeout: 8000 }); await p.close();
  }
});
});
