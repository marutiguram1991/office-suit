// The app in Marathi: its own text changes, the person's text does not.
import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import dict from '../src/lang/mr.js';
import { start, stop, phone, fixture, DIR } from './device.mjs';
before(start); after(stop);

test('every translation keeps the changing parts of its text', () => {
  for (const [en, mr] of Object.entries(dict)) {
    const n = (en.match(/\{\}/g) || []).length, used = mr.match(/\{\d?\}/g) || [];
    assert.ok(used.length <= n, en); assert.ok(used.every(x => x === '{}' || +x[1] <= n), en);
  }
});
test('Marathi reaches every part of the app and leaves documents alone', async () => {
  const p = await phone({ [DIR + 'rich.docx']: fixture('rich.docx') }); const see = (t) => p.page.getByText(t, { exact: true }).first().waitFor({ timeout: 5000 });
  await p.page.locator('nav button').nth(3).click(); await p.wait(400); await p.page.locator('[data-lang=mr]').click(); await see('OfficeMate आणि खासगी फोल्डर PIN ने सुरक्षित करा');
  await p.page.locator('nav button').nth(2).click(); await see('फोटोतून मजकूर');
  const q = p.page.locator('.apps-search input'); await q.fill('वय'); await p.wait(200); assert.equal(await p.page.locator('.tool:visible').count(), 1); await q.fill('merge'); await p.wait(200); assert.ok(await p.page.locator('.tool[data-id=merge]:visible').count(), 'English words still find tools'); await q.fill('');
  await p.page.locator('nav button').nth(0).click(); await p.wait(300); await p.page.locator('[data-ht=phone]').click(); await p.wait(500);
  await p.page.locator('.file-row', { hasText: 'rich' }).first().click(); await p.page.waitForSelector('.editor'); await p.wait(1200);
  await see('टाका'); assert.equal(await p.page.locator('.editor-bar .st').innerText(), 'उघडलं');
  await p.page.evaluate(() => { document.querySelector('.doc-page p').textContent = 'Save'; }); await p.wait(200);
  assert.equal(await p.page.locator('.doc-page p').first().innerText(), 'Save', 'the document is not translated');
  await p.page.click('[data-a=save]'); await p.page.waitForFunction(() => /सेव्ह झालं/.test(document.querySelector('.editor-bar .st').textContent), null, { timeout: 15000 });
  assert.deepEqual(p.errors, []); await p.close();
});
test('sheet names stay as written, AutoSum and Function work in Marathi', async () => {
  const p = await phone({ [DIR + 'rich.xlsx']: fixture('rich.xlsx') }, { lang: 'mr' });
  assert.match(await p.page.locator('.tb-greet').innerText(), /^(सुप्रभात|नमस्कार|शुभ संध्याकाळ|शुभ रात्री)$/, 'the first screen is Marathi from the start');
  await p.page.locator('nav button').nth(0).click(); await p.wait(300); await p.page.locator('[data-ht=phone]').click(); await p.wait(500);
  await p.page.locator('.file-row', { hasText: 'rich' }).first().click(); await p.page.waitForSelector('.sheet-tabs button'); await p.wait(800);
  assert.match(await p.page.locator('.sheet-tabs').innerText(), /Hidden/);
  await p.page.locator('.ribbon-tabs button').nth(2).click(); await p.wait(300);
  await p.page.getByText('आपोआप बेरीज', { exact: true }).first().click(); await p.wait(400);
  assert.match(await p.page.evaluate(() => [...document.querySelectorAll('.editor input, .editor textarea, .editor [contenteditable]')].map(x => x.value ?? x.textContent).join('|')), /=SUM\(/);
  assert.deepEqual(p.errors, []); await p.close();
});
