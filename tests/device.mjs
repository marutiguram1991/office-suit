// Runs the built web app in Chromium with a pretend Android phone behind it: files live in a plain object,
// { '/storage/emulated/0/Download/a.xlsx': Buffer }, that the app reads and writes through the native bridge.
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url), here = path.dirname(fileURLToPath(import.meta.url));
const { chromium } = require('playwright');
const dist = process.env.OM_DIST || path.join(here, '../dist');
const bridge = fs.readFileSync(path.join(here, '../node_modules/@capacitor/android/capacitor/src/main/assets/native-bridge.js'), 'utf8');
const MIME = { '.js': 'text/javascript', '.mjs': 'text/javascript', '.css': 'text/css', '.html': 'text/html', '.png': 'image/png', '.woff2': 'font/woff2', '.wasm': 'application/wasm' };
export const DIR = '/storage/emulated/0/Download/';
export const fixture = (name) => fs.readFileSync(path.join(here, 'fixtures', name));

let browser;
export const start = async () => { browser ||= await chromium.launch(process.env.CHROME ? { executablePath: process.env.CHROME } : {}).catch(() => chromium.launch({ channel: 'chrome' })); };
export const stop = async () => { await browser?.close(); browser = null; };

const calls = {
  DeviceFiles: {
    status: () => ({ granted: true }),
    scan: (disk) => ({ files: Object.keys(disk).map(k => ({ path: k, name: k.split('/').pop(), size: disk[k].length, mtime: Date.now(), folder: '/Download' })) }),
  },
  Filesystem: {
    stat: (disk, p) => { if (!disk[p]) throw new Error('nofile'); return { size: disk[p].length }; },
    writeFile: (disk, p, o) => { disk[p] = Buffer.from(o.data, 'base64'); return { uri: p }; },
    readFile: (disk, p) => ({ data: disk[p].toString('base64') }),
    readdir: () => ({ files: [] }),
  },
  App: { getInfo: () => ({ version: '2.12.1', build: '30' }) },
};
const PLUGINS = { DeviceFiles: ['status', 'scan', 'requestAccess'], Filesystem: ['stat', 'writeFile', 'readFile', 'readdir', 'rmdir', 'getUri', 'mkdir'], App: ['getInfo', 'getLaunchUrl', 'exitApp'], FileInfo: ['getName', 'takeShared'], StatusBar: ['setStyle', 'setBackgroundColor', 'setOverlaysWebView'], Share: ['share'] };

/** A phone with the app open. Returns the Playwright page plus helpers. */
export async function phone(disk = {}, settings = {}) {
  const context = await browser.newContext({ viewport: { width: 393, height: 851 }, hasTouch: true, isMobile: true });
  const page = await context.newPage(), errors = [], downloads = [];
  page.on('pageerror', e => errors.push(e.message));
  page.on('console', m => { if (/xlsx patch|docx patch|pptx patch/.test(m.text())) errors.push(m.text()); });
  await page.exposeFunction('__native', (s) => {
    const d = JSON.parse(s), o = d.options || {};
    try { return JSON.stringify({ ok: true, data: calls[d.pluginId]?.[d.methodName]?.(disk, (o.path || '').replace('file://', ''), o) || {} }); } catch (e) { return JSON.stringify({ error: String(e.message) }); }
  });
  const headers = Object.entries(PLUGINS).map(([name, m]) => ({ name, methods: [...m.map(x => ({ name: x, rtype: 'promise' })), { name: 'addListener', rtype: 'callback' }, { name: 'removeListener', rtype: 'none' }] }));
  if (Object.keys(settings).length) await page.addInitScript(([k, v]) => localStorage.setItem(k, JSON.stringify(v)), ['om_settings_v1', settings]);
  await page.addInitScript(`window.androidBridge={postMessage(s){const d=JSON.parse(s);if(!d.callbackId||d.methodName==='addListener')return;window.__native(s).then(r=>{r=JSON.parse(r);window.Capacitor.fromNative({callbackId:d.callbackId,pluginId:d.pluginId,methodName:d.methodName,success:!!r.ok,data:r.data,error:r.ok?undefined:{message:r.error}})})}};window.WEBVIEW_SERVER_URL='https://localhost';${bridge};window.Capacitor.PluginHeaders=${JSON.stringify(headers)};`);
  await page.route('**/*', (r) => {
    const u = new URL(r.request().url()), ocr = /\/ocr\/(\w+\.gz)$/.exec(u.pathname);
    if (ocr && u.hostname !== 'localhost') { downloads.push(ocr[1]); return r.fulfill({ body: fs.readFileSync(path.join(here, '../ocr', ocr[1])), headers: { 'access-control-allow-origin': '*' } }); }
    if (u.hostname !== 'localhost') return r.abort();
    const p = decodeURIComponent(u.pathname);
    if (p.startsWith('/_capacitor_file_')) { const f = disk[p.slice(17)]; return f ? r.fulfill({ body: f }) : r.fulfill({ status: 404 }); }
    const f = path.join(dist, p === '/' ? 'index.html' : p);
    return fs.existsSync(f) ? r.fulfill({ body: fs.readFileSync(f), contentType: MIME[path.extname(f)] || 'application/octet-stream' }) : r.fulfill({ status: 404 });
  });
  await page.goto('https://localhost/'); await page.waitForSelector('.fab'); await page.waitForTimeout(2600);
  const wait = (ms) => page.waitForTimeout(ms);
  return {
    page, errors, disk, wait, downloads, close: () => context.close(),
    async open(name) {
      await page.evaluate(() => window.__om.renderShell());
      await page.getByText('On phone', { exact: true }).first().click(); await wait(500);
      await page.locator('.file-row', { hasText: name }).first().click(); await page.waitForSelector('.editor'); await wait(1500);
    },
    async openRecent() { await page.getByText('Recent', { exact: true }).first().click(); await wait(400); await page.locator('.file-row').first().click(); await page.waitForSelector('.editor'); await wait(1500); },
    /** Rename the document: the smallest edit every editor has. */
    async rename(n) { await page.click('.editor-bar .title'); await wait(400); await page.locator('.dialog input').fill(n); await page.keyboard.press('Enter'); await wait(400); },
    async save() { await page.click('[data-a=save]'); await page.waitForFunction(() => /^(Saved|Synced|Auto)/.test(document.querySelector('.editor-bar .st')?.textContent || '') || document.querySelector('.dialog'), null, { timeout: 20000 }); await wait(300); },
    button: (t) => page.locator('.dialog-actions button', { hasText: t }).click({ timeout: 4000 }),
    async back() { await page.click('[data-a=back]'); await wait(1200); },
    dialog: () => page.locator('.dialog .dbody').innerText({ timeout: 500 }).catch(() => ''),
    status: () => page.evaluate(() => document.querySelector('.editor-bar .st')?.textContent),
    /** Tap a tool in the bottom dock. */
    async tool(tab, title) {
      const t = page.locator('.ribbon-tabs button', { hasText: new RegExp(`^${tab}$`) }); if (!(await t.getAttribute('class'))?.includes('on')) await t.click(); await wait(250);
      await page.locator(`.ribbon [title="${title}"]`).first().evaluate(b => b.click(), null, { timeout: 4000 }); await wait(350); // the bar scrolls sideways, so no real tap
    },
  };
}
