// Review screenshots of the Treasurer, taken from the locally served site in TEST MODE (simulated sign-in,
// in-memory sample workbooks with made-up figures). Nothing here contacts Microsoft 365 or a real workbook.
//
//   node tools/screenshots.mjs [output folder]
//
// Default output: data/review/screenshots (data/ is git-ignored). Starts the local server if it is not running.
import { chromium, devices } from '@playwright/test';
import { spawn } from 'node:child_process';
import { mkdirSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join, resolve } from 'node:path';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const out = resolve(root, process.argv[2] || 'data/review/screenshots');
const PORT = 8787;
const base = `http://localhost:${PORT}`;
mkdirSync(out, { recursive: true });

const up = async () => { try { return (await fetch(`${base}/manifest.webmanifest`)).ok; } catch { return false; } };
let server = null;
if (!(await up())) {
  server = spawn(process.execPath, [join(root, 'tools/serve.mjs'), String(PORT)], { stdio: 'ignore' });
  for (let i = 0; i < 50 && !(await up()); i++) await new Promise(r => setTimeout(r, 100));
}

const browser = await chromium.launch();
const FAIL_403 = { match: 'createSession', status: 403, code: 'AccessDenied', innerCode: ['accessDenied'], message: 'Access denied' };
const signIn = async page => { await page.click('#btn-signin'); await page.waitForSelector('#year-picker'); };
const openYear = async (page, year) => { await page.click(`#year-picker [data-year="${year}"]`); await page.waitForSelector('#txn-table tbody tr[data-id]'); };

for (const [label, options] of [['desktop', { viewport: { width: 1280, height: 800 } }], ['phone', { ...devices['iPhone 13'] }]]) {
  const shot = async (page, name) => { await page.waitForTimeout(250); await page.screenshot({ path: join(out, `${label}-${name}.png`) }); };

  // The published shape since 2026.12.16: both years open.
  let context = await browser.newContext(options);
  let page = await context.newPage();
  await page.addInitScript(() => { try { sessionStorage.setItem('tpaha:test-writer-ack', '1'); } catch { /* ignore */ } });
  await page.goto(`${base}/ledger.html`);
  await page.waitForSelector('#btn-signin');
  await shot(page, '01-sign-in');
  await signIn(page);
  await shot(page, '02-choose-year');
  await openYear(page, 2026);
  await shot(page, '03-2026-entry');
  for (const [n, tab] of [['04', 'months'], ['05', 'annual'], ['06', 'settings']]) {
    await page.click(`[data-tab="${tab}"]`);
    await page.waitForSelector(`#tab-${tab}:not([hidden])`);
    await shot(page, `${n}-2026-${tab}`);
  }
  await page.evaluate(() => window.scrollTo(0, document.body.scrollHeight));
  await shot(page, '07-2026-settings-kept-on-this-device');
  await page.evaluate(() => window.__tpahaLock('idle'));
  await page.waitForSelector('#signin-notice');
  await page.evaluate(() => window.scrollTo(0, 0));
  await shot(page, '08-locked-after-inactivity');
  await context.close();

  // Access refused on the workbook.
  context = await browser.newContext(options);
  page = await context.newPage();
  await page.addInitScript(f => { try { if (!sessionStorage.getItem('shot-fail')) { sessionStorage.setItem('shot-fail', '1'); sessionStorage.setItem('tpaha:test-fail-first-request', JSON.stringify(f)); } } catch { /* ignore */ } }, FAIL_403);
  await page.goto(`${base}/ledger.html`);
  await signIn(page);
  await page.click('#year-picker [data-year="2026"]');
  await page.waitForSelector('#access-error');
  await shot(page, '09-access-refused');
  await context.close();

  // TEST ONLY: the 2027 sample switched on, to show two years and a second selected year. Not the published state.
  context = await browser.newContext(options);
  page = await context.newPage();
  await page.addInitScript(() => { try { sessionStorage.setItem('tpaha:test-writer-ack', '1'); sessionStorage.setItem('tpaha:test-two-years', '1'); } catch { /* ignore */ } });
  await page.goto(`${base}/ledger.html`);
  await signIn(page);
  await shot(page, '10-TEST-ONLY-two-years-enabled');
  await openYear(page, 2027);
  await shot(page, '11-TEST-ONLY-2027-sample-entry');
  await page.fill('#entry-form [name=description]', 'half typed');
  await page.click('#btn-change-year');
  await page.waitForSelector('dialog.confirm');
  await shot(page, '12-TEST-ONLY-change-year-warning');
  await context.close();

  // A second tab of the same browser is a read-only view.
  context = await browser.newContext(options);
  page = await context.newPage();
  await page.goto(`${base}/ledger.html`);
  await signIn(page);
  await openYear(page, 2026);
  const second = await context.newPage();
  await second.goto(`${base}/ledger.html`);
  await signIn(second);
  await openYear(second, 2026);
  await second.waitForSelector('#entry-form [name=description]:disabled');
  await shot(second, '13-second-tab-read-only');
  await second.close();
  // The lock notice says what was kept and what was not (an entry draft is kept, an unsaved balance is not).
  await page.fill('#entry-form [name=description]', 'half typed');
  await page.click('[data-tab="settings"]');
  await page.fill('#settings-form [name=priorYearBalance]', '1234.56');
  await shot(page, '14-settings-unsaved-balance-warning');
  await page.evaluate(() => window.__tpahaLock('idle'));
  await page.waitForSelector('#signin-notice');
  await page.evaluate(() => window.scrollTo(0, 0));
  await shot(page, '15-lock-notice-what-was-kept');
  await context.close();

  // TEST ONLY: a sample with the shape of the clean 2027 workbook (no rows, blank prior-year balance).
  context = await browser.newContext(options);
  page = await context.newPage();
  await page.addInitScript(() => { try { sessionStorage.setItem('tpaha:test-two-years', '1'); sessionStorage.setItem('tpaha:test-2027-clean', '1'); } catch { /* ignore */ } });
  await page.goto(`${base}/ledger.html`);
  await signIn(page);
  await page.click('#year-picker [data-year="2027"]');
  await page.waitForSelector('#entry-form');
  await page.waitForFunction(() => /0 of 0/.test(document.querySelector('#list-summary')?.textContent || ''));
  await shot(page, '16-TEST-ONLY-clean-2027-empty');
  await page.click('[data-tab="settings"]');
  await page.waitForSelector('#balance-note:not([hidden])');
  await shot(page, '17-TEST-ONLY-clean-2027-balance-not-entered');
  await page.click('[data-tab="months"]');
  await page.waitForSelector('[data-note="opening-blank"]');
  await page.evaluate(() => document.querySelector('[data-note="opening-blank"]').scrollIntoView({ block: 'center' }));
  await shot(page, '18-TEST-ONLY-clean-2027-month-opening-note');
  await context.close();

  // Diagnostics: the search list marks the configured file names and the look-alikes (made-up files).
  context = await browser.newContext(options);
  page = await context.newPage();
  await page.goto(`${base}/diagnostics.html`);
  await page.waitForFunction(() => window.__tpahaDiagReady && window.__tpahaDiagReady());
  await page.evaluate(() => {
    const c = (itemId, name) => ({ driveId: 'TEST', itemId, name, extension: 'xlsx', path: '/Financial Records (sample)', size: 83716, lastModified: '2026-12-14T00:00:00Z', webUrl: '', source: 'mine', sharedBy: '' });
    window.__tpahaDiagExtraCandidates = [c('S27', 'TPAHA_2027 (sample).xlsx'), c('S27T', 'TPAHA_2027 (sample) TEST_v2.xlsx'), c('S27B', 'TPAHA_2027 (sample) (1).xlsx')];
  });
  await page.click('#btn-find');
  await page.waitForSelector('#candidates');
  await page.evaluate(() => document.querySelector('#candidates').scrollIntoView({ block: 'center' }));
  await shot(page, '19-diagnostics-configured-name-column');
  await context.close();
}
await browser.close();
if (server) server.kill();
console.log(`Screenshots written to ${out}`);
