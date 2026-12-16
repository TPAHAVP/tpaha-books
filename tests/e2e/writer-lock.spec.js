// One writer per browser, decided by an exclusive lock and never by an unanswered timer
// (independent follow-up review of 2026-12-15).
//
// The reviewer's reproduction: the first tab is the writer but its main thread is busy for 2.5 s while a second
// tab opens the same year. The old guard waited 400 ms for an answer, heard none, and let the second tab write
// too. Typing there erased the first tab's pending-save marker; after a lock the first tab found row #14 in the
// workbook, an "Unsaved changes" form, and a Save that added the same deposit again as #15.
//
// TEST MODE (localhost): mock sign-in and in-memory sample workbooks. Each tab has its own sample workbook; what
// the tabs share is the browser's localStorage (the recovery records) and the browser's lock manager.
import { test, expect } from '@playwright/test';
import { signIn, chooseYear, ledgerShown, openLedger, expectSignInOnly } from './helpers.js';

const NO_ACK = { ack: false };
const DESC = '#entry-form [name=description]';
const fillEntry = async (page, { description = 'Primary save', amount = '12.34' } = {}) => {
  await page.fill('#entry-form [name=date]', '2026-09-06');
  await page.selectOption('#entry-form [name=type]', 'Deposit');
  await page.selectOption('#entry-form [name=category]', 'Membership');
  await page.fill('#entry-form [name=amount]', amount);
  await page.fill(DESC, description);
};
const draft = page => page.evaluate(() => JSON.parse(localStorage.getItem(Object.keys(localStorage).find(k => k.startsWith('tpaha:draft:'))) || 'null'));
const idsNamed = (page, text) => page.evaluate(t => window.__tpahaMocks[2026].table('LOG_Table').rows.filter(r => r[6] === t).map(r => r[0]), text);
const secondary = page => page.evaluate(() => window.__tpahaSecondaryTab());
const holdAppend = page => page.evaluate(() => { window.__tpahaMocks[2026].beforeRespond = e => (e.url.includes('LOG_Table/rows/add') ? new Promise(r => { window.__release = r; }) : null); });
const releaseAppend = page => page.evaluate(() => { window.__tpahaMocks[2026].beforeRespond = null; window.__release(); });
/** The page's main thread does nothing else for `ms`: no message is received, no timer runs. */
const keepBusy = (page, ms) => page.evaluate(n => { const end = performance.now() + n; while (performance.now() < end) { /* busy */ } }, ms);
/** A browser whose BroadcastChannel delivers nothing (messages are accepted and dropped). */
const DEAF_CHANNEL = () => { window.BroadcastChannel = class { constructor() { this.onmessage = null; } postMessage() {} close() {} addEventListener() {} removeEventListener() {} }; };
/** A browser without the Web Locks interface. */
const NO_LOCKS = () => { try { Object.defineProperty(Navigator.prototype, 'locks', { get() { return undefined; }, configurable: true }); } catch { /* ignore */ } };
/** Signed in and waiting at the year list, without choosing a year. */
async function atPicker(page) {
  await page.goto('/ledger.html');
  await signIn(page);
}
async function expectReadOnly(page) {
  await ledgerShown(page);
  expect(await secondary(page)).toBe(true);
  await expect(page.locator(DESC)).toBeDisabled();
  await expect(page.locator('#btn-submit')).toBeDisabled();
}
async function expectWriter(page) {
  await ledgerShown(page);
  expect(await secondary(page)).toBe(false);
  await expect(page.locator(DESC)).toBeEnabled();
}

test('reviewer reproduction: a second tab that opens while the writer\'s tab is busy stays read-only, the marker survives, and one row (#14) is the result', async ({ page, context }) => {
  await openLedger(page, NO_ACK);                                 // A is the writer
  const b = await context.newPage();
  await atPicker(b);
  const lag = keepBusy(page, 2500);                               // A cannot answer anything for 2.5 s
  await chooseYear(b);
  await expectReadOnly(b);                                        // decided while A is still busy
  await lag;
  await page.bringToFront();
  await page.waitForTimeout(700);                                 // as in the reproduction: let late messages arrive
  await expectWriter(page);
  await expectReadOnly(b);

  await fillEntry(page);
  await holdAppend(page);
  await page.click('#btn-submit');
  await page.waitForFunction(() => typeof window.__release === 'function');
  const marker = (await draft(page)).pending.marker;
  expect(marker).toBeTruthy();
  // Ordinary form input in the second tab, exactly as the reproduction does it, if the form lets it.
  if (await b.isEditable(DESC)) await fillEntry(b);
  expect((await draft(page)).pending?.marker, 'the pending marker is still in the record').toBe(marker);

  await page.evaluate(() => window.__tpahaLock('left'));
  await expectSignInOnly(page);
  await releaseAppend(page);
  await expect.poll(() => idsNamed(page, 'Primary save')).toEqual([14]);
  await b.close();
  await signIn(page);
  await chooseYear(page);
  await expectWriter(page);
  await expect(page.locator('#save-state')).toContainText(/in the workbook as #14/);
  await page.click('#btn-submit');                                // Finish saving
  await expect(page.locator('#save-state')).toHaveAttribute('data-state', 'saved');
  expect(await idsNamed(page, 'Primary save'), 'one deposit, one row').toEqual([14]);
});

test('two tabs opening the same year at the same moment: exactly one becomes the writer', async ({ page, context }) => {
  const b = await context.newPage();
  await Promise.all([atPicker(page), atPicker(b)]);
  await Promise.all([chooseYear(page), chooseYear(b)]);
  await Promise.all([ledgerShown(page), ledgerShown(b)]);
  const flags = [await secondary(page), await secondary(b)];
  expect(flags.filter(x => x === false), 'exactly one writer').toHaveLength(1);
  expect(flags.filter(x => x === true), 'exactly one read-only view').toHaveLength(1);
  const [writer, reader] = flags[0] ? [b, page] : [page, b];
  await expect(writer.locator(DESC)).toBeEnabled();
  await expect(reader.locator(DESC)).toBeDisabled();
});

test('a browser that delivers no cross-tab messages still allows only one writer', async ({ page, context }) => {
  await context.addInitScript(DEAF_CHANNEL);
  await openLedger(page, NO_ACK);
  const b = await context.newPage();
  await atPicker(b);
  await chooseYear(b);
  await expectReadOnly(b);
  await expectWriter(page);
  await fillEntry(page, { description: 'kept by the writer' });
  await expect.poll(async () => ((await draft(page)) || {}).entry?.description).toBe('kept by the writer');
  await expect(b.locator('#pilot-banner')).toContainText(/read-only/);
});

test('without Web Locks the page cannot guarantee one writer: it is read-only and says why', async ({ page }) => {
  await page.addInitScript(NO_LOCKS);
  await openLedger(page, NO_ACK);
  await expectReadOnly(page);
  await expect(page.locator('#pilot-banner')).toContainText(/cannot make sure that only one tab writes/i);
  await expect(page.locator('#pilot-banner')).toContainText(/up-to-date/i);
  await expect(page.locator('#pilot-banner')).not.toContainText(/already open in another tab/);
  expect(await draft(page), 'nothing is stored for recovery from a read-only page').toBeNull();
});

test('ownership follows the open year: a locked tab gives it up, the other tab takes it by opening the year again, and the first tab is then read-only', async ({ page, context }) => {
  await openLedger(page, NO_ACK);
  const b = await context.newPage();
  await atPicker(b);
  await chooseYear(b);
  await expectReadOnly(b);
  await page.evaluate(() => window.__tpahaLock('idle'));          // A locks: its year is closed
  await expectSignInOnly(page);
  expect(await secondary(b), 'no automatic takeover').toBe(true);
  await b.click('#btn-change-year');
  await chooseYear(b);
  await expectWriter(b);                                          // manual takeover, as documented
  await signIn(page);
  await chooseYear(page);
  await expectReadOnly(page);                                     // A came back second
  await b.close();
  await page.click('#btn-change-year');
  await chooseYear(page);
  await expectWriter(page);                                       // and can take over again once B is gone
});

test('a save still on its way keeps the writer\'s place: another tab cannot take over until the answer has arrived', async ({ page, context }) => {
  await openLedger(page, NO_ACK);
  await fillEntry(page);
  await holdAppend(page);
  await page.click('#btn-submit');
  await page.waitForFunction(() => typeof window.__release === 'function');
  await page.evaluate(() => window.__tpahaLock('left'));          // locked with the request in flight
  await expectSignInOnly(page);
  const b = await context.newPage();
  await atPicker(b);
  await chooseYear(b);
  await expectReadOnly(b);                                        // A's write has not been answered yet
  const before = JSON.stringify(await draft(page));
  if (await b.isEditable(DESC)) await fillEntry(b, { description: 'from B' });
  expect(JSON.stringify(await draft(page)), 'the pending record is untouched').toBe(before);
  await releaseAppend(page);
  await expect.poll(() => idsNamed(page, 'Primary save')).toEqual([14]);
  await b.click('#btn-change-year');
  await chooseYear(b);
  await expectWriter(b);                                          // now the place is free
});

test('the same tab is never locked out by its own unfinished save: it signs in again as the writer, checks by reading, and one row results', async ({ page }) => {
  await openLedger(page, NO_ACK);
  await fillEntry(page);
  await holdAppend(page);
  await page.click('#btn-submit');
  await page.waitForFunction(() => typeof window.__release === 'function');
  await page.evaluate(() => window.__tpahaLock('left'));
  await expectSignInOnly(page);
  await signIn(page);                                             // the answer never arrived: signing in loads the page afresh
  await chooseYear(page);
  await expectWriter(page);
  // In this sample the held request never reached the workbook, and the page found that out by reading.
  await expect(page.locator('#save-state')).toContainText(/not in the workbook yet/);
  expect(await idsNamed(page, 'Primary save')).toEqual([]);
  await page.click('#btn-submit');
  await expect(page.locator('#save-state')).toHaveAttribute('data-state', 'saved');
  expect(await idsNamed(page, 'Primary save')).toEqual([14]);
});

test('two identical deposits entered on purpose still give two rows', async ({ page }) => {
  await openLedger(page, NO_ACK);
  for (const n of [14, 15]) {
    await fillEntry(page, { description: 'Same on purpose' });
    await page.click('#btn-submit');
    await expect(page.locator('#save-state')).toContainText(`#${n}`);
  }
  expect(await idsNamed(page, 'Same on purpose')).toEqual([14, 15]);
});

test('Diagnostics and the Treasurer share the one writer\'s place, whichever opened first, even when the first is busy', async ({ page, context }) => {
  await page.goto('/diagnostics.html');
  await expect.poll(() => page.evaluate(() => window.__tpahaDiagReady && window.__tpahaDiagReady())).toBe(true);
  expect(await page.evaluate(() => window.__tpahaDiagSecondary())).toBe(false);
  const b = await context.newPage();
  await atPicker(b);
  const lag = keepBusy(page, 1500);
  await chooseYear(b);
  await expectReadOnly(b);
  await lag;
});
