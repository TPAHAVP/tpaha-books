// A second tab of the same browser is a READ-ONLY view (independent review of 2026-12-13, section 1).
//
// The reviewer's reproduction: the same account and year in two tabs; the first tab has a save on its way to the
// workbook (its operation marker is in the shared recovery record); typing in the second tab rewrote that record
// without the marker; after a lock the first tab found a row in the workbook, an "Unsaved changes" form, and a
// Save that added the same deposit again.
//
// What is asserted here is the safe outcome: nothing a second tab does (typing, restoring, checking, refreshing)
// changes the writer's recovery records: drafts, unconfirmed additions and corrections, incident records and
// report reminders. The check is made twice over, in the page (its fields are disabled) and at the storage layer
// (events forced past the disabled fields still store nothing).
//
// TEST MODE (localhost): mock sign-in and in-memory sample workbooks. Each tab has its own sample workbook; what
// the tabs share is the browser's localStorage, which is where the recovery records live.
import { test, expect } from '@playwright/test';
import { signIn, chooseYear, ledgerShown, openLedger, writeCount, expectSignInOnly } from './helpers.js';

const NO_ACK = { ack: false };
const fillEntry = async (page, { date = '2026-09-06', description = 'Primary save', amount = '12.34' } = {}) => {
  await page.fill('#entry-form [name=date]', date);
  await page.selectOption('#entry-form [name=type]', 'Deposit');
  await page.selectOption('#entry-form [name=category]', 'Membership');
  await page.fill('#entry-form [name=amount]', amount);
  await page.fill('#entry-form [name=description]', description);
};
const rowsNamed = (page, text) => page.evaluate(t => window.__tpahaMocks[2026].table('LOG_Table').rows.filter(r => r[6] === t).length, text);
const rowsWithId = (page, id) => page.evaluate(n => window.__tpahaMocks[2026].table('LOG_Table').rows.filter(r => r[0] === n), id);
const addsSent = page => page.evaluate(() => window.__tpahaMocks[2026].log.filter(e => /LOG_Table\/rows\/add/.test(e.url)).length);
/** Every recovery record this browser holds, exactly as stored (drafts, incidents, report reminders). */
const recovery = page => page.evaluate(() => {
  const out = {};
  for (let i = 0; i < localStorage.length; i++) {
    const k = localStorage.key(i);
    if (/^tpaha:(draft|incident|reportfmt):/.test(k)) out[k] = localStorage.getItem(k);
  }
  return out;
});
const draftRecord = async page => {
  const all = await recovery(page);
  const key = Object.keys(all).find(k => k.startsWith('tpaha:draft:'));
  return key ? JSON.parse(all[key]) : null;
};
const holdAppend = page => page.evaluate(() => {
  window.__tpahaMocks[2026].beforeRespond = e => (/LOG_Table\/rows\/add/.test(e.url) ? new Promise(r => { window.__release = r; }) : null);
});
const releaseAppend = page => page.evaluate(() => { window.__tpahaMocks[2026].beforeRespond = null; window.__release(); });
/** A second tab of the same browser, same account, same year. */
async function openSecond(context) {
  const second = await context.newPage();
  await second.goto('/ledger.html');
  await signIn(second);
  await chooseYear(second);
  await ledgerShown(second);
  expect(await second.evaluate(() => window.__tpahaSecondaryTab())).toBe(true);
  return second;
}
/**
 * Types into the entry form the way the reviewer did, and also past any disabled state: values are set and the
 * form's own input events are fired from inside the page, so the storage layer is exercised even when the
 * fields refuse the keyboard.
 */
const forceTyping = (page, formSelector, values) => page.evaluate(([sel, vals]) => {
  const form = document.querySelector(sel);
  for (const [name, value] of Object.entries(vals)) {
    const el = form.elements[name];
    el.disabled = false;
    el.value = value;
    el.dispatchEvent(new Event(el.tagName === 'SELECT' ? 'change' : 'input', { bubbles: true }));
    form.dispatchEvent(new Event('input', { bubbles: true }));
  }
}, [formSelector, values]);
const SAME = { date: '2026-09-06', type: 'Deposit', category: 'Membership', amount: '12.34', description: 'Primary save' };

test('reviewer reproduction: typing in a second tab during a pending save leaves the marker alone; after the lock the save is found by reading and exactly one row exists', async ({ page, context }) => {
  await openLedger(page, NO_ACK);
  const second = await openSecond(context);                       // opened BEFORE the save starts

  await fillEntry(page);
  await holdAppend(page);
  await page.click('#btn-submit');
  await page.waitForFunction(() => typeof window.__release === 'function');
  const before = await recovery(page);
  const marker = (await draftRecord(page)).pending.marker;
  expect(marker, 'the pending save is recorded with its operation marker').toBeTruthy();

  // The second tab: the same values, then different text. Neither may reach the writer's record.
  await forceTyping(second, '#entry-form', SAME);
  expect.soft(await recovery(second), 'identical text typed in the second tab').toEqual(before);
  await forceTyping(second, '#entry-form', { description: 'Different text from the second tab', amount: '99.99' });
  expect.soft(await recovery(second), 'different text typed in the second tab').toEqual(before);
  expect.soft(((await draftRecord(page)) || {}).pending?.marker, 'the marker is still in the record').toBe(marker);

  await page.evaluate(() => window.__tpahaLock('left'));          // the writer's page locks with the save in flight
  await expectSignInOnly(page);
  await releaseAppend(page);
  await expect.poll(() => rowsNamed(page, 'Primary save')).toBe(1);   // it reached the workbook
  await second.close();

  await signIn(page);
  await chooseYear(page);
  await ledgerShown(page);
  // The same marker is checked by reading; the page reports what it actually found.
  await expect.soft(page.locator('#save-state')).toContainText(/in the workbook as #14/);
  await expect.soft(page.locator('#save-state')).not.toHaveText('Unsaved changes');
  expect.soft(await writeCount(page), 'the check wrote nothing').toBe(0);
  await page.click('#btn-submit');                                // "Finish saving", or before the fix a second Save
  await expect(page.locator('#save-state')).toHaveAttribute('data-state', 'saved');
  expect(await rowsNamed(page, 'Primary save'), 'exactly one row for one deposit').toBe(1);
  expect(await addsSent(page), 'the entry was not added again after the lock').toBe(0);
});

test('a second tab opened DURING a pending save restores nothing, checks nothing and leaves the record as it is', async ({ page, context }) => {
  await openLedger(page, NO_ACK);
  await fillEntry(page);
  await holdAppend(page);
  await page.click('#btn-submit');
  await page.waitForFunction(() => typeof window.__release === 'function');
  const before = await recovery(page);
  expect((await draftRecord(page)).pending.marker).toBeTruthy();

  const second = await openSecond(context);
  await expect(second.locator('#entry-form [name=description]')).toHaveValue('');      // the writer's text is not copied in
  await expect(second.locator('#save-state')).not.toContainText(/Checking|unconfirmed|in the workbook/);
  await second.click('#btn-refresh');
  await expect(second.locator('.toast').last()).toContainText(/Refreshed/);
  expect(await recovery(second), 'opening and refreshing a second tab').toEqual(before);
  expect(await writeCount(second), 'the second tab wrote nothing to its workbook').toBe(0);

  await releaseAppend(page);
  await expect(page.locator('#save-state')).toHaveAttribute('data-state', 'saved');
  expect(await rowsNamed(page, 'Primary save')).toBe(1);
});

test('the second tab is visibly read-only: its fields and buttons are disabled and it says why', async ({ page, context }) => {
  await openLedger(page, NO_ACK);
  const second = await openSecond(context);
  await expect(second.locator('#pilot-banner')).toContainText(/another tab/);
  await expect(second.locator('#pilot-banner')).toContainText(/read-only/i);
  for (const name of ['date', 'type', 'category', 'amount', 'description', 'chequeNum', 'notes']) await expect(second.locator(`#entry-form [name=${name}]`)).toBeDisabled();
  await expect(second.locator('#btn-submit')).toBeDisabled();
  await expect(second.locator('#txn-table .btn-edit').first()).toBeDisabled();
  await expect(second.locator('#txn-table .btn-delete').first()).toBeDisabled();
  await second.click('[data-tab="settings"]');
  await expect(second.locator('#settings-form [name=priorYearBalance]')).toBeDisabled();
  await expect(second.locator('#btn-save-settings')).toBeDisabled();
  // Reading still works there: the list, the search and the reports.
  await second.click('[data-tab="entry"]');
  await second.fill('#search-form [name=text]', 'membership');
  await expect(second.locator('#txn-table tbody tr[data-id]').first()).toBeVisible();
  await second.click('[data-tab="annual"]');
  await expect(second.locator('#annual-table')).toBeVisible();
  // The writer's tab is unaffected.
  await expect(page.locator('#entry-form [name=description]')).toBeEnabled();
});

test('an unsaved draft in the writer\'s tab is not shown in, changed by or cleared by a second tab, and comes back to the writer', async ({ page, context }) => {
  await openLedger(page, NO_ACK);
  await fillEntry(page, { description: 'Draft that belongs to the first tab' });
  const before = await recovery(page);
  expect((await draftRecord(page)).entry.description).toBe('Draft that belongs to the first tab');

  const second = await openSecond(context);
  await expect(second.locator('#entry-form [name=description]')).toHaveValue('');
  await forceTyping(second, '#entry-form', { ...SAME, description: 'Second tab text' });
  await forceTyping(second, '#entry-form', { description: '', amount: '', category: '', chequeNum: '', notes: '' });   // "clearing" the form
  expect(await recovery(second)).toEqual(before);
  await second.close();

  await page.reload();
  await signIn(page);
  await chooseYear(page);
  await ledgerShown(page);
  await expect(page.locator('#entry-form [name=description]')).toHaveValue('Draft that belongs to the first tab');
});

test('a pending correction survives a second tab: nothing is reconciled there, and the writer finishes it once', async ({ page, context }) => {
  await openLedger(page, NO_ACK);
  await page.click('tr[data-id="2"] .btn-edit');
  await page.click('dialog.confirm .btn-primary');                 // the one-writer confirmation, by hand
  await page.fill('#edit-form [name=description]', 'Correction awaiting confirmation');
  await page.evaluate(() => {
    const mock = window.__tpahaMocks[2026];
    mock.beforeRespond = async e => {
      if (e.method === 'POST' && e.url.includes('LOG_Table/rows/add')) {
        mock.beforeRespond = null;
        mock.failNext({ match: 'LOG_Table/dataBodyRange', networkError: true });   // the read-back fails,
        mock.failNext({ match: 'LOG_Table/dataBodyRange', networkError: true });   // and so does its one retry
      }
    };
  });
  await page.click('#btn-edit-save');
  await expect(page.locator('#edit-state')).toHaveAttribute('data-state', 'failed');
  const before = await recovery(page);
  expect((await draftRecord(page)).correction.marker, 'the unconfirmed correction is recorded').toBeTruthy();

  const second = await openSecond(context);
  await expect(second.locator('#edit-dialog')).toBeHidden();       // not reopened there
  await second.click('#btn-refresh');
  await expect(second.locator('.toast').last()).toContainText(/Refreshed/);
  expect(await recovery(second), 'a second tab does not reconcile or clear the correction').toEqual(before);
  await second.close();

  await page.evaluate(() => window.__tpahaLock('left'));
  await signIn(page);
  await chooseYear(page);
  await ledgerShown(page);
  await expect(page.locator('#edit-dialog')).toBeVisible();
  await expect(page.locator('#edit-state')).toContainText(/removal of the old copy/);
  expect(await writeCount(page), 'the check after the lock only read').toBe(0);
  await page.click('#btn-edit-save');                              // finishes the attempt that landed
  await expect.poll(async () => (await rowsWithId(page, 2)).length).toBe(1);
  expect((await rowsWithId(page, 2))[0][6]).toBe('Correction awaiting confirmation');
});

test('incident records and report reminders are not changed by a second tab, whatever it presses', async ({ page, context }) => {
  await openLedger(page, NO_ACK);
  // The writer's tab holds a report reminder and a paused change (written the way the page itself stores them).
  const keys = await page.evaluate(() => {
    const draftKey = 'tpaha:draft:v3:';
    const scope = `${encodeURIComponent('test')}:${encodeURIComponent('test-user')}:${encodeURIComponent('TEST!TEST')}`;
    const reportKey = `tpaha:reportfmt:v1:${scope}`;
    const incidentKey = `tpaha:incident:v1:${scope}`;
    localStorage.setItem(reportKey, JSON.stringify({ months: [9], message: 'Transaction saved. Excel report formatting still needs updating.', blockedBy: 'formatting', at: '2026-09-06T12:00:00.000Z' }));
    localStorage.setItem(incidentKey, JSON.stringify({ kind: 'unverified-delete', at: '2026-09-06T12:00:00.000Z', by: 'test-user', message: 'A delete could not be verified.', victims: [], duplicates: [], acknowledged: false }));
    return { draftKey, reportKey, incidentKey };
  });
  const before = await recovery(page);
  expect(Object.keys(before)).toEqual(expect.arrayContaining([keys.reportKey, keys.incidentKey]));

  const second = await openSecond(context);
  await second.click('#btn-refresh');
  await expect(second.locator('.toast').last()).toBeVisible();
  for (const selector of ['#halt-banner button', '#report-banner button']) {
    for (const button of await second.locator(selector).all()) { if (await button.isEnabled()) await button.click().catch(() => {}); }
  }
  await second.click('#btn-refresh');
  expect(await recovery(second), 'reminders and incident records after a second tab used every control it shows').toEqual(before);
  expect(await writeCount(second)).toBe(0);
});

test('once the first tab is closed, the other tab becomes the writer by opening the year again, and then saves normally', async ({ page, context }) => {
  await openLedger(page, NO_ACK);
  const second = await openSecond(context);
  await page.close();
  await expect(second.locator('#pilot-banner')).toContainText(/Change year/);   // it says how to take over
  await second.click('#btn-change-year');
  await chooseYear(second);
  await ledgerShown(second);
  expect(await second.evaluate(() => window.__tpahaSecondaryTab())).toBe(false);
  await expect(second.locator('#entry-form [name=description]')).toBeEnabled();
  await fillEntry(second, { description: 'Saved after taking over' });
  expect((await draftRecord(second)).entry.description).toBe('Saved after taking over');   // its drafts are kept again
  await second.click('#btn-submit');
  await expect(second.locator('#save-state')).toHaveAttribute('data-state', 'saved');
  expect(await rowsNamed(second, 'Saved after taking over')).toBe(1);
});

test('two identical transactions can still be entered on purpose: content is never used to merge them', async ({ page }) => {
  await openLedger(page, NO_ACK);
  for (const n of [1, 2]) {
    await fillEntry(page, { description: 'Identical on purpose' });
    await page.click('#btn-submit');
    await expect(page.locator('#save-state')).toHaveAttribute('data-state', 'saved');
    expect(await rowsNamed(page, 'Identical on purpose')).toBe(n);
  }
});
