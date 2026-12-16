// Regression tests for sections 2 and 3 of the independent review of 2026-12-13.
//   2. The one-writer confirmation belongs to the current sign-in and the opened workbook, not to the tab.
//   3. The lock screen promises only what the browser really kept, and never that a typed balance comes back.
// TEST MODE (localhost): mock sign-in, in-memory sample workbooks. None of these tests injects the acknowledgment.
import { test, expect } from '@playwright/test';
import { TWO_YEARS, nextSignIn, signIn, chooseYear, ledgerShown, openLedger, writeCount } from './helpers.js';

const NO_ACK = { ack: false };
const writerDialog = page => page.locator('dialog.confirm', { hasText: 'One writer at a time' });
const deleteDialog = page => page.locator('dialog.confirm', { hasText: 'Delete transaction' });
const lockAndReturn = async (page, account) => {
  await page.evaluate(() => window.__tpahaLock('left'));
  await expect(page.locator('#btn-signin')).toBeVisible();
  if (account) await nextSignIn(page, { outcome: 'ok', account });
  await signIn(page);
  if (account === 'b') await expect(page.locator('#picker-account')).toContainText('Second Member');
  await chooseYear(page);
  await ledgerShown(page);
};

// ------------------------------------------------------------------ 2. one-writer confirmation
test('reviewer reproduction: after a lock and a sign-in by another account, the first Delete asks for the one-writer confirmation again', async ({ page }) => {
  await openLedger(page, NO_ACK);
  await page.click('tr[data-id="2"] .btn-delete');
  await expect(writerDialog(page)).toBeVisible();
  await writerDialog(page).locator('.btn-primary').click();        // account A confirms
  await expect(deleteDialog(page)).toBeVisible();
  await deleteDialog(page).getByRole('button', { name: 'Cancel' }).click();   // and cancels the deletion itself

  await lockAndReturn(page, 'b');                                  // account B, same tab
  await page.click('tr[data-id="2"] .btn-delete');
  await expect(writerDialog(page), 'the second member confirms for themself').toBeVisible();
  await expect(deleteDialog(page)).toHaveCount(0);
  await writerDialog(page).getByRole('button', { name: 'Cancel' }).click();
  await expect(deleteDialog(page)).toHaveCount(0);                 // declining stops there
  expect(await writeCount(page)).toBe(0);
});

test('the confirmation is asked once per opened workbook session, not before every action', async ({ page }) => {
  await openLedger(page, NO_ACK);
  await page.click('tr[data-id="2"] .btn-edit');
  await writerDialog(page).locator('.btn-primary').click();
  await expect(page.locator('#edit-dialog')).toBeVisible();
  await page.click('#btn-edit-cancel');
  await page.click('tr[data-id="3"] .btn-edit');                   // a second correction: no question
  await expect(page.locator('#edit-dialog')).toBeVisible();
  await expect(writerDialog(page)).toHaveCount(0);
  await page.click('#btn-edit-cancel');
  await page.click('tr[data-id="3"] .btn-delete');                 // nor before a delete
  await expect(deleteDialog(page)).toBeVisible();
  await expect(writerDialog(page)).toHaveCount(0);
  await deleteDialog(page).getByRole('button', { name: 'Cancel' }).click();
});

test('the confirmation is asked again after a lock (same account), and is not kept in the tab\'s storage', async ({ page }) => {
  await openLedger(page, NO_ACK);
  await page.click('tr[data-id="2"] .btn-edit');
  await writerDialog(page).locator('.btn-primary').click();
  await page.click('#btn-edit-cancel');
  expect(await page.evaluate(() => Object.keys(sessionStorage).filter(k => /writer|acknowledg/i.test(k))), 'nothing about the confirmation is stored').toEqual([]);
  await lockAndReturn(page);
  await page.click('tr[data-id="2"] .btn-edit');
  await expect(writerDialog(page)).toBeVisible();
});

test('the confirmation is asked again when another workbook is opened, and again on coming back', async ({ page }) => {
  await page.addInitScript(TWO_YEARS);
  await openLedger(page, NO_ACK);
  await page.click('tr[data-id="2"] .btn-edit');
  await writerDialog(page).locator('.btn-primary').click();
  await page.click('#btn-edit-cancel');
  await page.click('#btn-change-year');
  await chooseYear(page, 2027);
  await ledgerShown(page, 2027);
  await page.locator('#txn-table .btn-edit').first().click();
  await expect(writerDialog(page), 'the 2027 workbook needs its own confirmation').toBeVisible();
  await writerDialog(page).getByRole('button', { name: 'Cancel' }).click();
  await page.click('#btn-change-year');
  await chooseYear(page, 2026);
  await ledgerShown(page, 2026);
  await page.click('tr[data-id="2"] .btn-edit');
  await expect(writerDialog(page), 'and 2026 asks again after it was left').toBeVisible();
});

// ------------------------------------------------------------------ 3. what the lock screen promises
const lockIdle = async page => {
  await page.evaluate(() => window.__tpahaLock('idle'));
  await expect(page.locator('#signin-notice')).toContainText(/15 minutes without activity/);
};
const typeBalance = async (page, value) => {
  await page.click('[data-tab="settings"]');
  await page.fill('#settings-form [name=priorYearBalance]', value);
};

test('reviewer reproduction: a typed, unsaved balance is not promised back, and it is not saved by the lock', async ({ page }) => {
  await openLedger(page, NO_ACK);
  await page.click('[data-tab="settings"]');
  const original = await page.inputValue('#settings-form [name=priorYearBalance]');
  await typeBalance(page, '21543.21');
  await lockIdle(page);
  const notice = page.locator('#signin-notice');
  await expect(notice).toContainText(/prior-year balance you typed was not saved/i);
  await expect(notice).toContainText(/enter it again/i);
  await expect(notice).not.toContainText(/Anything you had typed/i);
  await expect(notice).not.toContainText(/kept on this device/i);   // nothing else was typed, so nothing is promised
  await signIn(page);
  await chooseYear(page);
  await ledgerShown(page);
  await page.click('[data-tab="settings"]');
  await expect(page.locator('#settings-form [name=priorYearBalance]')).toHaveValue(original);
  expect(await writeCount(page), 'the balance was never written').toBe(0);
});

test('Settings warns, while the balance is unsaved, that it is not kept if the page locks or is left', async ({ page }) => {
  await openLedger(page, NO_ACK);
  await typeBalance(page, '21543.21');
  const state = page.locator('#settings-state');
  await expect(state).toHaveAttribute('data-state', 'unsaved');
  await expect(state).toContainText(/not kept/i);
  await expect(state).toContainText(/locks|closed|15 minutes/i);
});

test('an entry draft the browser stored is promised back, in those words only, and does come back', async ({ page }) => {
  await openLedger(page, NO_ACK);
  await page.fill('#entry-form [name=description]', 'kept entry text');
  await lockIdle(page);
  const notice = page.locator('#signin-notice');
  await expect(notice).toContainText(/entry or correction form is kept on this device/i);
  await expect(notice).not.toContainText(/Anything you had typed/i);
  await expect(notice).not.toContainText(/balance/i);
  await signIn(page);
  await chooseYear(page);
  await ledgerShown(page);
  await expect(page.locator('#entry-form [name=description]')).toHaveValue('kept entry text');
});

test('both at once: the draft is promised, the balance is not', async ({ page }) => {
  await openLedger(page, NO_ACK);
  await page.fill('#entry-form [name=description]', 'kept entry text');
  await typeBalance(page, '21543.21');
  await lockIdle(page);
  await expect(page.locator('#signin-notice')).toContainText(/entry or correction form is kept on this device/i);
  await expect(page.locator('#signin-notice')).toContainText(/prior-year balance you typed was not saved/i);
});

test('nothing typed: the lock screen makes no statement about kept work', async ({ page }) => {
  await openLedger(page, NO_ACK);
  await lockIdle(page);
  await expect(page.locator('#signin-notice')).not.toContainText(/kept|comes back|balance/i);
});

test('browser storage blocked: the lock screen says the typed text could NOT be kept and promises nothing', async ({ page }) => {
  await page.addInitScript(() => {
    const real = Storage.prototype.setItem;
    Storage.prototype.setItem = function (k, v) { if (String(k).startsWith('tpaha:draft:')) throw new DOMException('quota', 'QuotaExceededError'); return real.call(this, k, v); };
  });
  await openLedger(page, NO_ACK);
  await page.fill('#entry-form [name=description]', 'text the browser refuses to keep');
  await expect(page.locator('.toast').last()).toContainText(/could not be kept/i);   // said at once, while it is still on screen
  await lockIdle(page);
  const notice = page.locator('#signin-notice');
  await expect(notice).toContainText(/could not be kept/i);
  await expect(notice).not.toContainText(/comes back|is kept on this device/i);
  await signIn(page);
  await chooseYear(page);
  await ledgerShown(page);
  await expect(page.locator('#entry-form [name=description]')).toHaveValue('');      // and indeed it did not come back
});
