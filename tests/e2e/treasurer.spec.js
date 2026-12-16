// TPAHA Treasurer: one way in, a lock that ends access when the member leaves, and a safe choice of financial year.
// TEST MODE throughout (localhost): mock sign-in, in-memory sample workbooks, no Microsoft.
import { test, expect } from '@playwright/test';
import { TWO_YEARS, YEAR_2027_OFF, nextSignIn, signIn, chooseYear, ledgerShown, openLedger, requestCount, ledgerRequestCount, countPageLoads, writeCount, expectNoRecords, expectSignInOnly } from './helpers.js';

const errorsOf = page => { const errors = []; page.on('pageerror', e => errors.push(String(e))); return errors; };
const fillEntry = async (page, { date = '2026-09-06', description = 'Treasurer test', amount = '12.34' } = {}) => {
  await page.fill('#entry-form [name=date]', date);
  await page.selectOption('#entry-form [name=type]', 'Deposit');
  await page.selectOption('#entry-form [name=category]', 'Membership');
  await page.fill('#entry-form [name=amount]', amount);
  await page.fill('#entry-form [name=description]', description);
};
const rowsNamed = (page, year, text) => page.evaluate(([y, t]) => window.__tpahaMocks[y].table('LOG_Table').rows.filter(r => r[6] === t).length, [year, text]);
const MIN = 60_000;

// =============================================================================== 1. one simple way in
for (const path of ['/', '/index.html', '/ledger.html', '/ledger.html?source=pwa', '/ledger.html#annual', '/#code=0.stale&state=old&client_info=x', '/?year=2027', '/index.html#error=access_denied&state=old']) {
  test(`a fresh open of ${path} is the Treasurer sign-in and nothing else`, async ({ page }) => {
    const errors = errorsOf(page);
    const loads = countPageLoads(page);
    await page.goto(path);
    await expect(page).toHaveTitle('TPAHA Treasurer');
    await expect(page.locator('header h1')).toHaveText('TPAHA Treasurer');
    await expect(page.locator('#btn-signin')).toHaveText('Sign in with Microsoft');
    await expectSignInOnly(page);
    // No shared menu, no other tool, no year list, no record, before sign-in.
    await expect(page.locator('a[href*="diagnostics"], a[href*="storage"], a.app-link, .launcher, #btn-change-year:visible, #tabs')).toHaveCount(0);
    const text = await page.locator('body').innerText();
    expect(text).not.toMatch(/Winter Storage|Diagnostics|TPAHA Books|Financials|Sign out|\$\d/);
    expect(await requestCount(page, 2026)).toBe(0);
    expect(await requestCount(page, 2027)).toBe(0);
    await page.waitForTimeout(300);
    expect(loads.n, 'one page load: no redirect, no loop').toBe(1);
    expect(page.url()).not.toMatch(/code=|error=|state=|year=|source=|#/);
    expect(errors).toEqual([]);
  });
}

test('the exact saved address ledger.html leads through sign-in to "Choose a financial year", every time', async ({ page }) => {
  const errors = errorsOf(page);
  await page.goto('/ledger.html');
  await signIn(page);
  await expect(page.locator('#year-picker h2')).toHaveText('Choose a financial year');
  const y26 = page.locator('#year-picker [data-year="2026"]');
  const y27 = page.locator('#year-picker [data-year="2027"]');
  await expect(y26).toContainText('2026 Financials');
  await expect(y26).toBeEnabled();
  await expect(y27).toContainText('2027 Financials');
  await expect(y27).toBeEnabled();                       // since release 2026.12.16 both years are open
  await expect(page.locator('#year-picker')).not.toContainText('Coming soon');
  // No year is opened automatically.
  await page.waitForTimeout(300);
  await expectNoRecords(page);
  expect(await requestCount(page, 2026)).toBe(0);
  await chooseYear(page, 2026);
  await ledgerShown(page, 2026);
  await expect(page.locator('#txn-table tbody tr[data-id]')).toHaveCount(12);
  // A second visit asks again and offers the picker again; the previous year is not reopened by itself.
  await page.goto('/ledger.html');
  await expectSignInOnly(page);
  await signIn(page);
  await page.waitForTimeout(300);
  await expectNoRecords(page);
  expect(errors).toEqual([]);
});

test('a year in the address, a stored year or a remembered workbook never opens a ledger', async ({ page }) => {
  await page.addInitScript(() => {
    try {
      for (const s of [localStorage, sessionStorage]) { s.setItem('tpaha:year', '2026'); s.setItem('year', '2026'); s.setItem('tpaha:selected-year', '2026'); }
      localStorage.setItem('tpaha:workbook:ledger:test:test-user', JSON.stringify({ driveId: 'TEST', itemId: 'TEST', name: 'remembered.xlsx' }));
    } catch { /* ignore */ }
  });
  await page.goto('/ledger.html?year=2026&driveId=TEST&itemId=TEST#2026');
  await expectSignInOnly(page);
  await signIn(page);
  await page.waitForTimeout(300);
  await expectNoRecords(page);
  expect(await requestCount(page, 2026)).toBe(0);
});

test('the selected year is shown on Entry, Months, Annual and Settings, with "Change year" in the header', async ({ page }) => {
  await openLedger(page);
  for (const tab of ['entry', 'months', 'annual', 'settings']) {
    await page.click(`[data-tab="${tab}"]`);
    await expect(page.locator(`#tab-${tab}`)).toBeVisible();
    await expect(page.locator('header #year-label')).toBeVisible();
    await expect(page.locator('header #year-label')).toHaveText('2026 Financials');
    await expect(page.locator('header #btn-change-year')).toBeVisible();
    await expect(page.locator('header #year-label')).toBeInViewport();
  }
  await expect(page).toHaveTitle(/2026 Financials/);
});

test('the Treasurer has no Sign out control, in Settings or anywhere else', async ({ page }) => {
  await openLedger(page);
  await page.click('[data-tab="settings"]');
  await expect(page.locator('#account-info')).toContainText('Signed in as');
  await expect(page.locator('#btn-signout, #btn-access-signout')).toHaveCount(0);
  expect(await page.locator('body').innerText()).not.toMatch(/Sign out\b/);
  await expect(page.locator('#local-data-info')).toContainText(/kept on this device/i);
});

test('a cancelled sign-in returns to the Treasurer sign-in, says so, and signing in again works', async ({ page }) => {
  await page.goto('/ledger.html');
  await nextSignIn(page, { outcome: 'cancel' });
  await page.click('#btn-signin');
  await expect(page.locator('#signin-notice')).toContainText(/cancelled/i);
  await expectSignInOnly(page);
  await signIn(page);
  await chooseYear(page);
  await ledgerShown(page);
});

test('a sign-in Microsoft refuses returns to the Treasurer sign-in with the reason, without a loop', async ({ page }) => {
  await page.goto('/ledger.html');
  const loads = countPageLoads(page);
  await nextSignIn(page, { outcome: 'denied' });
  await page.click('#btn-signin');
  await expect(page.locator('#signin-notice')).toContainText(/did not finish/i);
  await expect(page.locator('#signin-notice')).toContainText('AADSTS50105');
  await expectSignInOnly(page);
  await page.waitForTimeout(300);
  expect(loads.n, 'one return from the sign-in, then nothing: no loop').toBe(1);
});

test('access denied on the workbook: "Try again", "Use another account" and a way back, with no records and no Sign out', async ({ page }) => {
  await page.addInitScript(() => {
    try { if (!sessionStorage.getItem('tpaha:test-fail-injected')) { sessionStorage.setItem('tpaha:test-fail-injected', '1'); sessionStorage.setItem('tpaha:test-fail-first-request', JSON.stringify({ match: 'createSession', status: 403, code: 'AccessDenied', innerCode: ['accessDenied'], message: 'Access denied' })); } } catch { /* ignore */ }
  });
  await openLedger(page, { wait: false });
  const gate = page.locator('#access-error');
  await expect(gate).toBeVisible();
  await expect(gate).toContainText('403');
  await expect(gate.locator('#btn-retry')).toHaveText('Try again');
  await expect(gate.locator('#btn-another-account')).toHaveText('Use another account');
  await expect(gate.locator('#btn-choose-year')).toBeVisible();
  expect(await gate.innerText()).not.toMatch(/Sign out/);
  await expectNoRecords(page);
  await expect(page.locator('#year-line')).toBeHidden();
  expect(await writeCount(page)).toBe(0);
  // Use another account: a fresh sign-in, as someone else, then the picker again.
  await nextSignIn(page, { outcome: 'ok', account: 'b' });
  await page.click('#btn-another-account');
  await expect(page.locator('#year-picker')).toBeVisible();
  await expect(page.locator('#picker-account')).toContainText('Second Member');
});

test('an expired sign-in returns to the Treasurer sign-in: records are removed and nothing more is requested', async ({ page }) => {
  const errors = errorsOf(page);
  await openLedger(page);
  await page.evaluate(() => window.__tpahaAuth.expire());
  const sent = await ledgerRequestCount(page);
  await page.click('#btn-refresh');
  await expect(page.locator('#signin-notice')).toContainText(/expired/i);
  await expectSignInOnly(page);
  await expect(page.locator('#year-line')).toBeHidden();
  expect(await ledgerRequestCount(page), 'nothing was read or written after the sign-in expired').toBe(sent);
  expect(errors).toEqual([]);
});

// ========================================================================= 2. access ends when the member leaves
test('a reload is a new visit: sign-in first, no flash of records, then the same year by choice', async ({ page }) => {
  await openLedger(page);
  let sawRecords = false;
  await page.exposeFunction('__sawRecords', () => { sawRecords = true; });
  await page.addInitScript(() => {
    new MutationObserver(() => { if (document.querySelector('#txn-table tbody tr, #year-picker')) window.__sawRecords(); }).observe(document, { childList: true, subtree: true });
  });
  await page.reload();
  await expectSignInOnly(page);
  await page.waitForTimeout(400);
  expect(sawRecords, 'neither records nor the year list appeared before sign-in').toBe(false);
  await signIn(page);
  await chooseYear(page);
  await ledgerShown(page);
});

test('closing and reopening, or opening the address in a new tab, asks for sign-in again', async ({ page, context }) => {
  await openLedger(page);
  const other = await context.newPage();
  await other.goto('/ledger.html');
  await expectSignInOnly(other);
  await page.close();
  const reopened = await context.newPage();
  await reopened.goto('/');
  await expectSignInOnly(reopened);
});

test('a duplicated tab (same tab storage) starts locked, and once signed in it is not a second writer', async ({ page, context }) => {
  await openLedger(page);
  const copied = await page.evaluate(() => Object.fromEntries(Object.keys(sessionStorage).map(k => [k, sessionStorage.getItem(k)])));
  const dup = await context.newPage();
  await dup.addInitScript(entries => { try { if (!sessionStorage.getItem('dup-done')) { for (const [k, v] of Object.entries(entries)) sessionStorage.setItem(k, v); sessionStorage.setItem('dup-done', '1'); } } catch { /* ignore */ } }, copied);
  await dup.goto('/ledger.html');
  await expectSignInOnly(dup);
  await signIn(dup);
  await chooseYear(dup);
  await ledgerShown(dup);
  await expect(dup.locator('#pilot-banner')).toContainText(/another tab/);
  // It is a read-only view (review 2026-12-13, section 1): nothing can be typed or saved there…
  await expect(dup.locator('#entry-form [name=description]')).toBeDisabled();
  await expect(dup.locator('#btn-submit')).toBeDisabled();
  // …and a submit forced past the disabled fields is still refused.
  await dup.evaluate(() => {
    const form = document.querySelector('#entry-form');
    for (const el of form.elements) el.disabled = false;
    form.elements.date.value = '2026-09-06';
    form.elements.type.value = 'Deposit';
    form.elements.type.dispatchEvent(new Event('change', { bubbles: true }));
    form.elements.category.value = 'Membership';
    form.elements.amount.value = '12.34';
    form.elements.description.value = 'from the duplicate tab';
    form.dispatchEvent(new Event('input', { bubbles: true }));
    form.requestSubmit();
  });
  await expect(dup.locator('.toast').last()).toContainText(/another tab/);
  expect(await rowsNamed(dup, 2026, 'from the duplicate tab')).toBe(0);
});

test('leaving the page and coming back through history shows the sign-in, not the records', async ({ page }) => {
  await openLedger(page);
  await page.goto('/diagnostics.html');
  await expect(page.locator('#diag-mode')).toContainText('Test mode');
  await page.goBack();
  await expectSignInOnly(page);
  await expect(page.locator('#year-line')).toBeHidden();
});

test('idle for the limit: the open page locks by itself and removes the records', async ({ page }) => {
  await page.clock.install();
  await openLedger(page);
  await page.clock.fastForward(14 * MIN);
  await expect(page.locator('#txn-table tbody tr[data-id]')).toHaveCount(12);       // inside the limit
  await page.clock.fastForward(2 * MIN);
  await expect(page.locator('#signin-notice')).toContainText(/15 minutes without activity/);
  await expectSignInOnly(page);
});

test('a tab that was suspended past the limit locks on the first action after it resumes, before any request', async ({ page }) => {
  await page.clock.install();
  await openLedger(page);
  await page.fill('#entry-form [name=description]', 'typed before the phone slept');
  const sent = await ledgerRequestCount(page);
  // A suspended tab runs no timers. The page's clock is stopped first, so that nothing of the page's own (its
  // 15-second lock check in particular) can run between the jump of the wall clock and the click: the click is
  // then provably the first thing that happens after the tab "resumes" (review 2026-12-13, section 5).
  const now = (await page.evaluate(() => Date.now())) + 1000;   // a moment ahead: the clock cannot be stopped in the past
  await page.clock.pauseAt(now);
  await page.clock.setSystemTime(now + 16 * MIN);             // the wall clock moved; no timer ran
  expect(await page.evaluate(() => Boolean(document.querySelector('#btn-refresh'))), 'still open: no timer locked it during the jump').toBe(true);
  await page.evaluate(() => document.querySelector('#btn-refresh').click());   // the first thing the member does on returning
  await expect(page.locator('#signin-notice')).toContainText(/15 minutes without activity/);
  await expectSignInOnly(page);
  expect(await ledgerRequestCount(page), 'the Refresh that woke the tab was not carried out').toBe(sent);
  expect(await page.evaluate(() => window.__tpahaMocks[2026].sessions.size), 'the Excel session was released').toBe(0);
  await page.clock.resume();
  // What was typed is kept for the same account and the same year, and for nobody else.
  await signIn(page);
  await chooseYear(page);
  await ledgerShown(page);
  await expect(page.locator('#entry-form [name=description]')).toHaveValue('typed before the phone slept');
});

test('activity keeps the session open past the limit measured from sign-in', async ({ page }) => {
  await page.clock.install();
  await openLedger(page);
  await page.clock.fastForward(10 * MIN);
  await page.click('[data-tab="months"]');
  await page.clock.fastForward(10 * MIN);
  await expect(page.locator('#month-chips')).toBeVisible();
  await expect(page.locator('#btn-signin')).toHaveCount(0);
});

const setVisibility = (page, state) => page.evaluate(s => {
  Object.defineProperty(document, 'visibilityState', { configurable: true, get: () => s });
  Object.defineProperty(document, 'hidden', { configurable: true, get: () => s === 'hidden' });
  document.dispatchEvent(new Event('visibilitychange'));
}, state);

test('a brief switch to another app hides the page and keeps the work; a long one locks on return', async ({ page }) => {
  await page.clock.install();
  await openLedger(page);
  await page.fill('#entry-form [name=description]', 'checking the receipt');
  await setVisibility(page, 'hidden');
  await expect(page.locator('body')).toHaveClass(/veiled/);
  await expect(page.locator('#txn-table')).toBeHidden();                              // nothing sensitive is painted while hidden
  await page.clock.setSystemTime(Date.now() + 3 * MIN);
  await setVisibility(page, 'visible');
  await expect(page.locator('body')).not.toHaveClass(/veiled/);
  await expect(page.locator('#txn-table tbody tr[data-id]')).toHaveCount(12);
  await expect(page.locator('#entry-form [name=description]')).toHaveValue('checking the receipt');
  await setVisibility(page, 'hidden');
  await page.clock.setSystemTime(Date.now() + 20 * MIN);
  await setVisibility(page, 'visible');
  await expect(page.locator('#signin-notice')).toContainText(/15 minutes without activity/);
  await expectSignInOnly(page);
});

test('an answer that arrives after the lock is dropped: no records come back and nothing breaks', async ({ page }) => {
  const errors = errorsOf(page);
  await openLedger(page);
  await page.evaluate(() => { window.__tpahaMocks[2026].beforeRespond = () => new Promise(r => { window.__release = r; }); });
  await page.click('#btn-refresh');
  await page.waitForFunction(() => typeof window.__release === 'function');
  await page.evaluate(() => window.__tpahaLock('left'));
  await expectSignInOnly(page);
  await page.evaluate(() => { window.__tpahaMocks[2026].beforeRespond = null; window.__release(); });
  await page.waitForTimeout(300);
  await expectSignInOnly(page);
  await expect(page.locator('.toast')).toHaveCount(0);
  expect(errors).toEqual([]);
});

test('a save whose answer was lost survives the lock: after signing in again it is checked (reading only) and not saved twice', async ({ page }) => {
  await openLedger(page);
  await page.evaluate(() => window.__tpahaMocks[2026].failNext({ match: 'LOG_Table/rows/add', networkError: true, afterApply: true }));
  await fillEntry(page, { description: 'Answer lost before the lock' });
  await page.click('#btn-submit');
  await expect(page.locator('#save-state')).toHaveAttribute('data-state', 'failed');
  await page.evaluate(() => window.__tpahaLock('left'));
  await expectSignInOnly(page);
  await signIn(page);
  await chooseYear(page);
  await ledgerShown(page);
  // The automatic check only reads: it finds the entry (#14) and reports what is left, without writing.
  await expect(page.locator('#save-state')).toContainText(/in the workbook as #14/);
  expect(await writeCount(page), 'the check after signing in again wrote nothing').toBe(0);
  // The member finishes it; the entry itself is never sent a second time.
  await page.click('#btn-submit');
  await expect(page.locator('#save-state')).toHaveAttribute('data-state', 'saved');
  expect(await rowsNamed(page, 2026, 'Answer lost before the lock')).toBe(1);
  expect(await page.evaluate(() => window.__tpahaMocks[2026].log.filter(e => /LOG_Table\/rows\/add/.test(e.url)).length), 'the entry was not added a second time after the lock').toBe(0);
});

test('another account on the same device does not see the first account\'s unsaved text; the first account gets it back', async ({ page }) => {
  await openLedger(page);
  await page.fill('#entry-form [name=description]', 'typed by the treasurer');
  await page.reload();
  await nextSignIn(page, { outcome: 'ok', account: 'b' });
  await signIn(page);
  await chooseYear(page);
  await ledgerShown(page);
  await expect(page.locator('#entry-form [name=description]')).toHaveValue('');
  await page.reload();
  await signIn(page);
  await chooseYear(page);
  await ledgerShown(page);
  await expect(page.locator('#entry-form [name=description]')).toHaveValue('typed by the treasurer');
});

// ================================================================================== 3. year selection is safe
test('a year that is listed but disabled: it says "Coming soon", cannot be opened from the page, and asking for it anyway opens nothing', async ({ page }) => {
  await page.addInitScript(YEAR_2027_OFF);
  await page.goto('/ledger.html');
  await signIn(page);
  await expect(page.locator('#year-picker [data-year="2027"]')).toContainText('Coming soon');
  await expect(page.locator('#year-picker [data-year="2027"]')).toBeDisabled();
  await page.locator('#year-picker [data-year="2027"]').click({ force: true }).catch(() => {});
  await page.waitForTimeout(200);
  await expect(page.locator('#year-picker')).toBeVisible();
  await page.evaluate(() => window.__tpahaOpenYear(2027));
  const gate = page.locator('#year-unavailable');
  await expect(gate).toContainText('2027 Financials is unavailable');
  await expect(gate).toContainText(/not open yet/i);
  await expect(gate).toContainText(/Nothing was opened and nothing was written/);
  await expectNoRecords(page);
  expect(await requestCount(page, 2026)).toBe(0);
  expect(await requestCount(page, 2027)).toBe(0);
  await gate.locator('#btn-choose-year').click();                                    // a way back
  await expect(page.locator('#year-picker')).toBeVisible();
});

test('an unknown year opens nothing and never falls back to 2026', async ({ page }) => {
  await page.goto('/ledger.html');
  await signIn(page);
  for (const year of [2031, '2026x', null]) {
    await page.evaluate(y => window.__tpahaOpenYear(y), year);
    await expect(page.locator('#year-unavailable')).toContainText(/unavailable/);
    await expect(page.locator('#year-line')).toBeHidden();
    await expectNoRecords(page);
  }
  expect(await requestCount(page, 2026)).toBe(0);
});

for (const [label, failure, words] of [
  ['missing (404)', { match: 'createSession', status: 404, code: 'itemNotFound', innerCode: ['itemNotFound'], message: 'The resource could not be found.' }, /not found|moved|renamed|deleted/i],
  ['refused (403)', { match: 'createSession', status: 403, code: 'AccessDenied', innerCode: ['accessDenied'], message: 'Access denied' }, /access denied/i],
]) {
  test(`2027 enabled but its workbook is ${label}: a clear stop, no writes, and 2026 is not opened instead`, async ({ page }) => {
    await page.addInitScript(TWO_YEARS);
    await page.addInitScript(f => { try { if (!sessionStorage.getItem('tpaha:test-fail-injected')) { sessionStorage.setItem('tpaha:test-fail-injected', '1'); sessionStorage.setItem('tpaha:test-fail-first-request', JSON.stringify(f)); } } catch { /* ignore */ } }, failure);
    await openLedger(page, { year: 2027, wait: false });
    const gate = page.locator('#access-error');
    await expect(gate).toContainText(words);
    await expect(gate).toContainText(/open another year instead/);
    await expectNoRecords(page);
    await expect(page.locator('#year-line')).toBeHidden();
    expect(await writeCount(page, 2027)).toBe(0);
    expect(await requestCount(page, 2026), 'no fallback to 2026').toBe(0);
    await gate.locator('#btn-choose-year').click();
    await expect(page.locator('#year-picker')).toBeVisible();
  });
}

test('a workbook whose internal year is not the chosen year is refused: nothing is read, nothing is written, nothing is repaired', async ({ page }) => {
  await page.addInitScript(TWO_YEARS);
  await page.goto('/ledger.html');
  await signIn(page);
  await page.evaluate(() => window.__tpahaMocks[2027].setWorkbookYear(2026));        // the "2027" file is really a copy of 2026
  await chooseYear(page, 2027);
  const gate = page.locator('#access-error');
  await expect(gate).toContainText('is not the 2027 workbook');
  await expect(gate).toContainText(/says it is for 2026/);
  await expect(gate).toContainText(/nothing was written/i);
  await expectNoRecords(page);
  await expect(page.locator('#year-line')).toBeHidden();
  const log = await page.evaluate(() => window.__tpahaMocks[2027].log.map(e => `${e.method} ${e.url}`));
  expect(log.filter(u => /LOG_Table|LOG_Sorted|ENTRY|LISTS_Categories/.test(u))).toEqual([]);
  expect(await writeCount(page, 2027)).toBe(0);
  expect(await page.evaluate(() => window.__tpahaMocks[2027].getCell('ConfigHidden', 'A1'))).toBe(2026);   // not "repaired"
  expect(await requestCount(page, 2026)).toBe(0);
  // Try again checks again and still refuses; the way back leads to the picker, and 2026 still opens.
  await gate.locator('#btn-retry').click();
  await expect(page.locator('#access-error')).toContainText('is not the 2027 workbook');
  await page.click('#btn-choose-year');
  await chooseYear(page, 2026);
  await ledgerShown(page, 2026);
});

// ======================================================================================= 4. switching years
test('switching between two years: no second login, the right workbook, reports and dates for each', async ({ page }) => {
  const errors = errorsOf(page);
  await page.addInitScript(TWO_YEARS);
  await openLedger(page, { year: 2026 });
  await expect(page.locator('#txn-table tbody tr[data-id]')).toHaveCount(12);
  await page.click('#btn-change-year');
  await expect(page.locator('#year-picker')).toBeVisible();                          // straight to the picker: no sign-in screen
  await expect(page.locator('#btn-signin')).toHaveCount(0);
  await expectNoRecords(page);                                                       // the 2026 screen is gone
  expect(await page.evaluate(() => window.__tpahaMocks[2026].sessions.size), 'the 2026 Excel session was released').toBe(0);
  const sent2026 = await requestCount(page, 2026);
  await chooseYear(page, 2027);
  await ledgerShown(page, 2027);
  await expect(page.locator('#txn-table tbody tr[data-id]')).toHaveCount(4);
  await expect(page.locator('#txn-table')).toContainText('Sample 2027 membership');
  await expect(page.locator('#txn-table')).not.toContainText('Sample hydro 2');
  // Reports come from the 2027 workbook.
  await page.click('[data-tab="months"]');
  await page.click('#month-chips [data-month="1"]');
  await expect(page.locator('#month-view h2')).toContainText('January 2027');
  await expect(page.locator('#recon [data-recon="opening"]')).toHaveText('$5,340.50');
  await expect(page.locator('#month-check')).toHaveText('Matches the app calculation');
  await page.click('[data-tab="annual"]');
  await expect(page.locator('#annual-view h2')).toContainText('2027 Financial Summary');
  await expect(page.locator('#annual-view [data-cell="net-year"]')).toHaveText('$410.50');
  await page.click('[data-tab="settings"]');
  await expect(page.locator('#settings-form [name=priorYearBalance]')).toHaveValue('5340.50');
  // Dates are restricted to the selected year.
  await page.click('[data-tab="entry"]');
  await fillEntry(page, { date: '2026-12-31', description: 'Wrong year' });
  await page.click('#btn-submit');
  await expect(page.locator('#entry-form .error')).toContainText('Date must fall within 2027');
  expect(await writeCount(page, 2027)).toBe(0);
  await fillEntry(page, { date: '2027-04-05', description: 'Saved in 2027' });
  await page.click('#btn-submit');
  await expect(page.locator('#save-state')).toHaveAttribute('data-state', 'saved');
  expect(await rowsNamed(page, 2027, 'Saved in 2027')).toBe(1);
  expect(await rowsNamed(page, 2026, 'Saved in 2027')).toBe(0);
  expect(await requestCount(page, 2026), '2026 was not touched while 2027 was open').toBe(sent2026);
  // And back: 2026 is as it was.
  await page.click('#btn-change-year');
  await chooseYear(page, 2026);
  await ledgerShown(page, 2026);
  await expect(page.locator('#txn-table tbody tr[data-id]')).toHaveCount(12);
  await page.click('[data-tab="annual"]');
  await expect(page.locator('#annual-view [data-cell="net-year"]')).toHaveText('$340.50');
  expect(errors).toEqual([]);
});

test('changing year with unfinished edits warns, can be cancelled, and keeps the text with its own year', async ({ page }) => {
  await page.addInitScript(TWO_YEARS);
  await openLedger(page, { year: 2026 });
  await page.fill('#entry-form [name=description]', 'half typed in 2026');
  await page.click('#btn-change-year');
  await expect(page.locator('dialog.confirm')).toContainText(/unfinished edits in 2026 Financials/i);
  await page.click('dialog.confirm .btn:not(.btn-primary):not(.btn-danger)');         // Cancel
  await expect(page.locator('#entry-form [name=description]')).toHaveValue('half typed in 2026');
  await expect(page.locator('#year-label')).toHaveText('2026 Financials');
  await page.click('#btn-change-year');
  await page.click('dialog.confirm .btn-primary');
  await chooseYear(page, 2027);
  await ledgerShown(page, 2027);
  await expect(page.locator('#entry-form [name=description]')).toHaveValue('');       // not carried into another year
  await page.click('#btn-change-year');
  await chooseYear(page, 2026);
  await ledgerShown(page, 2026);
  await expect(page.locator('#entry-form [name=description]')).toHaveValue('half typed in 2026');
});

test('changing year is refused while a save is being written, and the save completes once', async ({ page }) => {
  await page.addInitScript(TWO_YEARS);
  await openLedger(page, { year: 2026 });
  await fillEntry(page, { description: 'Held while switching' });
  await page.evaluate(() => { window.__tpahaMocks[2026].beforeRespond = e => (/rows\/add/.test(e.url) ? new Promise(r => { window.__release = r; }) : null); });
  await page.click('#btn-submit');
  await page.waitForFunction(() => typeof window.__release === 'function');
  await page.click('#btn-change-year');
  await expect(page.locator('.toast').last()).toContainText(/still being saved/i);
  await expect(page.locator('#year-picker')).toHaveCount(0);
  await expect(page.locator('#year-label')).toHaveText('2026 Financials');
  await page.evaluate(() => { window.__tpahaMocks[2026].beforeRespond = null; window.__release(); });
  await expect(page.locator('#save-state')).toHaveAttribute('data-state', 'saved');
  expect(await rowsNamed(page, 2026, 'Held while switching')).toBe(1);
});

test('an unconfirmed save belongs to its own year: opening 2027 neither shows nor retries it; 2026 checks it without writing again', async ({ page }) => {
  await page.addInitScript(TWO_YEARS);
  await openLedger(page, { year: 2026 });
  await page.evaluate(() => window.__tpahaMocks[2026].failNext({ match: 'LOG_Table/rows/add', networkError: true, afterApply: true }));
  await fillEntry(page, { description: 'Uncertain in 2026' });
  await page.click('#btn-submit');
  await expect(page.locator('#save-state')).toHaveAttribute('data-state', 'failed');
  await page.click('#btn-change-year');
  await expect(page.locator('dialog.confirm')).toContainText(/never confirmed/i);
  await page.click('dialog.confirm .btn-primary');
  await chooseYear(page, 2027);
  await ledgerShown(page, 2027);
  await expect(page.locator('#save-state')).toHaveAttribute('data-state', 'idle');
  await expect(page.locator('#entry-form [name=description]')).toHaveValue('');
  expect(await writeCount(page, 2027)).toBe(0);
  expect(await rowsNamed(page, 2027, 'Uncertain in 2026')).toBe(0);
  await page.click('#btn-change-year');
  await chooseYear(page, 2026);
  await ledgerShown(page, 2026);
  await expect(page.locator('#save-state')).toContainText(/in the workbook as #14/);   // found by reading; nothing re-sent
  expect(await rowsNamed(page, 2026, 'Uncertain in 2026')).toBe(1);
  expect(await page.evaluate(() => window.__tpahaMocks[2026].log.filter(e => /LOG_Table\/rows\/add/.test(e.url)).length), 'one add in all').toBe(1);
});

// ============================================================================ 5. upgrade and the other tools
test('Winter Storage and Diagnostics stay reachable at their own addresses', async ({ page }) => {
  await page.goto('/storage.html');
  await expect(page.locator('header h1')).toContainText('Winter Storage');
  await page.goto('/diagnostics.html');
  await expect(page.locator('header h1')).toContainText('Diagnostics');
  await expect(page.locator('#diag-mode')).toContainText('Test mode');
});

test('the manifest and the saved icon open the Treasurer', async ({ page }) => {
  const manifest = await (await page.request.get('/manifest.webmanifest')).json();
  expect(manifest.name).toBe('TPAHA Treasurer');
  expect(manifest.start_url).toBe('./index.html');
  await page.goto(`/${manifest.start_url.replace('./', '')}`);
  await expectSignInOnly(page);
});

test('upgrade from the previous release: an old service worker and its cached launcher are replaced, recovery data is kept', async ({ page, browserName }, testInfo) => {
  test.skip(browserName !== 'chromium' || testInfo.project.name !== 'desktop', 'service-worker replacement is exercised in desktop Chromium');
  // 1. A device as the previous release left it: its worker in control, its launcher and ledger script cached.
  await page.goto('/storage.html');
  await page.evaluate(async () => {
    localStorage.setItem('tpaha:draft:v3:test:test-user:TEST!TEST', JSON.stringify({ entry: { date: '2026-09-06', type: 'Deposit', category: 'Membership', amount: '5.00', description: 'draft from before the upgrade', chequeNum: '', notes: '' }, pending: null, correction: null }));
    for (const r of await navigator.serviceWorker.getRegistrations()) await r.unregister();
    const reg = await navigator.serviceWorker.register('sw.js?v=2026.11.05');
    await navigator.serviceWorker.ready;
    await new Promise(resolve => { if (navigator.serviceWorker.controller) resolve(); else navigator.serviceWorker.addEventListener('controllerchange', resolve, { once: true }); });
    const cache = await caches.open('tpaha-books-2026.11.05');
    const stale = body => new Response(body, { headers: { 'Content-Type': 'text/javascript' } });
    await cache.put(new URL('js/ledger/app.js', location.href).href, stale('document.title = "STALE LEDGER SCRIPT"; document.body.dataset.stale = "1";'));
    await cache.put(new URL('js/config.js', location.href).href, stale('export const CONFIG = { clientId: "", tenantId: "", appVersion: "2026.11.05", years: [], workbooks: {}, pilot: {} };'));
    return reg.scope;
  });
  expect(await page.evaluate(() => new URL(navigator.serviceWorker.controller.scriptURL).searchParams.get('v'))).toBe('2026.11.05');
  // 2. The member taps the old shortcut.
  await page.goto('/index.html');
  await expect(page.locator('#btn-signin')).toBeVisible();
  await expect(page).toHaveTitle('TPAHA Treasurer');
  expect(await page.evaluate(() => document.body.dataset.stale)).toBeUndefined();
  await expectSignInOnly(page);
  // 3. The old cache is gone, the new worker takes over, and the draft is still on the device.
  await expect.poll(() => page.evaluate(async () => (await caches.keys()).filter(k => k === 'tpaha-books-2026.11.05').length)).toBe(0);
  await expect.poll(() => page.evaluate(async () => { const r = await navigator.serviceWorker.getRegistration(); const w = r && (r.active || r.waiting || r.installing); return w ? new URL(w.scriptURL).searchParams.get('v') : null; })).toMatch(/^2026\.12\.\d\d$|^202[7-9]/);
  await signIn(page);
  await chooseYear(page);
  await ledgerShown(page);
  await expect(page.locator('#entry-form [name=description]')).toHaveValue('draft from before the upgrade');
  // Winter Storage still opens on its own.
  await page.goto('/storage.html');
  await expect(page.locator('header h1')).toContainText('Winter Storage');
});

// ===================================================================================== 6. layout
for (const view of ['sign-in', 'picker', 'ledger', 'access error']) {
  test(`${view}: fits the screen without sideways scrolling`, async ({ page }) => {
    if (view === 'access error') await page.addInitScript(() => { try { if (!sessionStorage.getItem('tpaha:test-fail-injected')) { sessionStorage.setItem('tpaha:test-fail-injected', '1'); sessionStorage.setItem('tpaha:test-fail-first-request', JSON.stringify({ match: 'createSession', status: 403, code: 'AccessDenied', innerCode: ['accessDenied'], message: 'Access denied' })); } } catch { /* ignore */ } });
    await page.goto('/ledger.html');
    if (view !== 'sign-in') await signIn(page);
    if (view === 'ledger') { await chooseYear(page); await ledgerShown(page); }
    if (view === 'access error') { await chooseYear(page); await expect(page.locator('#access-error')).toBeVisible(); }
    const overflow = await page.evaluate(() => document.documentElement.scrollWidth > document.documentElement.clientWidth + 1);
    expect(overflow).toBe(false);
    for (const b of await page.locator('#gate .btn:visible, header .btn:visible').all()) await expect(b).toBeInViewport();
  });
}

// ===================================================================================== 7. edges
test('a save still in flight when the page locks is neither lost nor repeated: the next visit checks the workbook by reading', async ({ page }) => {
  await openLedger(page);
  await fillEntry(page, { description: 'In flight at the lock' });
  await page.evaluate(() => { window.__tpahaMocks[2026].beforeRespond = e => (/LOG_Table\/rows\/add/.test(e.url) ? new Promise(r => { window.__release = r; }) : null); });
  await page.click('#btn-submit');
  await page.waitForFunction(() => typeof window.__release === 'function');
  await page.evaluate(() => window.__tpahaLock('left'));                       // the request is on its way; its answer will never be seen
  await expectSignInOnly(page);
  await page.evaluate(() => { window.__tpahaMocks[2026].beforeRespond = null; window.__release(); });
  await expect.poll(() => rowsNamed(page, 2026, 'In flight at the lock')).toBe(1);   // it did reach the workbook
  await expectSignInOnly(page);                                                // and the locked page shows nothing of it
  await signIn(page);
  await chooseYear(page);
  await ledgerShown(page);
  await expect(page.locator('#save-state')).toContainText(/in the workbook as #14/);
  expect(await writeCount(page), 'finding it wrote nothing').toBe(0);
  expect(await rowsNamed(page, 2026, 'In flight at the lock')).toBe(1);
});

test('if the page cannot start, it says so and offers a reload instead of an empty screen', async ({ page }) => {
  await page.route('**/js/treasurer/test-env.js', route => route.abort());
  await page.goto('/ledger.html');
  const card = page.locator('#start-error');
  await expect(card).toContainText(/could not start/i);
  await expect(card.locator('#btn-reload')).toHaveText('Reload');
  await expect(page.locator('#btn-signin, #year-picker')).toHaveCount(0);
  await expectNoRecords(page);
});

test('if one of the page\'s scripts does not load, the page says so instead of staying on "Loading…"', async ({ page }) => {
  await page.route('**/js/ledger/model.js', route => route.abort());
  await page.goto('/ledger.html');
  await expect(page.locator('#boot-status')).toContainText(/did not load/i);
  await expect(page.locator('#btn-signin, #year-picker')).toHaveCount(0);
  await expectNoRecords(page);
});
