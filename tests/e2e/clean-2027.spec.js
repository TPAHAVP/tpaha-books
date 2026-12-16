// The Treasurer against a workbook shaped like the finished TPAHA_2027.xlsx: no transactions, one blank row in
// each log table, a BLANK prior-year balance, detail rows hidden. TEST MODE only: an in-memory sample with that
// shape, switched on by this file for its own tabs. The published configuration keeps 2027 disabled, and no
// real workbook is contacted.
import { test, expect } from '@playwright/test';
import { TWO_YEARS, signIn, chooseYear, ledgerShown, writeCount, requestCount } from './helpers.js';

const CLEAN_2027 = () => { try { sessionStorage.setItem('tpaha:test-2027-clean', '1'); } catch { /* ignore */ } };
const blank = row => row.every(v => v === '' || v === null || v === undefined);
const logRows = (page, year, table = 'LOG_Table') => page.evaluate(([y, t]) => window.__tpahaMocks[y].table(t).rows, [year, table]);
const hiddenRows = (page, month) => page.evaluate(m => window.__tpahaMocks[2027].hiddenRows(m), month);
/** Signs in and opens the clean 2027 sample; an empty ledger has no row to wait for, so the summary line is the signal. */
async function openClean(page) {
  await page.addInitScript(TWO_YEARS);
  await page.addInitScript(CLEAN_2027);
  await page.goto('/ledger.html');
  await signIn(page);
  await chooseYear(page, 2027);
  await expect(page.locator('#year-label')).toHaveText('2027 Financials');
  await expect(page.locator('#list-summary')).toContainText('0 of 0 transactions');
}
const addFirst = async (page, { date = '2027-01-05', amount = '25.00', description = 'First entry of 2027' } = {}) => {
  await page.fill('#entry-form [name=date]', date);
  await page.selectOption('#entry-form [name=type]', 'Deposit');
  await page.selectOption('#entry-form [name=category]', 'Membership');
  await page.fill('#entry-form [name=amount]', amount);
  await page.fill('#entry-form [name=description]', description);
  await page.click('#btn-submit');
};

test('the clean 2027 workbook opens empty, and opening it writes nothing', async ({ page }) => {
  await openClean(page);
  await expect(page.locator('#txn-table tbody tr[data-id]')).toHaveCount(0);
  expect(await writeCount(page, 2027), 'the blank rows are not cleared and the balance is not filled in').toBe(0);
  const log = await logRows(page, 2027);
  expect(log).toHaveLength(1);
  expect(blank(log[0])).toBe(true);
  expect(await requestCount(page, 2026), '2026 was not touched').toBe(0);
});

test('a blank opening balance is shown as "not entered", not as $0.00', async ({ page }) => {
  await openClean(page);
  await page.click('[data-tab="settings"]');
  await expect(page.locator('#settings-form [name=priorYearBalance]')).toHaveValue('');
  await expect(page.locator('#balance-note')).toContainText(/has not been entered/i);
  await expect(page.locator('#balance-note')).toContainText(/not the same as a confirmed \$0\.00/i);
  await page.click('[data-tab="months"]');
  await expect(page.locator('[data-note="opening-blank"]').first()).toContainText(/not been entered/i);
  await page.click('[data-tab="annual"]');
  await expect(page.locator('#annual-table')).toBeVisible();
  await expect(page.locator('[data-note="opening-blank"]').first()).toContainText(/not been entered/i);
});

test('an empty balance field is never saved as zero; a typed 0 is saved and then shown as a confirmed $0.00', async ({ page }) => {
  await openClean(page);
  await page.click('[data-tab="settings"]');
  await page.click('#btn-save-settings');                                   // nothing typed
  await expect(page.locator('#settings-state')).toContainText(/Enter an amount/i);
  expect(await writeCount(page, 2027)).toBe(0);
  await page.fill('#settings-form [name=priorYearBalance]', '0');
  await page.click('#btn-save-settings');
  await expect(page.locator('#settings-state')).toHaveAttribute('data-state', 'saved');
  await expect(page.locator('#settings-form [name=priorYearBalance]')).toHaveValue('0.00');
  await expect(page.locator('#balance-note')).toBeHidden();
  expect(await page.evaluate(() => window.__tpahaMocks[2027].log.filter(e => e.method === 'PATCH' && /B23/.test(e.url)).length)).toBe(1);
});

test('the first entry of the year: dates are limited to 2027, it becomes #1, and the reports show it', async ({ page }) => {
  await openClean(page);
  const date = page.locator('#entry-form [name=date]');
  await expect(date).toHaveAttribute('min', '2027-01-01');
  await expect(date).toHaveAttribute('max', '2027-12-31');
  await addFirst(page, { date: '2026-12-31' });                             // last year's date in this year's ledger
  await expect(page.locator('#entry-form')).toContainText(/2027/);
  expect(await writeCount(page, 2027), 'a 2026 date wrote nothing').toBe(0);

  await addFirst(page);
  await expect(page.locator('#save-state')).toHaveAttribute('data-state', 'saved');
  await expect(page.locator('#save-state')).toContainText('#1');
  await expect(page.locator('#txn-table tbody tr[data-id="1"]')).toBeVisible();
  const log = await logRows(page, 2027);
  expect(log).toHaveLength(2);
  expect(blank(log[0]), 'the blank template row is left as it was').toBe(true);
  expect(log[1][0]).toBe(1);
  const sorted = (await logRows(page, 2027, 'LOG_Sorted_Table')).filter(r => !blank(r));
  expect(sorted).toHaveLength(1);
  expect(await hiddenRows(page, 'January')).not.toContain(4);               // its row is shown on the January sheet
  expect((await hiddenRows(page, 'February')).length).toBe(30);

  await page.click('[data-tab="months"]');
  await page.click('#month-chips [data-month="1"]');
  await expect(page.locator('#month-view')).toContainText('First entry of 2027');
  await expect(page.locator('[data-recon="deposits"]')).toHaveText('$25.00');
  await expect(page.locator('[data-recon="closing"]')).toHaveText('$25.00');
  await page.click('[data-tab="annual"]');
  await expect(page.locator('#annual-table')).toContainText('25.00');
  await expect(page.locator('#annual-check')).not.toHaveClass(/warn/);     // the workbook figures and the page's own agree
});

test('switching years with the clean workbook: each year keeps its own rows, and nothing crosses over', async ({ page }) => {
  await openClean(page);
  await addFirst(page);
  await expect(page.locator('#save-state')).toHaveAttribute('data-state', 'saved');
  const writes2027 = await writeCount(page, 2027);
  await page.click('#btn-change-year');
  await chooseYear(page, 2026);
  await ledgerShown(page, 2026);
  await expect(page.locator('#txn-table tbody tr[data-id]')).toHaveCount(12);
  await expect(page.locator('#txn-table')).not.toContainText('First entry of 2027');
  expect(await writeCount(page, 2026), 'the 2027 entry wrote nothing to 2026').toBe(0);
  expect((await logRows(page, 2026)).some(r => r[6] === 'First entry of 2027')).toBe(false);
  await page.click('[data-tab="settings"]');
  await expect(page.locator('#balance-note')).toBeHidden();                 // 2026 has a balance
  await expect(page.locator('#settings-form [name=priorYearBalance]')).toHaveValue('5000.00');
  await page.click('#btn-change-year');
  await chooseYear(page, 2027);
  await expect(page.locator('#txn-table tbody tr[data-id]')).toHaveCount(1);
  expect(await writeCount(page, 2027), 'reopening 2027 wrote nothing more').toBe(writes2027);
});

test('the clean workbook is refused when its own year cell does not say 2027, and nothing is written to repair it', async ({ page }) => {
  await page.addInitScript(TWO_YEARS);
  await page.addInitScript(CLEAN_2027);
  await page.goto('/ledger.html');
  await signIn(page);
  await page.evaluate(() => window.__tpahaMocks[2027].setWorkbookYear(2026));
  await chooseYear(page, 2027);
  await expect(page.locator('#access-error')).toContainText(/says it is for 2026/);
  await expect(page.locator('#txn-table, #entry-form')).toHaveCount(0);
  expect(await writeCount(page, 2027)).toBe(0);
  expect(await requestCount(page, 2026), 'and 2026 was not opened instead').toBe(0);
});
