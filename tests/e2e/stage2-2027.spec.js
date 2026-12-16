// Stage 2: 2027 Financials switched on. TEST MODE only: locally served pages now have the released shape, both
// years open by default, each behind its own in-memory sample workbook with made-up figures. The 2027 sample used
// here has the shape of the finished TPAHA_2027.xlsx (no rows, blank balance). A test that needs the earlier
// shape (2027 listed but disabled) switches it off for its own tab. No real workbook is contacted.
import { test, expect } from '@playwright/test';
import { YEAR_2027_OFF, signIn, chooseYear, ledgerShown, writeCount, requestCount } from './helpers.js';

const CLEAN_2027 = () => { try { sessionStorage.setItem('tpaha:test-2027-clean', '1'); } catch { /* ignore */ } };
const logRows = (page, year) => page.evaluate(y => window.__tpahaMocks[y].table('LOG_Table').rows, year);
const itemsAsked = (page, year) => page.evaluate(y => [...new Set(window.__tpahaMocks[y].log.map(e => (/\/items\/([^/?]+)/.exec(e.url) || [])[1]).filter(Boolean))], year);
const recoveryKeys = page => page.evaluate(() => Object.keys(localStorage).filter(k => /draft|incident|formatting/i.test(k)));
async function start(page) {
  await page.addInitScript(CLEAN_2027);
  await page.goto('/ledger.html');
  await signIn(page);
}
const fill = async (page, { date, amount, description }) => {
  await page.fill('#entry-form [name=date]', date);
  await page.selectOption('#entry-form [name=type]', 'Deposit');
  await page.selectOption('#entry-form [name=category]', 'Membership');
  await page.fill('#entry-form [name=amount]', amount);
  await page.fill('#entry-form [name=description]', description);
};

test('as released: both years can be opened from the year list, and neither says "Coming soon"', async ({ page }) => {
  await start(page);
  for (const year of [2026, 2027]) {
    const button = page.locator(`#year-picker [data-year="${year}"]`);
    await expect(button).toBeEnabled();
    await expect(button).toContainText(`${year} Financials`);
    await expect(button).toContainText('Open');
  }
  await expect(page.locator('#year-picker')).not.toContainText('Coming soon');
  expect(await requestCount(page, 2026), 'nothing is read before a year is chosen').toBe(0);
  expect(await requestCount(page, 2027)).toBe(0);
});

test('each year opens its own workbook and only that one', async ({ page }) => {
  await start(page);
  await chooseYear(page, 2027);
  await expect(page.locator('#year-label')).toHaveText('2027 Financials');
  await expect(page.locator('#list-summary')).toContainText('0 of 0 transactions');
  expect(await itemsAsked(page, 2027)).toEqual(['TEST-2027']);
  expect(await requestCount(page, 2026), 'opening 2027 asked nothing of the 2026 workbook').toBe(0);
  expect(await writeCount(page, 2027), 'opening the empty year wrote nothing').toBe(0);
  await page.click('[data-tab="settings"]');
  await expect(page.locator('#workbook-info')).toContainText('TPAHA_2027 (test).xlsx');
  await expect(page.locator('#balance-note')).toContainText(/has not been entered/i);
  await expect(page.locator('#settings-form [name=priorYearBalance]')).toHaveValue('');

  const asked2027 = await requestCount(page, 2027);
  await page.click('#btn-change-year');
  await chooseYear(page, 2026);
  await ledgerShown(page, 2026);
  expect(await itemsAsked(page, 2026)).toEqual(['TEST']);
  await page.click('[data-tab="settings"]');
  await expect(page.locator('#workbook-info')).toContainText('TPAHA_2026 (1).xlsx');
  const after = await page.evaluate(() => window.__tpahaMocks[2027].log.filter(e => !/closeSession/.test(e.url)).length);
  expect(after, 'opening 2026 asked nothing more of the 2027 workbook').toBeLessThanOrEqual(asked2027);
});

test('the first 2027 entry is #1 with correct month and annual totals, and 2026 is exactly as it was', async ({ page }) => {
  await start(page);
  await chooseYear(page, 2026);
  await ledgerShown(page, 2026);
  const before2026 = JSON.stringify(await logRows(page, 2026));
  await page.click('#btn-change-year');
  await chooseYear(page, 2027);
  await expect(page.locator('#list-summary')).toContainText('0 of 0 transactions');

  await fill(page, { date: '2027-03-09', amount: '40.00', description: 'Stage two first entry' });
  await page.click('#btn-submit');
  await expect(page.locator('#save-state')).toHaveAttribute('data-state', 'saved');
  await expect(page.locator('#save-state')).toContainText('#1');
  await expect(page.locator('#txn-table tbody tr[data-id]')).toHaveCount(1);
  await page.click('[data-tab="months"]');
  await page.click('#month-chips [data-month="3"]');
  await expect(page.locator('[data-recon="deposits"]')).toHaveText('$40.00');
  await expect(page.locator('[data-recon="closing"]')).toHaveText('$40.00');
  await page.click('#month-chips [data-month="2"]');
  await expect(page.locator('[data-recon="deposits"]')).toHaveText('$0.00');
  await page.click('[data-tab="annual"]');
  await expect(page.locator('#annual-table')).toContainText('40.00');
  await expect(page.locator('#annual-check')).not.toHaveClass(/warn/);
  await expect(page.locator('#annual-view [data-note="opening-blank"]')).toBeVisible();   // still "not entered": the page never fills it in

  await page.click('#btn-change-year');
  await chooseYear(page, 2026);
  await ledgerShown(page, 2026);
  await expect(page.locator('#txn-table tbody tr[data-id]')).toHaveCount(12);
  await expect(page.locator('#txn-table')).not.toContainText('Stage two first entry');
  expect(JSON.stringify(await logRows(page, 2026)), 'the 2026 transaction table is unchanged').toBe(before2026);
  expect(await writeCount(page, 2026)).toBe(0);
  await page.click('[data-tab="annual"]');
  await expect(page.locator('#annual-check')).not.toHaveClass(/warn/);
  await expect(page.locator('#annual-view [data-note="opening-blank"]')).toHaveCount(0);
});

test('unfinished text typed in one year is not offered in the other, and comes back in its own', async ({ page }) => {
  await start(page);
  await chooseYear(page, 2027);
  await expect(page.locator('#list-summary')).toContainText('0 of 0 transactions');
  await fill(page, { date: '2027-02-02', amount: '12.00', description: 'Only for 2027' });
  await expect.poll(() => recoveryKeys(page)).not.toHaveLength(0);
  await page.click('#btn-change-year');
  await page.click('dialog.confirm .btn-primary');                             // leave the unfinished text where it is
  await chooseYear(page, 2026);
  await ledgerShown(page, 2026);
  await expect(page.locator('#entry-form [name=description]')).toHaveValue('');
  await expect(page.locator('#entry-form [name=amount]')).toHaveValue('');
  expect(await writeCount(page, 2026)).toBe(0);
  await page.click('#btn-change-year');
  await chooseYear(page, 2027);
  await expect(page.locator('#year-label')).toHaveText('2027 Financials');
  await expect(page.locator('#entry-form [name=description]')).toHaveValue('Only for 2027');
  expect(await writeCount(page, 2027), 'a draft is never saved by itself').toBe(0);
});

test('a year that is still switched off stays "Coming soon" and opens nothing', async ({ page }) => {
  await page.addInitScript(YEAR_2027_OFF);
  await page.goto('/ledger.html');
  await signIn(page);
  const y27 = page.locator('#year-picker [data-year="2027"]');
  await expect(y27).toBeDisabled();
  await expect(y27).toContainText('Coming soon');
  await page.evaluate(() => window.__tpahaOpenYear(2027));
  await expect(page.locator('#year-unavailable')).toContainText('2027 Financials is unavailable');
  expect(await requestCount(page, 2026), '2026 was not opened in its place').toBe(0);
  expect(await requestCount(page, 2027)).toBe(0);
});
