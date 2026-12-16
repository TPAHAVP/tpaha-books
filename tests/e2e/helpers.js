// Shared steps for the browser tests. TEST MODE only: the page is served from localhost, so it signs in a made-up
// account through the mock sign-in (js/treasurer/mock-auth.js) and opens in-memory sample workbooks. Microsoft is
// never contacted.
import { expect } from '@playwright/test';

/** Pilot rule acknowledged once per browser session, so tests are not asked before every Correct/Delete. */
export const ACK = () => { try { sessionStorage.setItem('tpaha:test-writer-ack', '1'); } catch { /* ignore */ } };
/** Since release 2026.12.16 both years are on by default, as published; kept so the two-year tests read as before. */
export const TWO_YEARS = () => { try { sessionStorage.setItem('tpaha:test-two-years', '1'); } catch { /* ignore */ } };
/** Switches 2027 off for this tab: listed, "Coming soon", no workbook. Keeps the disabled-year behaviour tested. */
export const YEAR_2027_OFF = () => { try { sessionStorage.setItem('tpaha:test-2027-disabled', '1'); } catch { /* ignore */ } };

/** The next click on "Sign in with Microsoft" ends this way: { outcome: 'ok' | 'cancel' | 'denied', account: 'a' | 'b' }. */
export async function nextSignIn(page, next) {
  await page.evaluate(n => sessionStorage.setItem('tpaha:mock-auth:next', JSON.stringify(n)), next);
}
/** From the Treasurer sign-in screen to the year picker. */
export async function signIn(page) {
  await expect(page.locator('#btn-signin')).toBeVisible();
  await page.click('#btn-signin');
  await expect(page.locator('#year-picker')).toBeVisible();
}
/** Picks a year on the picker. Does not wait for the ledger: an access error is a valid result. */
export async function chooseYear(page, year = 2026) {
  await page.click(`#year-picker [data-year="${year}"]`);
}
/** After a goto or a reload of the Treasurer: sign in and choose the year (a reload is a new visit). */
export async function enter(page, year = 2026) {
  await signIn(page);
  await chooseYear(page, year);
}
export async function ledgerShown(page, year = 2026) {
  await expect(page.locator('#year-label')).toHaveText(`${year} Financials`);
  await expect(page.locator('#txn-table tbody tr[data-id]').first()).toBeVisible();
}
/** Opens the entry path, signs in, chooses the year and waits for its records. */
export async function openLedger(page, { year = 2026, path = '/ledger.html', ack = true, wait = true } = {}) {
  if (ack) await page.addInitScript(ACK);
  await page.goto(path);
  await signIn(page);
  await chooseYear(page, year);
  if (wait) await ledgerShown(page, year);
}
/** A reload is a new visit: sign in and choose the year again. */
export async function reopenLedger(page, { year = 2026, wait = true } = {}) {
  await page.reload();
  await signIn(page);
  await chooseYear(page, year);
  if (wait) await ledgerShown(page, year);
}
/** Requests the sample workbook of a year has received in this document. */
export const requestCount = (page, year = 2026) => page.evaluate(y => window.__tpahaMocks[y].log.length, year);
/** The same, leaving out the one request that releases the Excel session when a year is closed or the page locks. */
export const ledgerRequestCount = (page, year = 2026) => page.evaluate(y => window.__tpahaMocks[y].log.filter(e => !/closeSession/.test(e.url)).length, year);
/** Counts real page loads of the main frame (not address clean-ups), to prove there is no redirect loop. */
export function countPageLoads(page) {
  const counter = { n: 0 };
  page.on('request', r => { if (r.isNavigationRequest() && r.frame() === page.mainFrame()) counter.n += 1; });
  return counter;
}
/** Requests that would change a workbook (session open/close excluded). */
export const writeCount = (page, year = 2026) => page.evaluate(y => window.__tpahaMocks[y].log.filter(e => e.method !== 'GET' && !/Session/.test(e.url)).length, year);
/** Nothing of a ledger is on the page: no rows, no forms, no report tables. */
export async function expectNoRecords(page) {
  await expect(page.locator('#txn-table, #entry-form, #month-table, #annual-table, #edit-dialog')).toHaveCount(0);
}
export async function expectSignInOnly(page) {
  await expect(page.locator('#btn-signin')).toBeVisible();
  await expect(page.locator('#year-picker')).toHaveCount(0);
  await expectNoRecords(page);
}
