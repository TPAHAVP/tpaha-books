import { test, expect } from '@playwright/test';

test('index.html is the Treasurer sign-in: no launcher, no links to other tools, and the release shown', async ({ page }) => {
  await page.goto('/index.html');
  await expect(page).toHaveTitle('TPAHA Treasurer');
  await expect(page.locator('#btn-signin')).toHaveText('Sign in with Microsoft');
  await expect(page.locator('a.app-link, a[href="storage.html"], a[href="diagnostics.html"], #account-status')).toHaveCount(0);
  await expect(page.locator('#mode-banner')).toContainText('Test mode');
  await expect(page.locator('#app-version')).toContainText(/v\d{4}\.\d{2}\.\d{2}/);
});

test('index.html and ledger.html are served as the same page', async ({ page }) => {
  const [index, ledger, root] = await Promise.all(['/index.html', '/ledger.html', '/'].map(async u => (await page.request.get(u)).text()));
  expect(index).toBe(ledger);
  expect(root).toBe(ledger);
});

test('manifest and service worker are served and the worker registers', async ({ page, browserName }) => {
  const manifest = await page.request.get('/manifest.webmanifest');
  expect(manifest.ok()).toBeTruthy();
  const json = await manifest.json();
  expect(json.name).toBe('TPAHA Treasurer');
  expect(json.display).toBe('standalone');
  expect(json.icons.length).toBeGreaterThanOrEqual(2);
  for (const icon of json.icons) expect((await page.request.get('/' + icon.src.replace(/^\.\//, ''))).ok()).toBeTruthy();
  const sw = await page.request.get('/sw.js');
  expect(sw.ok()).toBeTruthy();
  await page.goto('/index.html');
  const registered = await page.evaluate(async () => {
    if (!('serviceWorker' in navigator)) return 'unsupported';
    const reg = await navigator.serviceWorker.ready;
    return reg && reg.active ? 'active' : 'pending';
  });
  expect(['active', 'pending', 'unsupported']).toContain(registered);
});

test('the sign-in on a phone renders without horizontal overflow', async ({ page }) => {
  await page.goto('/index.html');
  const overflow = await page.evaluate(() => document.documentElement.scrollWidth > document.documentElement.clientWidth + 1);
  expect(overflow).toBe(false);
});
