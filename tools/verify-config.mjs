// Checks site/js/config.js against the Entra app registration, without contacting Microsoft and without
// touching a workbook. Run it after any change to the configuration or to js/auth.js:
//
//   npm run verify:config
//
// What it cannot do: prove that the registration in Entra still matches these values, that consent is still
// granted, or that an assigned account can sign in. Those are Checkpoint 2 checks against the real service.
import { readFileSync, readdirSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const configUrl = new URL('../site/js/config.js', import.meta.url).href;

// The registration as Cody completed it on 2026-09-11. Change these only alongside a real registration change.
const EXPECTED = {
  clientId: '6c5bf2f8-a50c-4908-ba93-535816364785',
  tenantId: 'ef5ad4e3-2b18-4542-8fd2-ed7212cbcc93',
  site: 'https://tpahavp.github.io/tpaha-books/',
  // Delegated scopes. Files.ReadWrite.All since 2026-11-05: the pinned workbook lives in another member's OneDrive
  // and is addressed by drive id, which Microsoft's permissions reference puts under "all files the signed-in user
  // can access" (Files.ReadWrite.All), not "the signed-in user's files" (Files.ReadWrite).
  scopes: ['Files.ReadWrite.All', 'User.Read'],
  // The club's treasurer workbook, pinned 2026-11-03. Change these only when the club moves to another file.
  ledger: {
    name: 'TPAHA_2026.xlsx',
    driveId: 'b!O4R42hSWcEGFTomb8sxHJ9A0OrJC045NrcKyGO_FkY9O3XaCxPiCSKILopSmUmlS',
    itemId: '01WV6K6T2HOQUUIGZNTRFZ7PF7IDDUKMEM',
  },
  // The 2027 workbook, pinned at its activation. Ids as Microsoft reports them for Financial Records/TPAHA_2027.xlsx.
  ledger2027: {
    name: 'TPAHA_2027.xlsx',
    driveId: 'b!O4R42hSWcEGFTomb8sxHJ9A0OrJC045NrcKyGO_FkY9O3XaCxPiCSKILopSmUmlS',
    itemId: '01WV6K6T2TLSIYZLVCXZDYWDW3KJESRJXB',
  },
  year2027Release: '2026.12.16',       // appVersion of the release that switched 2027 on; later releases must not be earlier
  firstPinnedVersion: '2026.11.03',   // appVersion of the release that pinned the workbook; later releases must be later
  treasurerRelease: '2026.12.13',     // appVersion of the release that made the site the Treasurer (one way in, lock, year table)
};
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;

const results = [];
const check = (name, ok, detail = '') => results.push({ name, ok, detail });
/** Loads the config as a page served from `hostname` would see it. */
const asServedFrom = async hostname => {
  globalThis.location = { hostname, href: `https://${hostname}/tpaha-books/ledger.html` };
  const { CONFIG } = await import(`${configUrl}?h=${encodeURIComponent(hostname)}`);
  return CONFIG;
};

const live = await asServedFrom(new URL(EXPECTED.site).hostname);
check('Client id is a well-formed GUID and matches the registration', GUID.test(live.clientId) && live.clientId === EXPECTED.clientId, live.clientId);
check('Tenant id is a well-formed GUID and matches the directory', GUID.test(live.tenantId) && live.tenantId === EXPECTED.tenantId, live.tenantId);
check('The two ids are different values', live.clientId !== live.tenantId);

// The host rule is a DENYLIST of local addresses, not an allowlist of the published one. Local hostnames get
// blank ids so the tests and local development stay offline; every other hostname gets the ids, including a LAN
// address or a fork published elsewhere. What confines a real sign-in to the published site is the single SPA
// redirect URI in the registration, checked by Microsoft before any token is issued, plus assignment being
// required. These checks assert that shape rather than a prettier one.
for (const host of ['localhost', '127.0.0.1', '::1', '']) {
  const c = await asServedFrom(host);
  check(`Served from "${host}": test mode, no Microsoft sign-in`, c.clientId === '' && c.tenantId === '', `clientId="${c.clientId}"`);
}
for (const host of [new URL(EXPECTED.site).hostname, 'books.tpaha.ca', '192.168.1.50', 'someone-else.github.io']) {
  const c = await asServedFrom(host);
  check(`Served from "${host}": carries the ids (every non-local hostname does)`, c.clientId === EXPECTED.clientId);
}

// The redirect URI the app actually sends is derived in js/auth.js as new URL('./', location.href).
for (const page of ['index.html', 'ledger.html', 'diagnostics.html', 'storage.html']) {
  const derived = new URL('./', `${EXPECTED.site}${page}`).href;
  check(`Redirect URI derived from ${page} equals the registered SPA redirect`, derived === EXPECTED.site, derived);
}

const auth = readFileSync(join(root, 'site/js/auth.js'), 'utf8');
const scopes = /const SCOPES = \[([^\]]*)\]/.exec(auth)[1].replace(/['\s]/g, '').split(',').sort();
check('Requests exactly the consented delegated scopes', JSON.stringify(scopes) === JSON.stringify([...EXPECTED.scopes].sort()), scopes.join(', '));
check("Requests Files.ReadWrite.All, the delegated scope that reaches a workbook in another member's drive", scopes.includes('Files.ReadWrite.All'));
check('Does not request the narrower Files.ReadWrite alongside it', !scopes.includes('Files.ReadWrite') && !scopes.includes('Files.Read'));
check('Authority is the single tenant, not /common or /organizations', auth.includes('login.microsoftonline.com/${config.tenantId'));
check('Sign-in is redirect-based, so no implicit-grant or popup token flow is needed', auth.includes('loginRedirect') && !auth.includes('loginPopup'));

// Nothing secret may ever appear in the published site.
const secretish = /client[_-]?secret|certificate_thumbprint|BEGIN (RSA |EC )?PRIVATE KEY/i;
const leaks = [];
const walk = dir => {
  for (const f of readdirSync(join(root, dir), { withFileTypes: true })) {
    const rel = `${dir}/${f.name}`;
    if (f.isDirectory()) { if (f.name !== 'vendor') walk(rel); continue; }
    if (!/\.(js|html|json|css|webmanifest)$/.test(f.name)) continue;
    if (secretish.test(readFileSync(join(root, rel), 'utf8'))) leaks.push(rel);
  }
};
walk('site');
check('No client secret, certificate or private key anywhere in the published site', leaks.length === 0, leaks.join(', '));

// FINANCIAL YEARS. One table says which workbook each year opens. 2026 is the pinned club workbook, unchanged;
// 2027 is the pinned 2027 workbook, switched on at its activation. Locally served pages (test mode) get made-up ids and in-memory
// samples, so the automated tests never touch a real file.
const { resolveYear, listYears } = await import(new URL('../site/js/workbook/locate.js', import.meta.url).href);
const years = live.years || [];
const y26 = resolveYear(live, 2026);
check('2026 is enabled and opens the pinned club workbook by name', y26.ok && y26.workbook.name === EXPECTED.ledger.name, y26.ok ? y26.workbook.name : y26.reason);
check('The 2026 drive id is the expected one, unchanged', y26.ok && y26.workbook.driveId === EXPECTED.ledger.driveId && /^b![A-Za-z0-9_-]{20,}$/.test(y26.workbook.driveId));
check('The 2026 item id is the expected one, unchanged', y26.ok && y26.workbook.itemId === EXPECTED.ledger.itemId && /^[0-9A-Z]{20,}$/.test(y26.workbook.itemId));
const e27 = years.find(e => Number(e.year) === 2027);
const y27 = resolveYear(live, 2027);
check('2027 is enabled and opens the pinned 2027 workbook by its exact name', Boolean(e27) && e27.enabled === true && y27.ok && y27.workbook.name === EXPECTED.ledger2027.name && y27.workbook.name === 'TPAHA_2027.xlsx', y27.ok ? y27.workbook.name : y27.reason);
check('The 2027 drive id is the expected one and has the form Microsoft gives a drive id (not a placeholder, a link or a path)', y27.ok && y27.workbook.driveId === EXPECTED.ledger2027.driveId && /^b![A-Za-z0-9_-]{20,}$/.test(y27.workbook.driveId));
check('The 2027 item id is the expected one and has the form Microsoft gives an item id (not a placeholder, a link or a path)', y27.ok && y27.workbook.itemId === EXPECTED.ledger2027.itemId && /^[0-9A-Z]{20,}$/.test(y27.workbook.itemId));
check('The 2027 workbook is a different file from the 2026 workbook', y27.ok && y27.workbook.itemId !== EXPECTED.ledger.itemId);
check('Exactly the years 2026 and 2027 are offered, both available', JSON.stringify(listYears(live).map(y => [y.year, y.available, y.note])) === JSON.stringify([[2026, true, ''], [2027, true, '']]), JSON.stringify(listYears(live).map(y => [y.year, y.available])));
check('This release is not earlier than the one that switched 2027 on', live.appVersion >= EXPECTED.year2027Release, live.appVersion);
const yearNumbers = years.map(e => Number(e.year));
const idPairs = years.filter(e => e.workbook && e.workbook.driveId && e.workbook.itemId).map(e => `${e.workbook.driveId}!${e.workbook.itemId}`);
check('No year is listed twice and no two years share a workbook', new Set(yearNumbers).size === yearNumbers.length && new Set(idPairs).size === idPairs.length);
check('An unknown year resolves to nothing (no fallback to another year)', resolveYear(live, 2031).ok === false && resolveYear(live, 2031).workbook === undefined && resolveYear(live, '').ok === false);
check('Every enabled year is fully configured (name and both ids)', years.filter(e => e.enabled === true).every(e => resolveYear(live, e.year).ok));
check('There is no second place that names a ledger workbook', live.workbooks.ledger === undefined);
for (const host of ['localhost', '127.0.0.1']) {
  const c = await asServedFrom(host);
  const ids = (c.years || []).map(e => `${e.workbook.driveId}|${e.workbook.itemId}`).join(' ');
  check(`Served from "${host}": the year table carries no Microsoft file id (in-memory samples only)`, !ids.includes(EXPECTED.ledger.driveId) && !ids.includes(EXPECTED.ledger.itemId) && !ids.includes(EXPECTED.ledger2027.itemId) && (c.years || []).every(e => e.workbook.driveId === '' || e.workbook.driveId === 'TEST'), ids);
  check(`Served from "${host}": both years are on, as published, each with its own made-up sample id`, JSON.stringify((c.years || []).map(e => [Number(e.year), e.enabled, e.workbook.itemId])) === JSON.stringify([[2026, true, 'TEST'], [2027, true, 'TEST-2027']]));
}
check('The ledger page has no workbook picker', live.allowWorkbookPicker === false);
check('The Winter Storage workbook stays unpinned (out of scope)', live.workbooks.storage.driveId === '' && live.workbooks.storage.itemId === '');
const read = rel => readFileSync(join(root, rel), 'utf8');
const ledgerApp = read('site/js/ledger/app.js');
const ledgerHtml = read('site/ledger.html');
check('The ledger page neither searches OneDrive nor remembers a chosen workbook', !/findCandidates|rememberWorkbook|recallWorkbook\(/.test(ledgerApp) && ledgerApp.includes('startupWorkbook('));
check('The ledger page has no "choose a different workbook" control', !ledgerHtml.includes('btn-change-workbook'));
check('The ledger ties every opened year to its own year cell', ledgerApp.includes('new LedgerWorkbook(state.client, { expectedYear: pick.year })'));
check('The ledger page takes no year, file or id from the address', !/URLSearchParams|searchParams|location\.(search|hash)\.(slice|substr|split|match|replace)|decodeURIComponent\(location/.test(ledgerApp));

// ONE WAY IN. The site root, index.html, ledger.html and the saved icon are one page.
check('index.html and ledger.html are the same file, byte for byte', readFileSync(join(root, 'site/index.html')).equals(readFileSync(join(root, 'site/ledger.html'))));
check('The Treasurer page is titled "TPAHA Treasurer"', /<title>TPAHA Treasurer<\/title>/.test(ledgerHtml) && live.siteName === 'TPAHA Treasurer');
const beforeTemplate = ledgerHtml.slice(0, ledgerHtml.indexOf('<template'));
check('Before sign-in the page holds no link to Winter Storage or Diagnostics and no ledger markup', ledgerHtml.includes('<template id="ledger-template">') && !/storage\.html|diagnostics\.html|txn-table|entry-form|year-option/.test(beforeTemplate));
check('The Treasurer has no sign-out control and never calls a Microsoft sign-out', !/btn-signout|btn-access-signout|Sign out/.test(ledgerHtml) && !/signOut\(|logoutRedirect|logoutPopup|clearDraftsForAccount/.test(ledgerApp));
check('The published ledger script imports no test stand-in statically (they load only when served locally)', !/^import [^\n]*(mock-auth|test-env|mock-excel|sample-workbook)/m.test(ledgerApp) && ledgerApp.includes("import('../treasurer/mock-auth.js')"));
const manifest = JSON.parse(read('site/manifest.webmanifest'));
check('The installed icon opens the Treasurer (manifest start_url ./index.html, name TPAHA Treasurer)', manifest.start_url === './index.html' && manifest.scope === './' && manifest.name === 'TPAHA Treasurer');
check('Winter Storage and Diagnostics are still published at their own addresses', ['site/storage.html', 'site/diagnostics.html'].every(f => read(f).includes('<h1>')));

// ACCESS ENDS WHEN THE MEMBER LEAVES.
check('The sign-in is kept in the tab (sessionStorage), never in the browser profile', /cacheLocation: 'sessionStorage'/.test(auth) && !/cacheLocation: 'localStorage'/.test(auth));
check('The Treasurer asks Microsoft for a fresh login every time (prompt=login)', /loginRedirect\(\{ scopes: SCOPES, prompt: 'login'/.test(auth));
check('The callback is handled where it lands, with no second navigation (no redirect loop)', auth.includes('handleRedirectPromise({ navigateToLoginRequestUrl: false })'));
check('The Treasurer signs in through treasurer mode (an interactive answer only)', ledgerApp.includes('initAuth(CONFIG, { treasurer: true })'));
check('The inactivity limit is 15 minutes', live.security && live.security.idleLimitMinutes === 15, String(live.security && live.security.idleLimitMinutes));
check('The lock is in memory only: the ledger script stores no sign-in or year flag', !/(local|session)Storage\.setItem\(/.test(ledgerApp));

// RELEASE. Every page names the release it belongs to, so a device still running an earlier release's cached
// scripts replaces them before it runs the new page.
for (const page of ['index.html', 'ledger.html', 'storage.html', 'diagnostics.html']) {
  const m = /<script src="js\/upgrade\.js" data-release="([^"]+)" data-modules="([^"]+)"><\/script>/.exec(read(`site/${page}`));
  check(`${page} loads its scripts through the release check, for this release`, Boolean(m) && m[1] === live.appVersion && !/<script type="module"/.test(read(`site/${page}`)), m ? m[1] : 'no upgrade.js tag');
}
check('appVersion is a dated release value at or after the Treasurer release, so phones refresh their cached files', /^\d{4}\.\d{2}\.\d{2}$/.test(live.appVersion) && live.appVersion >= EXPECTED.treasurerRelease, live.appVersion);
check('Pilot writer model is single-writer', live.pilot.writerModel === 'single');

const failed = results.filter(r => !r.ok);
for (const r of results) console.log(`${r.ok ? 'ok  ' : 'FAIL'}  ${r.name}${r.detail ? `  [${r.detail}]` : ''}`);
console.log(`\n${results.length - failed.length} passed, ${failed.length} failed`);
process.exit(failed.length ? 1 : 0);
