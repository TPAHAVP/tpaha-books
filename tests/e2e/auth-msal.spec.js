// The sign-in wrapper (site/js/auth.js) driven through the REAL vendored MSAL build, in a real browser, with
// Microsoft faked. Every request that would leave localhost is intercepted here: the authorize page and the
// token endpoint are answered by this file with made-up values, and anything else is refused and reported.
// No Microsoft account, no Microsoft server, no real token.
//
// The unit tests (tests/unit/auth.test.js) use a stand-in for MSAL, so they cannot show that the options this
// site passes mean to the real library what the site assumes. This file can: the redirect it builds, where it
// keeps its state, what a returning callback produces, and what lock() leaves behind.
//
// What it still cannot show: that the Entra registration accepts the request, that consent and assignment are
// in order, or how the real Microsoft pages behave. Those need the published site (see the completion report).
import { test, expect } from '@playwright/test';

const CLIENT = '11111111-aaaa-4bbb-8ccc-222222222222';     // made up: not the TPAHA registration
const TENANT = '99999999-dddd-4eee-8fff-000000000000';     // made up: not the TPAHA directory
const b64url = s => Buffer.from(s, 'utf8').toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const CLIENT_INFO = b64url(JSON.stringify({ uid: 'oid-1', utid: TENANT }));
const idToken = nonce => {
  const now = Math.floor(Date.now() / 1000);
  const claims = { aud: CLIENT, iss: `https://login.microsoftonline.com/${TENANT}/v2.0`, iat: now, nbf: now, exp: now + 3600, name: 'Pat Sample', preferred_username: 'pat@example.org', oid: 'oid-1', tid: TENANT, sub: 'sub-1', ver: '2.0', nonce };
  return `${b64url(JSON.stringify({ alg: 'none', typ: 'JWT' }))}.${b64url(JSON.stringify(claims))}.c2ln`;
};

/** Intercepts everything: a bare page with only MSAL at the site root, a fake Microsoft, and nothing else off-site. */
async function fakeMicrosoft(context, baseURL) {
  const origin = new URL(baseURL).origin;
  const seen = { authorize: [], token: [], refused: [], nonce: null };
  await context.route('**/*', async route => {
    const req = route.request();
    const url = new URL(req.url());
    if (url.origin === origin) {
      // The registered callback address is the site root. Served bare here, so the test drives auth.js itself.
      if (url.pathname === '/' || url.pathname === '/blank.html') return route.fulfill({ contentType: 'text/html', body: '<!doctype html><title>auth test</title><script src="vendor/msal-browser.min.js"></script>' });
      return route.continue();
    }
    if (url.hostname === 'login.microsoftonline.com' && /\/oauth2\/v2\.0\/authorize$/.test(url.pathname)) {
      seen.authorize.push(url);
      seen.nonce = url.searchParams.get('nonce');
      return route.fulfill({ contentType: 'text/html', body: '<!doctype html><title>fake Microsoft sign-in</title><p>fake</p>' });
    }
    if (url.hostname === 'login.microsoftonline.com' && /\/oauth2\/v2\.0\/token$/.test(url.pathname)) {
      seen.token.push(req.postData() || '');
      return route.fulfill({ contentType: 'application/json', headers: { 'Access-Control-Allow-Origin': '*' }, body: JSON.stringify({ token_type: 'Bearer', scope: 'Files.ReadWrite.All User.Read openid profile', expires_in: 3600, ext_expires_in: 3600, access_token: 'fake-access-token', refresh_token: 'fake-refresh-token', id_token: idToken(seen.nonce), client_info: CLIENT_INFO }) });
    }
    seen.refused.push(req.url());
    return route.abort();
  });
  return seen;
}
const start = (page, { treasurer = true } = {}) => page.evaluate(async ([clientId, tenantId, t]) => {
  const { initAuth } = await import('/js/auth.js');
  window.__auth = await initAuth({ clientId, tenantId }, t ? { treasurer: true } : {});
  return { account: window.__auth.account, redirect: window.__auth.redirect || null, navigating: Boolean(window.__auth.navigating) };
}, [CLIENT, TENANT, treasurer]);
const msalKeys = (page, area) => page.evaluate(([a, c, t]) => Object.keys(window[a]).filter(k => !k.startsWith('tpaha:') && (k.startsWith('msal') || k.includes(c) || k.includes(t))), [area, CLIENT, TENANT]);
const tokenOrError = page => page.evaluate(() => window.__auth.getToken().then(t => ({ token: t }), e => ({ signInRequired: Boolean(e.signInRequired), message: e.message })));
/** Starts the redirect and returns the address the page was sent to. */
async function leaveForMicrosoft(page, seen) {
  const before = seen.authorize.length;
  await page.evaluate(() => { window.__auth.signIn(); });
  await page.waitForURL(/login\.microsoftonline\.com/);
  expect(seen.authorize.length).toBe(before + 1);
  return seen.authorize[before];
}

test('real MSAL: the Treasurer sign-in is a fresh-login redirect to the single tenant, returning to the site root, with its state kept in the tab', async ({ page, context, baseURL }) => {
  const seen = await fakeMicrosoft(context, baseURL);
  await page.goto('/blank.html');                       // any page of the site: the callback still goes to the root
  await page.evaluate(() => localStorage.setItem('tpaha:draft:v3:keep', 'a draft'));
  const first = await start(page);
  expect(first.account).toBeNull();
  expect(first.redirect.attempted).toBe(false);
  const authorize = await leaveForMicrosoft(page, seen);
  expect(authorize.pathname).toBe(`/${TENANT}/oauth2/v2.0/authorize`);
  const q = authorize.searchParams;
  expect(q.get('client_id')).toBe(CLIENT);
  expect(q.get('redirect_uri')).toBe(new URL('/', baseURL).href);
  expect(q.get('prompt')).toBe('login');
  expect(q.get('response_type')).toBe('code');
  expect(q.get('code_challenge_method')).toBe('S256');
  expect(q.get('code_challenge')).toBeTruthy();
  const scopes = q.get('scope').split(' ');
  for (const s of ['Files.ReadWrite.All', 'User.Read', 'openid', 'profile']) expect(scopes).toContain(s);
  expect(scopes).not.toContain('Files.ReadWrite');
  expect(seen.refused, 'nothing else left localhost').toEqual([]);
});

test('real MSAL: a completed sign-in unlocks that document only; a reload finds the cached account and still starts signed out; lock() forgets the tab', async ({ page, context, baseURL }) => {
  const seen = await fakeMicrosoft(context, baseURL);
  await page.goto('/blank.html');
  await page.evaluate(() => localStorage.setItem('tpaha:draft:v3:keep', 'a draft'));
  await start(page);
  const authorize = await leaveForMicrosoft(page, seen);
  // Microsoft answers at the registered root.
  await page.goto(`/#code=FAKE-CODE&client_info=${CLIENT_INFO}&state=${encodeURIComponent(authorize.searchParams.get('state'))}&session_state=fake`);
  const back = await start(page);
  expect(back.redirect.error).toBeNull();
  expect(back.redirect.attempted).toBe(true);
  expect(back.account).toMatchObject({ username: 'pat@example.org', name: 'Pat Sample', tenantId: TENANT });
  expect(seen.token).toHaveLength(1);
  expect(seen.token[0]).toContain('code=FAKE-CODE');
  expect(seen.token[0]).toContain('code_verifier=');
  expect(await tokenOrError(page)).toEqual({ token: 'fake-access-token' });      // silently, from the tab's cache
  expect(seen.token).toHaveLength(1);
  expect(new URL(page.url()).pathname, 'no second navigation after the callback').toBe('/');
  // Where the sign-in lives: the tab, never the browser profile.
  expect(await msalKeys(page, 'localStorage')).toEqual([]);
  expect((await msalKeys(page, 'sessionStorage')).length).toBeGreaterThan(0);

  // A reload of the same tab: MSAL still holds the account, and the Treasurer still starts signed out.
  await page.goto('/');
  const reloaded = await start(page);
  expect((await msalKeys(page, 'sessionStorage')).length).toBeGreaterThan(0);
  expect(reloaded.account).toBeNull();
  expect(await tokenOrError(page)).toMatchObject({ signInRequired: true });
  // The other tools, in the same tab, do see that account (their behaviour is unchanged).
  expect((await start(page, { treasurer: false })).account).toMatchObject({ username: 'pat@example.org' });

  // lock(): the tab forgets this app's sign-in; the site's own data stays.
  await start(page);
  await page.evaluate(() => window.__auth.lock());
  expect(await msalKeys(page, 'sessionStorage')).toEqual([]);
  expect(await page.evaluate(() => localStorage.getItem('tpaha:draft:v3:keep'))).toBe('a draft');
  expect((await start(page, { treasurer: false })).account).toBeNull();
  expect(seen.refused, 'nothing else left localhost').toEqual([]);
});

test('real MSAL: a cancelled sign-in comes back as "cancelled", signed out, and a new sign-in can start at once', async ({ page, context, baseURL }) => {
  const seen = await fakeMicrosoft(context, baseURL);
  await page.goto('/blank.html');
  await start(page);
  const authorize = await leaveForMicrosoft(page, seen);
  await page.goto(`/#error=access_denied&error_subcode=cancel&error_description=${encodeURIComponent('The user cancelled the sign-in.')}&state=${encodeURIComponent(authorize.searchParams.get('state'))}`);
  const back = await start(page);
  expect(back.account).toBeNull();
  expect(back.redirect.attempted).toBe(true);
  expect(back.redirect.error).toMatchObject({ cancelled: true });
  await leaveForMicrosoft(page, seen);                   // not stuck "in progress"
  expect(seen.token).toHaveLength(0);
});

test('real MSAL: an old or foreign callback address signs nobody in and does not block the next sign-in', async ({ page, context, baseURL }) => {
  const seen = await fakeMicrosoft(context, baseURL);
  await page.goto(`/#code=STALE&client_info=${CLIENT_INFO}&state=not-a-state-this-tab-started`);
  const stale = await start(page);
  expect(stale.account).toBeNull();
  expect(stale.redirect.attempted).toBe(true);
  expect(seen.token, 'a code this tab did not ask for is never redeemed').toHaveLength(0);
  await leaveForMicrosoft(page, seen);
  expect(seen.refused).toEqual([]);
});

test('real MSAL: a Diagnostics sign-in returns through the root and is handed back; the Treasurer itself stays locked', async ({ page, context, baseURL }) => {
  const seen = await fakeMicrosoft(context, baseURL);
  await page.goto('/blank.html');
  // Diagnostics starts a sign-in (its page name is what the wrapper records; here the test page stands in for it).
  await page.evaluate(() => sessionStorage.setItem('tpaha:auth:return-to', 'diagnostics.html'));
  await page.evaluate(async ([clientId, tenantId]) => {
    const { initAuth } = await import('/js/auth.js');
    const auth = await initAuth({ clientId, tenantId });
    sessionStorage.setItem('tpaha:auth:return-to', 'diagnostics.html');
    auth.signIn();
  }, [CLIENT, TENANT]);
  await page.waitForURL(/login\.microsoftonline\.com/);
  const authorize = seen.authorize[0];
  expect(authorize.searchParams.get('prompt')).toBe('select_account');
  await page.evaluate(() => sessionStorage.setItem('tpaha:auth:return-to', 'diagnostics.html')).catch(() => {});   // other origin: ignored
  await page.goto(`/#code=FAKE-CODE&client_info=${CLIENT_INFO}&state=${encodeURIComponent(authorize.searchParams.get('state'))}`);
  // The root (the Treasurer) handles the answer and hands it back.
  const handled = page.evaluate(async ([clientId, tenantId]) => {
    const { initAuth } = await import('/js/auth.js');
    const auth = await initAuth({ clientId, tenantId }, { treasurer: true });
    return { navigating: Boolean(auth.navigating), account: auth.account };
  }, [CLIENT, TENANT]).catch(() => ({ navigating: true, account: null }));   // the page may leave before the answer is read
  await page.waitForURL(/\/diagnostics\.html$/);
  expect((await handled).account).toBeNull();
  expect(seen.token).toHaveLength(1);
  // Diagnostics, in test mode on localhost, runs without Microsoft; what matters is that the tab now holds the account.
  expect((await start(page, { treasurer: false })).account).toMatchObject({ username: 'pat@example.org' });
});
