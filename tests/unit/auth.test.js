// Sign-in wrapper (site/js/auth.js) against a stand-in for the vendored MSAL build. No network, no Microsoft.
//
// Treasurer mode: the sign-in state lives in the tab (sessionStorage); the account is handed to the page ONLY
// when Microsoft answered an interactive redirect in this very document. A cached account, the first account
// found, or a silent token never unlocks. Other tools (Diagnostics, Winter Storage) keep their behaviour.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { initAuth } from '../../site/js/auth.js';

const CLIENT = '11111111-aaaa-4bbb-8ccc-222222222222';
const TENANT = '99999999-dddd-4eee-8fff-000000000000';
const CONFIG = { clientId: CLIENT, tenantId: TENANT };
const ROOT = 'https://tpahavp.github.io/tpaha-books/';
const ACCOUNT = { name: 'Pat Treasurer', username: 'pat@example.org', homeAccountId: `oid.${TENANT}`, tenantId: TENANT, localAccountId: 'oid' };

class MemStorage {
  constructor(init = {}) { this.m = new Map(Object.entries(init)); }
  get length() { return this.m.size; }
  key(i) { return [...this.m.keys()][i] ?? null; }
  getItem(k) { return this.m.has(k) ? this.m.get(k) : null; }
  setItem(k, v) { this.m.set(k, String(v)); }
  removeItem(k) { this.m.delete(k); }
}
class InteractionRequiredAuthError extends Error { constructor(code = 'interaction_required') { super(code); this.errorCode = code; } }

function makeEnv({ href = `${ROOT}ledger.html`, redirect = null, redirectError = null, cached = [], silent = async () => ({ accessToken: 'tok-1' }), session = {}, local = {} } = {}) {
  const calls = [];
  const named = name => calls.filter(c => c[0] === name);
  class PublicClientApplication {
    constructor(cfg) { calls.push(['new', cfg]); }
    async initialize() { calls.push(['initialize']); }
    async handleRedirectPromise(o) { calls.push(['handleRedirectPromise', o]); if (redirectError) throw redirectError; return redirect; }
    getActiveAccount() { return cached[0] || null; }
    getAllAccounts() { return cached; }
    setActiveAccount(a) { calls.push(['setActiveAccount', a]); }
    async loginRedirect(r) { calls.push(['loginRedirect', r]); }
    async logoutRedirect(r) { calls.push(['logoutRedirect', r]); }
    async acquireTokenSilent(r) { calls.push(['acquireTokenSilent', r]); return silent(r); }
    async acquireTokenRedirect(r) { calls.push(['acquireTokenRedirect', r]); }
    async clearCache(r) { calls.push(['clearCache', r]); }
  }
  const u = new URL(href);
  const location = { href, hash: u.hash, search: u.search, replace: to => calls.push(['location.replace', to]) };
  const env = { msal: { PublicClientApplication, InteractionRequiredAuthError }, location, sessionStorage: new MemStorage(session), localStorage: new MemStorage(local) };
  return { calls, named, env };
}

// ------------------------------------------------------------------------------------------- treasurer mode
test('treasurer: the sign-in cache is tab-scoped (sessionStorage), single tenant, with the registered root callback', async () => {
  const { env, named } = makeEnv();
  await initAuth(CONFIG, { treasurer: true, env });
  const cfg = named('new')[0][1];
  assert.equal(cfg.cache.cacheLocation, 'sessionStorage');
  assert.equal(cfg.auth.clientId, CLIENT);
  assert.equal(cfg.auth.authority, `https://login.microsoftonline.com/${TENANT}`);
  assert.equal(cfg.auth.redirectUri, ROOT, 'derived from the page, equal to the registered SPA redirect');
});

test('treasurer: the Microsoft redirect is handled exactly once, where it lands, with no further navigation', async () => {
  const { env, named } = makeEnv({ href: `${ROOT}#code=abc&state=xyz`, redirect: { account: ACCOUNT } });
  await initAuth(CONFIG, { treasurer: true, env });
  assert.equal(named('handleRedirectPromise').length, 1);
  assert.equal(named('handleRedirectPromise')[0][1].navigateToLoginRequestUrl, false);
  assert.equal(named('location.replace').length, 0);
});

test('treasurer: an interactive redirect answered in this document hands over its account', async () => {
  const { env } = makeEnv({ href: `${ROOT}#code=abc&state=xyz`, redirect: { account: ACCOUNT } });
  const auth = await initAuth(CONFIG, { treasurer: true, env });
  assert.equal(auth.mode, 'onedrive');
  assert.deepEqual(auth.account, { name: 'Pat Treasurer', username: 'pat@example.org', homeAccountId: `oid.${TENANT}`, tenantId: TENANT, localAccountId: 'oid' });
  assert.equal(auth.redirect.attempted, true);
  assert.equal(auth.redirect.error, null);
});

test('treasurer: a cached account, an active account and the first account found do NOT sign the page in', async () => {
  const { env, named } = makeEnv({ cached: [ACCOUNT] });
  const auth = await initAuth(CONFIG, { treasurer: true, env });
  assert.equal(auth.account, null);
  assert.equal(auth.redirect.attempted, false);
  await assert.rejects(() => auth.getToken(), e => e.signInRequired === true, 'no token without an interactive sign-in');
  assert.equal(named('acquireTokenSilent').length, 0, 'not even a silent attempt');
});

test('treasurer: a cancelled sign-in comes back as "cancelled", signed out, with no loop', async () => {
  const err = Object.assign(new Error('access_denied: AADSTS65004 user declined'), { errorCode: 'access_denied', subError: 'cancel' });
  const { env, named } = makeEnv({ href: `${ROOT}#error=access_denied&error_subcode=cancel&state=xyz`, redirectError: err });
  const auth = await initAuth(CONFIG, { treasurer: true, env });
  assert.equal(auth.account, null);
  assert.equal(auth.redirect.attempted, true);
  assert.equal(auth.redirect.error.cancelled, true);
  assert.equal(named('loginRedirect').length, 0, 'a failed sign-in never starts another by itself');
  assert.equal(named('location.replace').length, 0);
});

test('treasurer: a failed sign-in reports its code, not a token or a hash, and stays signed out', async () => {
  const err = Object.assign(new Error('AADSTS50105: The signed in user is not assigned to a role for the application.'), { errorCode: 'access_denied' });
  const { env } = makeEnv({ href: `${ROOT}#error=access_denied&state=xyz`, redirectError: err, cached: [ACCOUNT] });
  const auth = await initAuth(CONFIG, { treasurer: true, env });
  assert.equal(auth.account, null, 'even with an older account still cached in the tab');
  assert.equal(auth.redirect.error.cancelled, false);
  assert.equal(auth.redirect.error.code, 'access_denied');
  assert.match(auth.redirect.error.message, /AADSTS50105/);
});

test('treasurer: a callback that MSAL cannot match to a request (old link, replayed URL) signs nobody in', async () => {
  const err = Object.assign(new Error('no_cached_authority_error'), { errorCode: 'state_not_found' });
  const { env } = makeEnv({ href: `${ROOT}#code=stale&state=old`, redirectError: err, cached: [ACCOUNT] });
  const auth = await initAuth(CONFIG, { treasurer: true, env });
  assert.equal(auth.account, null);
  assert.equal(auth.redirect.error.code, 'state_not_found');
});

test('treasurer: signIn asks Microsoft for a fresh login (prompt=login) and returns to the registered root', async () => {
  const { env, named } = makeEnv({ session: { 'tpaha:auth:return-to': 'diagnostics.html' } });
  const auth = await initAuth(CONFIG, { treasurer: true, env });
  await auth.signIn();
  const req = named('loginRedirect')[0][1];
  assert.equal(req.prompt, 'login');
  assert.deepEqual([...req.scopes].sort(), ['Files.ReadWrite.All', 'User.Read']);
  assert.equal(req.redirectStartPage, ROOT);
  assert.equal(env.sessionStorage.getItem('tpaha:auth:return-to'), null, 'a Treasurer sign-in returns to the Treasurer');
});

test('treasurer: tokens renew silently during an unlocked session', async () => {
  const { env, named } = makeEnv({ href: `${ROOT}#code=abc`, redirect: { account: ACCOUNT } });
  const auth = await initAuth(CONFIG, { treasurer: true, env });
  assert.equal(await auth.getToken(), 'tok-1');
  assert.equal(await auth.getToken(), 'tok-1');
  assert.equal(named('acquireTokenSilent').length, 2);
  assert.equal(named('acquireTokenSilent')[0][1].account, ACCOUNT);
});

test('treasurer: when Microsoft wants interaction again, getToken reports sign-in required and does NOT redirect by itself', async () => {
  const { env, named } = makeEnv({ href: `${ROOT}#code=abc`, redirect: { account: ACCOUNT }, silent: async () => { throw new InteractionRequiredAuthError('login_required'); } });
  const auth = await initAuth(CONFIG, { treasurer: true, env });
  await assert.rejects(() => auth.getToken(), e => e.signInRequired === true && e.status === 401);
  assert.equal(named('acquireTokenRedirect').length, 0);
  assert.equal(named('loginRedirect').length, 0);
});

test('treasurer: a token failure that is not about interaction is passed on unchanged', async () => {
  const { env } = makeEnv({ href: `${ROOT}#code=abc`, redirect: { account: ACCOUNT }, silent: async () => { throw new Error('network down'); } });
  const auth = await initAuth(CONFIG, { treasurer: true, env });
  await assert.rejects(() => auth.getToken(), e => e.message === 'network down' && !e.signInRequired);
});

test('treasurer: lock clears this app\'s tab sign-in, keeps recovery data, and no token is handed out afterwards', async () => {
  const session = {
    [`oid.${TENANT}-login.windows.net-accesstoken-${CLIENT}-${TENANT}-files.readwrite.all--`]: 'secret',
    [`oid.${TENANT}-login.windows.net-${TENANT}`]: '{"account":1}',
    [`msal.token.keys.${CLIENT}`]: '{}',
    'tpaha:writer-ack': '1',
    'another-app:thing': 'x',
  };
  const { env, named } = makeEnv({ href: `${ROOT}#code=abc`, redirect: { account: ACCOUNT }, session });
  const auth = await initAuth(CONFIG, { treasurer: true, env });
  await auth.lock();
  assert.equal(named('clearCache').length, 1);
  assert.equal(named('logoutRedirect').length, 0, 'no Microsoft sign-out: other Microsoft apps stay signed in');
  assert.deepEqual([...env.sessionStorage.m.keys()].sort(), ['another-app:thing', 'tpaha:writer-ack']);
  assert.equal(auth.account, null);
  await assert.rejects(() => auth.getToken(), e => e.signInRequired === true);
  assert.equal(named('acquireTokenSilent').length, 0);
});

test('treasurer: lock still removes the tab sign-in when MSAL itself cannot (page is leaving)', async () => {
  const session = { [`msal.token.keys.${CLIENT}`]: '{}' };
  const { env } = makeEnv({ href: `${ROOT}#code=abc`, redirect: { account: ACCOUNT }, session });
  env.msal.PublicClientApplication.prototype.clearCache = async () => { throw new Error('unloading'); };
  const auth = await initAuth(CONFIG, { treasurer: true, env });
  await auth.lock();
  assert.equal(env.sessionStorage.length, 0);
});

test('old sign-in state in localStorage is removed for this app only; drafts, incidents and other data stay', async () => {
  const local = {
    [`oid.${TENANT}-login.windows.net-accesstoken-${CLIENT}-${TENANT}-files.readwrite--`]: 'old access token',
    [`oid.${TENANT}-login.windows.net-refreshtoken-${CLIENT}----`]: 'old refresh token',
    [`oid.${TENANT}-login.windows.net-idtoken-${CLIENT}-${TENANT}---`]: 'old id token',
    [`oid.${TENANT}-login.windows.net-${TENANT}`]: '{"old":"account"}',
    [`msal.token.keys.${CLIENT}`]: '{"accessToken":[]}',
    'msal.account.keys': JSON.stringify([`oid.${TENANT}-login.windows.net-${TENANT}`]),
    [`tpaha:draft:v3:${TENANT}:oid.${TENANT}:b!D!01I`]: '{"entry":{"description":"half typed"}}',
    [`tpaha:incident:v1:${TENANT}:oid.${TENANT}:b!D!01I`]: '{"kind":"integrity"}',
    [`tpaha:reportfmt:v1:${TENANT}:oid.${TENANT}:b!D!01I`]: '{"months":[9]}',
    [`tpaha:workbook:ledger:${TENANT}:oid.${TENANT}`]: '{"driveId":"x","itemId":"y"}',
    'tpaha:storage:winter-storage.json': '{"doc":{}}',
    'some-other-site-key': 'keep me',
  };
  const { env } = makeEnv({ local });
  await initAuth(CONFIG, { treasurer: true, env });
  assert.deepEqual([...env.localStorage.m.keys()].sort(), [
    'some-other-site-key',
    `tpaha:draft:v3:${TENANT}:oid.${TENANT}:b!D!01I`,
    `tpaha:incident:v1:${TENANT}:oid.${TENANT}:b!D!01I`,
    `tpaha:reportfmt:v1:${TENANT}:oid.${TENANT}:b!D!01I`,
    'tpaha:storage:winter-storage.json',
    `tpaha:workbook:ledger:${TENANT}:oid.${TENANT}`,
  ].sort());
});

test('an account index that also lists another organisation\'s account is left alone', async () => {
  const local = { 'msal.account.keys': JSON.stringify([`oid.${TENANT}-login.windows.net-${TENANT}`, 'x.other-tenant-login.windows.net-other-tenant']), 'x.other-tenant-login.windows.net-other-tenant': '{}' };
  const { env } = makeEnv({ local });
  await initAuth(CONFIG, { treasurer: true, env });
  assert.equal(env.localStorage.getItem('msal.account.keys') !== null, true);
  assert.equal(env.localStorage.getItem('x.other-tenant-login.windows.net-other-tenant'), '{}');
});

// ------------------------------------------------------------- callbacks that belong to another tool
test('root callback of a Diagnostics sign-in: handled first, then handed back to Diagnostics; the Treasurer stays locked', async () => {
  const { env, named } = makeEnv({ href: `${ROOT}#code=abc&state=xyz`, redirect: { account: ACCOUNT }, session: { 'tpaha:auth:return-to': 'diagnostics.html' } });
  const auth = await initAuth(CONFIG, { treasurer: true, env });
  assert.equal(named('handleRedirectPromise').length, 1, 'the callback is handled before any routing');
  assert.deepEqual(named('location.replace').map(c => c[1]), [`${ROOT}diagnostics.html`]);
  assert.equal(auth.navigating, true);
  assert.equal(auth.account, null, 'another tool\'s sign-in does not unlock the Treasurer');
  assert.equal(env.sessionStorage.getItem('tpaha:auth:return-to'), null, 'used once');
});

test('a return marker is honoured only for the two known tools and only when a callback actually arrived', async () => {
  for (const bad of ['https://evil.example/', '//evil.example/x', '../other/diagnostics.html', 'ledger.html', 'index.html', 'diagnostics.html?x=1', '']) {
    const { env, named } = makeEnv({ href: `${ROOT}#code=abc`, redirect: { account: ACCOUNT }, session: { 'tpaha:auth:return-to': bad } });
    const auth = await initAuth(CONFIG, { treasurer: true, env });
    assert.equal(named('location.replace').length, 0, `marker ${JSON.stringify(bad)}`);
    assert.equal(auth.navigating, undefined);
  }
  // A stale marker and no callback: a fresh visit to the root is the Treasurer sign-in, not a bounce.
  const { env, named } = makeEnv({ href: ROOT, session: { 'tpaha:auth:return-to': 'storage.html' } });
  const auth = await initAuth(CONFIG, { treasurer: true, env });
  assert.equal(named('location.replace').length, 0);
  assert.equal(auth.account, null);
  assert.equal(env.sessionStorage.getItem('tpaha:auth:return-to'), null);
});

// ---------------------------------------------------------------------------- other tools (unchanged use)
test('Diagnostics and Winter Storage: an account already signed in within this tab is still used', async () => {
  const { env, named } = makeEnv({ href: `${ROOT}diagnostics.html`, cached: [ACCOUNT] });
  const auth = await initAuth(CONFIG, { env });
  assert.equal(auth.mode, 'onedrive');
  assert.equal(auth.account.username, 'pat@example.org');
  assert.equal(named('new')[0][1].cache.cacheLocation, 'sessionStorage');
  assert.equal(await auth.getToken(), 'tok-1');
});

test('Diagnostics sign-in leaves a marker so the root callback knows where to hand it back', async () => {
  const { env, named } = makeEnv({ href: `${ROOT}diagnostics.html` });
  const auth = await initAuth(CONFIG, { env });
  assert.equal(auth.account, null);
  await auth.signIn();
  assert.equal(env.sessionStorage.getItem('tpaha:auth:return-to'), 'diagnostics.html');
  assert.equal(named('loginRedirect')[0][1].prompt, 'select_account');
  assert.equal(typeof auth.signOut, 'function', 'the other tools keep their own sign-out');
});

test('test mode (no client id): no MSAL, no Microsoft, nothing stored', async () => {
  const { env, calls } = makeEnv({ local: { [`msal.token.keys.${CLIENT}`]: '{}' } });
  const auth = await initAuth({ clientId: '', tenantId: '' }, { env });
  assert.equal(auth.mode, 'local');
  assert.equal(auth.account, null);
  assert.equal(calls.length, 0);
  await assert.rejects(() => auth.getToken());
});

test('treasurer: locking while the page leaves for Microsoft keeps the stored sign-in request, so the answer can be matched', async () => {
  const session = { [`msal.${CLIENT}.request.params`]: 'pkce-and-state' };
  const { env, named } = makeEnv({ session });
  const auth = await initAuth(CONFIG, { treasurer: true, env });
  await auth.signIn();
  await auth.lock();                    // pagehide fires as the browser goes to login.microsoftonline.com
  assert.equal(env.sessionStorage.getItem(`msal.${CLIENT}.request.params`), 'pkce-and-state');
  assert.equal(named('clearCache').length, 0);
});

test('treasurer: a sign-in started while a lock is still clearing waits for it, so the new sign-in request is not wiped', async () => {
  const { env, calls, named } = makeEnv({ redirect: { account: ACCOUNT } });
  let release;
  const clearing = new Promise(r => { release = r; });
  env.msal.PublicClientApplication.prototype.clearCache = async function () { calls.push(['clearCache']); await clearing; };
  env.msal.PublicClientApplication.prototype.loginRedirect = async function (r) { calls.push(['loginRedirect', r]); env.sessionStorage.setItem(`msal.${CLIENT}.request.params`, 'new-request'); };
  const auth = await initAuth(CONFIG, { treasurer: true, env });
  const locking = auth.lock();                       // idle lock: still clearing the cache…
  const signing = auth.signIn();                     // …when the member presses "Sign in with Microsoft"
  await new Promise(r => setTimeout(r, 5));
  assert.equal(named('loginRedirect').length, 0, 'the redirect has not started while the lock is clearing');
  release();
  await Promise.all([locking, signing]);
  assert.equal(named('loginRedirect').length, 1);
  assert.equal(env.sessionStorage.getItem(`msal.${CLIENT}.request.params`), 'new-request');
});
