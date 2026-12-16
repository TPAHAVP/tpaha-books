// The service worker (site/sw.js), run in a sandbox with stand-ins for caches and fetch. It caches the app
// shell only: never a sign-in callback, never anything from Microsoft, and each release starts from a clean
// download of every file.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import vm from 'node:vm';
import { readFileSync, readdirSync, statSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const root = join(dirname(fileURLToPath(import.meta.url)), '..', '..');
const source = readFileSync(join(root, 'site/sw.js'), 'utf8');
const SCOPE = 'https://tpahavp.github.io/tpaha-books/';

function boot({ version = '2026.12.13', existing = [] } = {}) {
  const listeners = {};
  const puts = [];
  const added = [];
  const deleted = [];
  const fetched = [];
  const names = new Set(existing);
  const cache = {
    addAll: async reqs => { added.push(...reqs); },
    put: async (req, res) => { puts.push(typeof req === 'string' ? req : req.url); },
  };
  const caches = {
    open: async name => { names.add(name); return cache; },
    keys: async () => [...names],
    delete: async name => { deleted.push(name); names.delete(name); return true; },
    match: async () => undefined,
  };
  class Req { constructor(url, init = {}) { this.url = new URL(url, SCOPE).href; this.cache = init.cache; this.method = 'GET'; } }
  const self = {
    location: { href: `${SCOPE}sw.js?v=${version}`, origin: new URL(SCOPE).origin },
    addEventListener: (type, fn) => { listeners[type] = fn; },
    skipWaiting: async () => {},
    clients: { claim: async () => {} },
  };
  const fetch = async req => { fetched.push(typeof req === 'string' ? req : req.url); return { ok: true, status: 200, clone() { return this; } }; };
  vm.runInNewContext(source, { self, caches, fetch, URL, Request: Req, Promise, console });
  const run = async (type, extra = {}) => { const waits = []; const ev = { waitUntil: p => waits.push(p), ...extra }; listeners[type](ev); await Promise.all(waits); return ev; };
  const request = async (url, { method = 'GET', mode = 'navigate' } = {}) => {
    let responded = null;
    listeners.fetch({ request: { url, method, mode }, respondWith: p => { responded = p; } });
    if (responded) await responded;
    await new Promise(r => setTimeout(r, 0));     // let the background cache write settle
    return { handled: responded !== null };
  };
  return { run, request, puts, added, deleted, fetched, names };
}

test('install downloads every file afresh, bypassing the browser HTTP cache', async () => {
  const sw = boot();
  await sw.run('install');
  assert.ok(sw.added.length > 20);
  assert.ok(sw.added.every(r => typeof r === 'object' && r.cache === 'reload'), 'a release must not be assembled from stale copies');
});

test('the precache list names every script, page and style the site serves, and nothing that does not exist', async () => {
  const sw = boot();
  await sw.run('install');
  const listed = new Set(sw.added.map(r => r.url.replace(SCOPE, '')).filter(p => p !== ''));
  const onDisk = [];
  const walk = dir => { for (const f of readdirSync(join(root, 'site', dir))) { const rel = dir ? `${dir}/${f}` : f; if (statSync(join(root, 'site', rel)).isDirectory()) walk(rel); else onDisk.push(rel); } };
  walk('');
  const expected = onDisk.filter(p => p !== 'sw.js');
  assert.deepEqual([...listed].filter(p => !expected.includes(p)), [], 'listed but missing from the site');
  assert.deepEqual(expected.filter(p => !listed.has(p)), [], 'served by the site but not precached');
});

test('activate removes the caches of earlier releases (the old launcher and scripts) and keeps its own', async () => {
  const sw = boot({ version: '2026.12.13', existing: ['tpaha-books-2026.11.05', 'tpaha-books-2026.11.03', 'someone-elses-cache'] });
  await sw.run('install');
  await sw.run('activate');
  assert.deepEqual(sw.deleted.sort(), ['tpaha-books-2026.11.03', 'tpaha-books-2026.11.05']);
  assert.ok(sw.names.has('tpaha-books-2026.12.13'));
  assert.ok(sw.names.has('someone-elses-cache'), 'only this site\'s own caches are touched');
});

test('a sign-in callback is never stored, whether Microsoft answers in the fragment or in the query', async () => {
  for (const url of [
    `${SCOPE}#code=0.AAAA&client_info=xyz&state=abc&session_state=s`,
    `${SCOPE}?code=0.AAAA&state=abc`,
    `${SCOPE}#error=access_denied&error_subcode=cancel&state=abc`,
    `${SCOPE}index.html?error=login_required&state=abc`,
    `${SCOPE}ledger.html#state=abc&code=1`,
  ]) {
    const sw = boot();
    const r = await sw.request(url);
    assert.equal(r.handled, false, `left to the network untouched: ${url}`);
    assert.deepEqual(sw.puts, [], `nothing stored for ${url}`);
  }
});

test('an ordinary page is fetched from the network and its copy is stored without any query or fragment', async () => {
  const sw = boot();
  const r = await sw.request(`${SCOPE}ledger.html?from=shortcut#entry`);
  assert.equal(r.handled, true);
  assert.deepEqual(sw.puts, [`${SCOPE}ledger.html`]);
});

test('requests to Microsoft (sign-in, Graph, workbook data) never pass through the worker', async () => {
  for (const url of [
    'https://graph.microsoft.com/v1.0/drives/b!x/items/01Y/workbook/tables/LOG_Table/dataBodyRange',
    'https://login.microsoftonline.com/tenant/oauth2/v2.0/token',
    'https://graph.microsoft.com/v1.0/$batch',
  ]) {
    const sw = boot();
    const r = await sw.request(url, { mode: 'cors' });
    assert.equal(r.handled, false);
    assert.deepEqual(sw.puts, []);
    assert.deepEqual(sw.fetched, []);
  }
});

test('writes are never intercepted', async () => {
  const sw = boot();
  const r = await sw.request(`${SCOPE}ledger.html`, { method: 'POST' });
  assert.equal(r.handled, false);
  assert.deepEqual(sw.puts, []);
});
