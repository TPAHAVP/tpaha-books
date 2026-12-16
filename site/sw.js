// TPAHA Treasurer service worker: caches the app shell (pages, scripts, styles, icons) so the pages open offline.
//
// What never passes through here:
// - workbook data and sign-in: Microsoft Graph and login.microsoftonline.com are other origins and go straight
//   to the network, untouched and unstored;
// - a sign-in callback: a page request that carries Microsoft's answer (code, error, state…) in its query or
//   fragment is left to the network and never written to the cache, under any key.
//
// Each release is its own cache (the version comes from the registration URL). Installing downloads every file
// afresh, bypassing the browser's HTTP cache, so a release is never assembled from stale copies; activating
// deletes the caches of earlier releases (the old launcher page and its scripts). Only Cache Storage entries
// named tpaha-books-* are touched: drafts, incident records and other recovery data live in localStorage and
// are not this worker's to remove.
const VERSION = new URL(self.location.href).searchParams.get('v') || 'dev';
const CACHE = `tpaha-books-${VERSION}`;
const ASSETS = [
  './', './index.html', './ledger.html', './storage.html', './diagnostics.html', './css/app.css', './manifest.webmanifest',
  './js/config.js', './js/upgrade.js', './js/auth.js', './js/store.js', './js/ui.js', './js/xlsx-export.js', './js/pwa.js', './js/diagnostics.js',
  './js/ledger/model.js', './js/ledger/app.js', './js/storage/model.js', './js/storage/app.js',
  './js/treasurer/gate.js', './js/treasurer/mock-auth.js', './js/treasurer/test-env.js',
  './js/workbook/excel-values.js', './js/workbook/excel-client.js', './js/workbook/mock-excel.js', './js/workbook/sample-workbook.js',
  './js/workbook/ledger-workbook.js', './js/workbook/locate.js',
  './js/save/save-controller.js', './js/save/drafts.js', './js/save/incidents.js', './js/save/report-formatting.js', './js/save/tab-guard.js',
  './vendor/msal-browser.min.js', './vendor/xlsx.full.min.js',
  './icons/icon-192.png', './icons/icon-512.png', './icons/icon-maskable-512.png', './icons/apple-touch-icon.png',
];
const AUTH_RESPONSE = /(?:^|[#?&])(?:code|error|state|client_info|session_state)=/;

self.addEventListener('install', event => {
  event.waitUntil(caches.open(CACHE)
    .then(cache => cache.addAll(ASSETS.map(path => new Request(path, { cache: 'reload' }))))
    .then(() => self.skipWaiting()));
});

self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k.startsWith('tpaha-books-') && k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim()));
});

self.addEventListener('fetch', event => {
  const req = event.request;
  const url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== self.location.origin) return;
  if (AUTH_RESPONSE.test(url.search) || AUTH_RESPONSE.test(url.hash)) return;   // a sign-in callback: network only, never stored
  const isPage = req.mode === 'navigate' || url.pathname.endsWith('.html') || url.pathname.endsWith('/');
  if (isPage) {
    // Network first so a new release shows up; the cached copy only when offline. Stored without query or fragment.
    const key = url.origin + url.pathname;
    event.respondWith(fetch(req)
      .then(res => { if (res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(key, copy)); } return res; })
      .catch(() => caches.match(key).then(hit => hit || caches.match('./index.html'))));
    return;
  }
  // Everything else: cache first, refresh in the background.
  event.respondWith(caches.match(req).then(hit => {
    const refresh = fetch(req).then(res => { if (res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); } return res; }).catch(() => hit);
    return hit || refresh;
  }));
});
