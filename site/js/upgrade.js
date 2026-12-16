// Loads a page's scripts, after making sure they are the scripts of THIS release.
//
//   <script src="js/upgrade.js" data-release="2026.12.15" data-modules="js/pwa.js js/ledger/app.js"></script>
//
// Why: the service worker of an earlier release answers script requests from its own cache. A page is always
// fetched fresh, so right after a release a device would otherwise run the NEW page with the OLD scripts. When
// the worker in control belongs to another release, this registers this release's worker (which downloads every
// file afresh and deletes the earlier caches), waits for it to take over, and reloads once. If that does not
// happen in time, the old worker and the old caches are removed and the page reloads from the network.
//
// It runs at most once per tab and release, so it can never loop. It touches only this site's service worker
// and its Cache Storage entries (tpaha-books-*): drafts and other recovery data in localStorage are not touched.
// A plain script on purpose: it must run even when the module scripts it protects are stale.
(function () {
  'use strict';
  var me = document.currentScript;
  var release = (me && me.dataset.release) || '';
  var modules = ((me && me.dataset.modules) || '').split(/\s+/).filter(Boolean);
  var KEY = 'tpaha:upgrade';
  var WAIT_MS = 20000;

  function load() {
    modules.forEach(function (src) {
      var s = document.createElement('script');
      s.type = 'module';
      s.src = src;
      s.onerror = function () { status('Part of the page did not load. Check the connection, then reload the page.'); };
      document.body.appendChild(s);
    });
  }
  function versionOf(worker) { try { return new URL(worker.scriptURL).searchParams.get('v') || ''; } catch (e) { return ''; } }
  function status(text) { var el = document.getElementById('boot-status'); if (el) { el.textContent = text; el.hidden = false; } }

  var sw = navigator.serviceWorker;
  var controller = sw && sw.controller;
  if (!release || !controller || versionOf(controller) === release) { load(); return; }

  var tried = null;
  try { tried = sessionStorage.getItem(KEY); } catch (e) { load(); return; }
  if (tried === release) { load(); return; }                 // already tried in this tab: carry on rather than loop
  try { sessionStorage.setItem(KEY, release); } catch (e) { load(); return; }

  status('Updating to the new version…');
  var done = false;
  function reload() { if (done) return; done = true; location.reload(); }
  function removeOld() {
    if (done) return;
    var scope = new URL('./', location.href).href;
    var jobs = [];
    try {
      jobs.push(sw.getRegistrations().then(function (regs) {
        return Promise.all(regs.filter(function (r) { return r.scope === scope; }).map(function (r) { return r.unregister(); }));
      }));
      jobs.push(caches.keys().then(function (keys) {
        return Promise.all(keys.filter(function (k) { return k.indexOf('tpaha-books-') === 0; }).map(function (k) { return caches.delete(k); }));
      }));
    } catch (e) { /* reload anyway */ }
    Promise.all(jobs).then(reload, reload);
  }
  sw.addEventListener('controllerchange', function () {
    if (sw.controller && versionOf(sw.controller) === release) reload();
  });
  try { sw.register('sw.js?v=' + encodeURIComponent(release)).catch(removeOld); } catch (e) { removeOld(); }
  setTimeout(removeOld, WAIT_MS);
})();
