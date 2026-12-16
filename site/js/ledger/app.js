// TPAHA Treasurer: the one page behind the site root, index.html, ledger.html and the home-screen icon.
//
// The page has two layers.
//
// THE DOCUMENT (`app`): who is signed in to this page, and for how long.
// - A fresh document is locked and shows only "Sign in with Microsoft". It unlocks only with the account of an
//   interactive sign-in Microsoft completed for this very document (js/auth.js, treasurer mode). Nothing kept by
//   the browser unlocks it: no cached account, no stored flag, no address, no remembered year.
// - Unlocked, it shows "Choose a financial year". A year is never opened automatically.
// - It locks again when the page is left, when it comes back from the browser's history, when the sign-in
//   expires, or after the inactivity limit (js/treasurer/gate.js; the limit is judged against the wall clock
//   on every activity, every request and every return to the page, not by a timer alone). Locking closes the
//   open year, removes everything of it from the screen, forgets this tab's tokens and stops further requests.
//   It does not sign the member out of Microsoft 365 and cannot close other tabs.
// - Unsaved text, unconfirmed saves, incident records and report reminders stay in this browser through a lock.
//   They are keyed by tenant + account + workbook, so they return only when the same account opens the same
//   workbook again, and an unconfirmed save is then only CHECKED by reading; it is never re-sent by itself.
//
// ONE OPENED YEAR (`state`): the ledger of the chosen year.
// - The workbook comes from the year table in config.js and nowhere else (js/workbook/locate.js). Its own year
//   cell must equal the chosen year before any record is read or written, also on a session Microsoft
//   re-creates later (js/workbook/ledger-workbook.js). A mismatch stops the page; nothing is written to fix it.
// - `state` is created when a year is opened and replaced wholesale when it is closed. The ledger markup is a
//   fresh copy of the <template>, so no listener, form value or row of one year survives into another. Every
//   request of a year goes through sessionFetch/sessionToken: once that year is closed its late answers are
//   dropped and nothing further is sent.
//
// Saving rules on the ledger (docs/workbook-mapping.md §3b) are unchanged:
// - every add carries one operation id; "Check workbook" and the automatic check after a reload only READ;
//   a Save (Retry) finishes or re-sends the same operation, never a second copy of it;
// - edits typed while a save is in flight, or after an unconfirmed attempt, stay on screen and are reported
//   as unsaved; they are never declared saved because an older attempt landed;
// - an unresolved change (a delete or correction that hit the wrong row, duplicate copies) is an INCIDENT:
//   it is kept in this browser, pauses all saving across Refresh and reload, and is lifted only after a
//   verified resolution (or an explicit acknowledgement when nothing can be verified). Repairs happen only
//   when a member presses a repair button and confirms;
// - pilot writer model: one designated writer at a time. The page asks before the first Correct/Delete of a
//   session, refuses to write from a second tab of the same browser, and says so.
import { CONFIG } from '../config.js';
import { initAuth } from '../auth.js';
import { ExcelClient, describeLogEntry } from '../workbook/excel-client.js';
import { LedgerWorkbook, ConflictError, VerificationError, UnresolvedOperationError, identityOf, makeMarker, monthOfIso } from '../workbook/ledger-workbook.js';
import { startupWorkbook, listYears, describeAccessFailure, describeYearUnavailable, describeYearMismatch, workbookKey } from '../workbook/locate.js';
import { createGate } from '../treasurer/gate.js';
import { SaveController } from '../save/save-controller.js';
import { draftKey, DraftStore, DraftStorageError, installUnloadGuard, combineDrafts } from '../save/drafts.js';
import { incidentKey, IncidentStore } from '../save/incidents.js';
import { reportFormattingKey, ReportFormattingStore, ReportFormattingStorageError } from '../save/report-formatting.js';
import { createTabGuard, isWorkbookMutation } from '../save/tab-guard.js';
import { h, toast, confirmDialog, setupTabs, fmtMoney, fmtDate, todayIso } from '../ui.js';
import { MONTH_NAMES, CATEGORIES, DEPOSIT_CATEGORIES, WITHDRAWAL_CATEGORIES, validateEntry, monthView, annualView, toCents } from './model.js';

const $ = sel => document.querySelector(sel);
const field = (form, name) => form.querySelector(`[name="${name}"]`);
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);

// The document. Lives as long as the page; holds no record of any workbook.
const app = {
  mode: 'test',          // 'connected' (Microsoft 365) or 'test' (served locally: simulated sign-in, sample workbooks)
  auth: null,            // js/auth.js in treasurer mode, or the test stand-in
  gate: null,            // the lock (js/treasurer/gate.js)
  config: CONFIG,        // the year table in force (test mode may switch the 2027 sample on for a test)
  env: null,             // test mode only: the sample workbooks
  signingIn: false,      // the page is leaving for the Microsoft sign-in
  lockDone: null,        // the last lock's token clean-up; a new sign-in waits for it
};
// One opened year. Replaced wholesale when the year is closed.
const freshState = () => ({
  session: null, year: null, shown: false, client: null, wb: null, snapshot: null, workbook: null, who: null,
  month: new Date().getMonth() + 1, tab: 'entry', monthCache: new Map(), annualCache: null,
  entryCtl: null, editCtl: null, editingRef: null, drafts: null, draftWarned: false,
  draftStored: null,          // true/false: whether the last attempt to keep the typed text in this browser worked; null: nothing to keep
  settingsDirty: false, settingsSaving: false,
  // owner: this view may change the recovery records (drafts, unconfirmed saves, incidents, report reminders).
  // False until this tab holds the writer lock, false again as soon as the year is closed, and it stays false
  // in a read-only view (a second tab, or a browser that cannot provide the lock).
  owner: false, lockUnsupported: false,
  // writerAck: the one-writer rule was confirmed for THIS opened workbook under THIS sign-in. In memory only:
  // a lock, another account or another workbook starts from a fresh state and is asked again.
  writerAck: false,
  incidents: null, repaired: new Set(), lastChecks: null,
  reportFmt: null, reportFmtRec: null, reportFmtWarned: false,
  tabGuard: null, secondaryTab: false, busyCount: 0, uninstallUnload: null, loadError: null, startupNotice: null,
});
let state = freshState();

// ---- request log ---------------------------------------------------------------------------
// Every Graph request of this page, as the diagnostics page records them, so a live refusal is read from its
// codes instead of reconstructed (the refusal of 2026-11-03 left no record). Entries hold method, path, status,
// timing, request id and error codes: no token, no session id, no cell content.
const REQUEST_LOG_MAX = 500;
const requestLog = [];
function logRequest(e) {
  requestLog.push({ at: new Date().toISOString(), ...e });
  if (requestLog.length > REQUEST_LOG_MAX) requestLog.shift();
}
function requestLogText() { return requestLog.map(e => `${e.at} ${describeLogEntry(e)}`).join('\n'); }

// ---- boot --------------------------------------------------------------------------------
const never = () => new Promise(() => {});
const idleMinutes = () => { const m = Number(CONFIG.security && CONFIG.security.idleLimitMinutes); return Number.isFinite(m) && m > 0 ? m : 15; };
const yearLabel = year => `${year} Financials`;

async function main() {
  $('#app-version').textContent = `v${CONFIG.appVersion}`;
  if (CONFIG.clientId) {
    app.mode = 'connected';
    app.auth = await initAuth(CONFIG, { treasurer: true });   // handles a Microsoft answer first, where it landed
    if (app.auth.navigating) return;                           // it belonged to Diagnostics or Winter Storage: handed back
  } else {
    app.mode = 'test';
    const [{ createTestEnv }, { initMockAuth }] = await Promise.all([import('../treasurer/test-env.js'), import('../treasurer/mock-auth.js')]);
    app.env = createTestEnv(CONFIG);
    app.config = app.env.config;
    app.auth = initMockAuth();
    installTestHooks();
    showBanner('Test mode: the sign-in is simulated and the workbooks are in-memory samples with made-up figures. Nothing is saved to Microsoft 365.');
  }
  cleanAddress();
  app.gate = createGate({ idleLimitMs: idleMinutes() * 60000, onLock: onGateLocked });
  installLockTriggers();
  $('#btn-change-year').addEventListener('click', changeYear);
  window.__tpahaHasUnsaved = hasUnsaved;
  window.__tpahaSecondaryTab = () => state.secondaryTab;
  window.__tpahaBusy = isBusy;
  const account = app.auth.account;                            // only the account of a sign-in completed for this document
  if (account) { app.gate.unlock(account); showYearPicker(); }
  else showSignIn(redirectNotice(app.auth.redirect));
}
/** Test mode only: what the browser tests reach into. None of this exists on the published site. */
function installTestHooks() {
  window.__tpahaMocks = app.env.mocks;
  window.__tpahaMock = app.env.mocks[2026];
  window.__tpahaRequestLog = requestLogText;
  window.__tpahaAuth = { expire: () => app.auth.expire() };
  window.__tpahaOpenYear = year => openYear(year);
  window.__tpahaLock = reason => app.gate.lock(reason);
}
/** The address never carries anything the page acts on: a sign-in answer, a year, a tab of an earlier visit. */
function cleanAddress() {
  try { if (location.hash || location.search) history.replaceState(null, '', location.pathname); } catch { /* ignore */ }
}

// ---- the lock ------------------------------------------------------------------------------
/** Requests of one opened year. Once it is closed nothing is sent and late answers go nowhere. */
function sessionToken(session) {
  return async () => {
    if (session.closed || !app.gate.check()) return never();
    try {
      const token = await app.auth.getToken();          // silent renewal while unlocked; never navigates
      if (session.closed) return never();
      session.token = token;                             // in memory only: used once more to release the Excel session
      return token;
    } catch (e) {
      if (session.closed) return never();
      if (e && e.signInRequired) { app.gate.lock('expired'); return never(); }
      throw e;
    }
  };
}
function sessionFetch(session, send) {
  return (url, opts) => {
    if (session.closed || !app.gate.check()) return never();
    // The last step before the network: a change to the workbook leaves only from the page that holds the
    // writer's place for this opened year. A read-only view, or a year that has been closed, sends none.
    if (isWorkbookMutation(url, opts) && !session.canWrite()) return Promise.reject(new Error('This page is not the writer for this workbook, so the change was not sent. Nothing was written.'));
    session.inflight += 1;
    const answered = () => { session.inflight -= 1; if (session.inflight === 0) { const waiting = session.waiting; session.waiting = []; for (const done of waiting) done(); } };
    return send(url, opts).then(res => { answered(); return session.closed ? never() : res; }, err => { answered(); if (session.closed) return never(); throw err; });
  };
}
/** Settles once every request this opened year has sent has been answered (or has failed). */
const requestsAnswered = session => (session.inflight === 0 ? null : new Promise(done => session.waiting.push(done)));
const graphSend = () => (app.env ? (u, o) => app.env.fetch(u, o) : (u, o) => globalThis.fetch(u, o));
/** Best effort: tells Excel the session is finished, so the workbook is not held until it times out. */
function releaseExcelSession(client, session) {
  const id = client && client.sessionId;
  if (!id || !session.token) return;
  client.sessionId = null;
  try {
    Promise.resolve(graphSend()(`${client.base}/workbook/closeSession`, { method: 'POST', keepalive: true, headers: { Authorization: `Bearer ${session.token}`, Accept: 'application/json', 'Content-Type': 'application/json', 'workbook-session-id': id }, body: '{}' })).catch(() => {});
  } catch { /* the session ends by itself after a few minutes */ }
}
const GUARDED_ACTIVITY = ['pointerdown', 'keydown', 'input', 'click', 'submit'];
const PASSIVE_ACTIVITY = ['touchstart', 'wheel', 'scroll'];
function installLockTriggers() {
  // Activity keeps the session alive, and is also where a tab that slept past the limit finds out: the first
  // action after it wakes locks the page instead of being carried out.
  const onActivity = ev => {
    if (!app.gate.unlocked) return;
    app.gate.touch();
    if (!app.gate.unlocked) { ev.stopImmediatePropagation(); if (ev.cancelable) ev.preventDefault(); }
  };
  for (const type of GUARDED_ACTIVITY) document.addEventListener(type, onActivity, { capture: true });
  for (const type of PASSIVE_ACTIVITY) document.addEventListener(type, () => app.gate.touch(), { capture: true, passive: true });
  setInterval(() => app.gate.check(), 15000);
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'hidden') { document.body.classList.add('veiled'); return; }   // nothing stays painted behind another app
    app.gate.check();
    document.body.classList.remove('veiled');
  });
  window.addEventListener('focus', () => app.gate.check());
  window.addEventListener('pagehide', () => { app.gate.lock('left'); });
  window.addEventListener('pageshow', ev => {
    if (!ev.persisted) return;
    app.gate.lock('restored');           // a page the browser kept in its history: never shown as it was
    document.body.classList.add('veiled');
    location.reload();
  });
}
function lockNotice(reason, kept) {
  const text = {
    idle: `Locked after ${idleMinutes()} minutes without activity. Sign in again to continue.`,
    left: 'Locked because the page was left. Sign in again to continue.',
    restored: 'Locked because the page was reopened from the browser\'s history. Sign in again to continue.',
    expired: 'Your Microsoft sign-in has expired. Sign in again to continue.',
  }[reason] || 'Locked. Sign in again to continue.';
  // Only what is true is said (review 2026-12-13, section 3). The browser keeps entry and correction text, and
  // only if it accepted it; a typed prior-year balance is never kept and never saved by the lock.
  const parts = [];
  if (kept && kept.typed && kept.stored) parts.push('What you had typed in the entry or correction form is kept on this device. It comes back when the same account signs in and opens the same year.');
  if (kept && kept.typed && !kept.stored) parts.push('What you had typed in the entry or correction form could not be kept on this device (the browser refused to store it), so it has to be entered again. If you had already pressed Save, look for the transaction in the list before entering it again.');
  if (kept && kept.balance) parts.push('The prior-year balance you typed was not saved and is not kept. Enter it again in Settings.');
  return { text, detail: parts.join(' ') || null };
}
/** What can honestly be said about unfinished work at the moment the page locks. Read before the year is closed. */
function recoverySummary() {
  const typed = Boolean((state.entryCtl && state.entryCtl.hasUnsavedEdits) || (state.editCtl && state.editCtl.hasUnsavedEdits));
  let stored = false;
  if (typed && state.owner === true && state.draftStored === true && state.drafts) {
    const rec = state.drafts.read();                     // read back: a record that is really there, not an assumption
    stored = Boolean(rec && (rec.entry || rec.pending || rec.correction));
  }
  return { typed, stored, balance: Boolean(state.settingsDirty) };
}
/** Runs once per lock, synchronously: the page may be on its way out. */
function onGateLocked(reason) {
  const kept = recoverySummary();
  closeYear();
  try { app.lockDone = Promise.resolve(app.auth.lock()).catch(() => {}); } catch { app.lockDone = null; }
  if (app.signingIn) return;             // "Use another account": the page is leaving for Microsoft
  showSignIn(lockNotice(reason, kept));
}

// ---- sign-in, year picker and the other screens shown instead of a ledger -------------------------
function showGate(...nodes) {
  const gate = $('#gate');
  gate.replaceChildren(...nodes.filter(Boolean));
  gate.hidden = false;
  $('#ledger-root').hidden = true;
}
function setYearHeader(year) {
  const shown = year !== null && year !== undefined;
  $('#year-label').textContent = shown ? yearLabel(year) : '';
  $('#year-line').hidden = !shown;
  document.title = shown ? `${yearLabel(year)} · ${CONFIG.siteName}` : CONFIG.siteName;
}
const noticeBox = (notice, id) => (notice ? h('div', { className: 'notice', id, role: 'status' }, notice.text, notice.detail ? h('p', { className: 'small' }, notice.detail) : null) : null);
function redirectNotice(redirect) {
  if (!redirect) return null;
  if (redirect.error) {
    return redirect.error.cancelled
      ? { text: 'The sign-in was cancelled. Nothing was opened.' }
      : { text: 'The Microsoft sign-in did not finish, so nothing was opened. Try again. If it keeps failing, tell the treasurer and quote the details below.', detail: [redirect.error.code, redirect.error.message].filter(Boolean).join(' · ') };
  }
  return redirect.attempted ? { text: 'That sign-in link was no longer valid. Sign in again.' } : null;   // an old or repeated callback address
}
function showSignIn(notice) {
  setYearHeader(null);
  showGate(h('section', { className: 'card gate', id: 'signin' },
    noticeBox(notice, 'signin-notice'),
    h('h2', {}, 'Sign in'),
    h('p', { className: 'center' }, 'Use your TPAHA Microsoft account to open the treasurer records.'),
    h('div', { className: 'gate-actions' },
      h('button', { type: 'button', className: 'btn btn-primary btn-lg', id: 'btn-signin', onClick: startSignIn }, 'Sign in with Microsoft')),
    h('p', { className: 'small muted center', style: 'margin-top:1rem' }, `You are asked to sign in each time this page is opened. It locks when you leave it, and after ${idleMinutes()} minutes without activity.`)));
}
const signInFailed = e => ({ text: 'The Microsoft sign-in could not be started. Check the connection and try again.', detail: String((e && (e.errorCode || e.message)) || e).slice(0, 200) });
async function startSignIn() {
  if (app.signingIn) return;
  app.signingIn = true;
  const b = $('#btn-signin');
  if (b) { b.disabled = true; b.textContent = 'Opening the Microsoft sign-in…'; }
  try {
    if (app.lockDone) await app.lockDone;
    await app.auth.signIn();              // leaves the page; Microsoft returns to the site root, which is this page
  } catch (e) {
    app.signingIn = false;
    showSignIn(signInFailed(e));
  }
}
/** "Use another account": forget this tab's sign-in, then a fresh Microsoft login. Other Microsoft 365 tabs are not affected. */
async function useAnotherAccount() {
  if (app.signingIn) return;
  app.signingIn = true;
  setYearHeader(null);
  showGate(h('section', { className: 'card gate' }, h('h2', {}, 'Opening the Microsoft sign-in…')));
  if (!app.gate.lock('account')) onGateLocked('account');     // already locked: still close and forget
  try {
    if (app.lockDone) await app.lockDone;
    await app.auth.signIn();
  } catch (e) {
    app.signingIn = false;
    showSignIn(signInFailed(e));
  }
}
function showYearPicker() {
  if (!app.gate.check()) return;
  setYearHeader(null);
  const years = listYears(app.config);
  const account = app.gate.account;
  showGate(h('section', { className: 'card gate', id: 'year-picker' },
    h('h2', {}, 'Choose a financial year'),
    years.length
      ? h('div', { className: 'year-list' }, years.map(y => h('button', { type: 'button', className: 'year-option', dataset: { year: String(y.year) }, disabled: !y.available, onClick: () => openYear(y.year) },
        h('span', {}, y.label), h('span', { className: 'note' }, y.available ? 'Open' : y.note))))
      : h('p', {}, 'No financial year is set up for this site. Tell the person who publishes the site.'),
    h('p', { className: 'small muted center', id: 'picker-account' }, `Signed in as ${account.name} (${account.username})`)));
}
/** The chosen year cannot be opened at all (disabled, unknown, not fully or ambiguously configured). Nothing was requested. */
function showYearUnavailable(reason, year) {
  const t = describeYearUnavailable(reason, year);
  setYearHeader(null);
  showGate(h('section', { className: 'card gate', id: 'year-unavailable', role: 'alert' },
    h('h2', {}, t.title),
    h('p', {}, t.reason),
    h('p', { className: 'small' }, t.scope),
    h('p', { className: 'small muted' }, t.detail),
    h('div', { className: 'gate-actions' },
      h('button', { type: 'button', className: 'btn btn-primary', id: 'btn-choose-year', onClick: () => showYearPicker() }, 'Choose a year'))));
}
/**
 * The workbook of the chosen year could not be read, or is not that year's workbook. Says why, closes the year
 * (nothing of it stays on screen), and offers: try again here, go back to the years, or another account.
 * It opens nothing else.
 */
function showAccessError(err) {
  const year = state.year;
  const name = state.workbook && state.workbook.name;
  const failure = state.wb && state.wb.yearFailure;
  const t = failure ? describeYearMismatch(failure, year, name) : describeAccessFailure(err, name);
  closeYear();
  showGate(h('section', { className: 'card gate', id: 'access-error', role: 'alert' },
    h('h2', {}, t.title),
    h('p', {}, t.reason),
    h('p', { className: 'small' }, t.scope),
    h('p', { className: 'small muted' }, t.detail),
    h('div', { className: 'gate-actions' },
      h('button', { type: 'button', className: 'btn btn-primary', id: 'btn-retry', onClick: () => openYear(year) }, 'Try again'),
      h('button', { type: 'button', className: 'btn', id: 'btn-choose-year', onClick: () => showYearPicker() }, 'Choose a year'),
      h('button', { type: 'button', className: 'btn', id: 'btn-another-account', onClick: useAnotherAccount }, 'Use another account'))));
}

// ---- opening and closing a year -----------------------------------------------------------------
async function openYear(year) {
  if (!app.gate.check()) return;
  if (state.session && !state.session.closed) closeYear();
  const account = app.gate.account;
  const who = { tenantId: app.auth.tenantId || account.tenantId || 'tenant', homeAccountId: account.homeAccountId || account.username, app: 'ledger' };
  // The year table decides, and only it: a disabled, unknown or ambiguous year opens nothing, and there is no
  // other workbook to fall back to. A copy this device remembered from the old picker is ignored and forgotten.
  const pick = startupWorkbook({ config: app.config, year, storage: localStorage, who });
  if (!pick.workbook) { showYearUnavailable(pick.reason, pick.year === null ? year : pick.year); return; }
  state = freshState();
  const opened = state;
  const session = { year: pick.year, closed: false, token: null, inflight: 0, waiting: [], canWrite: () => !session.closed && opened.owner === true && Boolean(opened.tabGuard && opened.tabGuard.primary) };
  Object.assign(state, { session, year: pick.year, workbook: pick.workbook, who });
  if (pick.replaced) state.startupNotice = `This device had remembered "${pick.replaced.name || 'another workbook'}". That choice has been cleared: the page opens only ${pick.workbook.name || 'the configured workbook'} for ${yearLabel(pick.year)}.`;
  if (app.env) app.env.applyInjectedFailure(pick.year);
  state.client = new ExcelClient({ getToken: sessionToken(session), driveId: pick.workbook.driveId, itemId: pick.workbook.itemId, fetchImpl: sessionFetch(session, graphSend()), log: logRequest });
  state.wb = new LedgerWorkbook(state.client, { expectedYear: pick.year });   // checks the workbook's own year on every session, before anything else
  setYearHeader(null);
  showGate(h('section', { className: 'card gate', id: 'opening', role: 'status' },
    h('h2', {}, `Opening ${yearLabel(pick.year)}…`),
    h('p', { className: 'center muted' }, 'Checking that the workbook is the one for this year, then reading it.')));
  // Recovery records are scoped by tenant + account + workbook: another account, or another year's workbook, never sees them.
  const ids = { tenantId: who.tenantId, homeAccountId: who.homeAccountId, workbookId: workbookKey(pick.workbook) };
  // Ownership is enforced where the records are stored, not only in the page: until the tab guard has said this
  // is the writer's tab, and for good in a second tab, these stores read and change nothing.
  const mine = state;
  const owned = { canWrite: () => session.canWrite() };
  state.drafts = new DraftStore(localStorage, draftKey({ ...ids, schema: 3 }), owned);
  state.incidents = new IncidentStore(localStorage, incidentKey(ids), owned);
  const recorded = state.incidents.read();
  if (recorded) state.wb.restoreIncident(recorded);                    // a lock or reload does not forget an unresolved change
  state.reportFmt = new ReportFormattingStore(localStorage, reportFormattingKey(ids), owned);
  state.reportFmtRec = state.reportFmt.read();                         // shown on the next render; never run on its own
  // The writer's place is an exclusive lock held for as long as this year stays open (save/tab-guard.js). The
  // browser answers at once; no answer from another tab is waited for, and none is needed.
  const guard = createTabGuard();
  state.tabGuard = guard;
  const tab = await guard.start();
  if (session.closed) { guard.stop(); return; }
  state.secondaryTab = !tab.primary;
  state.lockUnsupported = Boolean(tab.unsupported);
  state.owner = tab.primary === true;
  mountLedger();
  if (!(await reload())) { if (!session.closed) showAccessError(state.loadError); return; }
  if (session.closed) return;
  state.shown = true;
  $('#gate').replaceChildren();
  $('#gate').hidden = true;
  $('#ledger-root').hidden = false;
  setYearHeader(pick.year);
  if (state.startupNotice) toast(state.startupNotice, 'info');
  // Unfinished work is restored, and an unconfirmed save checked, only in the writer's tab. A second tab that
  // did either would rewrite the writer's record as a side effect.
  if (state.owner) restoreDraft();
}
/** A fresh copy of the ledger markup for this year, wired to this year's state. It stays hidden until the first verified read. */
function mountLedger() {
  $('#ledger-root').replaceChildren($('#ledger-template').content.cloneNode(true));
  showPilotBanner();
  buildEntryForm();
  buildSearch();
  buildEditDialog();
  buildSettings();
  setupTabs($('#tabs'), id => { state.tab = id; renderTab(); });
  state.uninstallUnload = installUnloadGuard(hasUnsaved);
  $('#btn-refresh').addEventListener('click', () => reload('Refreshed from the workbook'));
  applyReadOnly();
}
/**
 * A second tab of the same browser is a read-only view. Every control that would write to the workbook, or
 * would change what the writer's tab keeps for recovery, is switched off here; the list, the search, Refresh and
 * the reports keep working. The stores refuse as well (canWrite), so this is not the only barrier.
 */
function applyReadOnly() {
  if (!state.secondaryTab) return;
  for (const sel of ['#entry-form', '#edit-form', '#settings-form']) {
    const form = document.querySelector(sel);
    if (form) for (const el of form.elements) el.disabled = true;
  }
  for (const el of document.querySelectorAll('#txn-table .btn-edit, #txn-table .btn-delete, #halt-banner button, #report-banner button')) el.disabled = true;
}
/**
 * Ends the opened year: its requests stop, its late answers are dropped, its Excel session is released when
 * that is still possible, and everything it put on the screen is removed, including open dialogs, messages and
 * the request log. What the browser keeps for recovery (drafts, unconfirmed saves, incidents, report
 * reminders) is NOT touched here.
 */
function closeYear() {
  const session = state.session;
  if (session && !session.closed) {
    // A change still on its way to the workbook keeps its Excel session: closing it underneath could turn a save
    // that was about to land into one that did not. That session then ends by itself after a few idle minutes,
    // and the unconfirmed save is checked, by reading, the next time this year is opened.
    const writing = isBusy() || Boolean(state.entryCtl && state.entryCtl.state === 'saving') || Boolean(state.editCtl && state.editCtl.state === 'saving') || state.settingsSaving;
    if (!writing) releaseExcelSession(state.client, session);
    session.closed = true;
  }
  // The closed year is no longer the writer, from this line on: nothing it still has running can store, change
  // or clear a recovery record, or send a change. The lock itself is kept until its last request has been
  // answered, so no other tab becomes the writer while a save of this one is still on its way.
  state.owner = false;
  if (state.uninstallUnload) state.uninstallUnload();
  if (state.tabGuard) state.tabGuard.stop({ after: session ? requestsAnswered(session) : null });
  for (const d of document.querySelectorAll('dialog')) {
    try { if (d.open) d.close(); } catch { /* ignore */ }
    if (!d.closest('#ledger-root')) setTimeout(() => d.remove(), 0);
  }
  const root = $('#ledger-root');
  root.replaceChildren();
  root.hidden = true;
  const toasts = document.getElementById('toasts');
  if (toasts) toasts.replaceChildren();
  requestLog.length = 0;
  if (requestLogUrl) { try { URL.revokeObjectURL(requestLogUrl); } catch { /* ignore */ } requestLogUrl = null; }
  document.body.classList.remove('busy');
  if (app.mode === 'connected') hideBanner();                 // it named the workbook and the account
  state = freshState();
  setYearHeader(null);
  try { if (location.hash) history.replaceState(null, '', location.pathname); } catch { /* ignore */ }
}
/** "Change year" in the header: back to the picker without another sign-in. Never while something is being written. */
async function changeYear() {
  if (!app.gate.check()) return;
  const session = state.session;
  if (!session || session.closed) { showYearPicker(); return; }
  const saving = () => isBusy() || state.settingsSaving || Boolean(state.entryCtl && state.entryCtl.state === 'saving') || Boolean(state.editCtl && state.editCtl.state === 'saving');
  if (saving()) { toast('A change is still being saved or checked. Wait for it to finish, then change the year.', 'error'); return; }
  if (hasUnsaved()) {
    const label = yearLabel(state.year);
    const unconfirmed = Boolean((state.entryCtl && state.entryCtl.pending) || (state.editCtl && state.editCtl.pending));
    const parts = [`You have unfinished edits in ${label} that are not in the workbook.`];
    if (unconfirmed) parts.push('One save was sent but never confirmed, so it may or may not be in the workbook. It is kept with this year and checked (reading only) the next time you open it; it is not sent again by itself and is not carried into another year.');
    parts.push(`What you typed in the entry or correction form is kept on this device for ${label} and comes back when you open it again.`);
    if (state.settingsDirty) parts.push('A prior-year balance you typed and did not save is not kept.');
    parts.push(`Leave ${label}?`);
    const ok = await confirmDialog(parts.join(' '), { okLabel: 'Change year', title: 'Unfinished edits' });
    if (!ok) return;
    if (state.session !== session || session.closed || !app.gate.check()) return;
    if (saving()) { toast('A change is still being saved or checked. Wait for it to finish, then change the year.', 'error'); return; }
  }
  closeYear();
  showYearPicker();
}

function showBanner(text) { const b = $('#mode-banner'); b.textContent = text; b.hidden = false; }
function hideBanner() { const b = $('#mode-banner'); b.textContent = ''; b.hidden = true; }
function showPilotBanner() {
  const b = $('#pilot-banner');
  const parts = [];
  if (CONFIG.pilot && CONFIG.pilot.writerModel === 'single') parts.push(CONFIG.pilot.note || 'Pilot: one designated writer at a time.');
  if (state.lockUnsupported) parts.push('This browser cannot make sure that only one tab writes to the workbook, so this page is read-only here: it shows the records, but it will not save anything and does not keep what is typed. To add or correct entries, use an up-to-date browser (a current Chrome, Edge, Firefox or Safari).');
  else if (state.secondaryTab) parts.push('TPAHA Treasurer is already open in another tab of this browser, so this tab is read-only: it shows the records, but it will not save anything and does not keep what is typed. Use the other tab. To write from this tab instead, close the other tab, then press Change year and open the year again.');
  if (!parts.length) { b.hidden = true; return; }
  b.replaceChildren(...parts.map(p => h('div', {}, p)));
  b.classList.toggle('warn-tab', state.secondaryTab);
  b.hidden = false;
}
function ctx() { return { user: app.gate && app.gate.account ? app.gate.account.username : '' }; }
/** Everything not yet confirmed in the workbook: typed entries, typed corrections (dialog open or not), unconfirmed attempts, a typed balance. */
function hasUnsaved() {
  return Boolean((state.entryCtl && state.entryCtl.hasUnsavedEdits) || (state.editCtl && state.editCtl.hasUnsavedEdits) || state.settingsDirty);
}
/** Writes are refused from a second tab of the same browser (pilot writer model). */
function tabAllowed() {
  if (!state.secondaryTab) return true;
  toast(state.lockUnsupported ? 'This page does not save: this browser cannot make sure that only one tab writes. Use an up-to-date browser.' : 'This tab does not save: TPAHA Treasurer is open in another tab of this browser. Use that tab.', 'error');
  return false;
}
/**
 * One complete operation at a time (review finding T1): while an add, correction, delete, finish, balance write
 * or repair is running, a second one is refused here, and the adapter itself queues anything that slips
 * through so that every operation reads fresh row positions before any positional request.
 */
function isBusy() { return state.busyCount > 0 || Boolean(state.wb && state.wb.busy); }
function writeAllowed() {
  if (!tabAllowed()) return false;
  if (isBusy()) { toast('Another change is still being saved or checked. Wait for it to finish, then try again.', 'error'); return false; }
  return true;
}
async function withBusy(fn) {
  const mine = state;                                    // the year this operation belongs to
  mine.busyCount += 1;
  renderBusy();
  try { return await fn(); } finally { mine.busyCount -= 1; if (mine === state) renderBusy(); }
}
function renderBusy() {
  const b = state.busyCount > 0;
  document.body.classList.toggle('busy', b);
  for (const el of document.querySelectorAll('#txn-table .btn-delete, #halt-banner .btn-repair, #btn-save-settings')) el.disabled = b;
  applyReadOnly();
}
/** Before the first Correct or Delete of a session: the member confirms nobody else is writing (pilot rule). */
async function confirmSoleWriter() {
  if (!CONFIG.pilot || CONFIG.pilot.writerModel !== 'single') return true;
  const mine = state;
  if (mine.writerAck) return true;
  if (app.env && app.env.writerAcknowledged()) return true;      // test mode only: older tests skip the question
  const ok = await confirmDialog('Pilot rule: one writer at a time. Is anyone else using this workbook right now: another member on this page, another device or tab, Excel, or the old script buttons? Corrections and deletes move rows, and two people changing rows at the same moment can affect the wrong row. Continue only if you are the only one writing.', { okLabel: 'I am the only one writing', title: 'One writer at a time' });
  if (mine !== state || !mine.session || mine.session.closed) return false;   // the year was closed while the question was open
  if (ok) mine.writerAck = true;
  return ok;
}

/** Identities whose second copy is a correction this page has not finished yet (load() must not report them as damage). */
function expectedDuplicateIdentities() {
  const ids = new Set();
  if (state.editCtl && state.editCtl.pending && state.editingRef) ids.add(identityOf(state.editingRef));
  const d = state.drafts && state.drafts.read();
  if (d && d.correction && d.correction.marker && d.correction.ref) ids.add(identityOf(d.correction.ref));
  return [...ids];
}
async function reload(message) {
  const session = state.session;
  if (!session || session.closed || !app.gate.check()) return false;
  try {
    state.loadError = null;
    const snap = await state.wb.load({ expectedDuplicates: expectedDuplicateIdentities() });   // never lifts a pause; may add one (duplicate copies found)
    if (session.closed) return false;
    state.snapshot = snap;
    state.monthCache.clear();
    state.annualCache = null;
    if (app.mode === 'connected') {
      const when = snap.meta && snap.meta.lastModifiedDateTime ? new Date(snap.meta.lastModifiedDateTime).toLocaleString() : 'unknown';
      showBanner(`Connected to ${snap.meta && snap.meta.name ? snap.meta.name : state.workbook.name} · last changed ${when} · ${app.gate.account ? app.gate.account.username : ''}`);
      if (snap.meta && snap.meta.name) state.workbook.name = snap.meta.name;
    }
    for (const n of snap.notices || []) toast(n, 'info');
    if (state.wb.halted) { persistIncident(); await checkResolution({ quiet: true }); }
    if (session.closed) return false;
    renderIncident();
    renderReportBanner();
    fillCategories(field($('#entry-form'), 'category'), field($('#entry-form'), 'type').value);
    renderList();
    renderTab();
    renderWorkbookInfo();
    if (message) toast(message);
    return true;
  } catch (e) {
    if (session.closed) return false;
    console.error(e);
    state.loadError = e;
    if (!state.shown) return false;                                   // a year being opened: the screen that replaces it explains
    if (state.wb.yearFailure) { showAccessError(e); return false; }   // the workbook behind this year is no longer this year's: stop
    toast(`Could not read the workbook: ${e.message}`, 'error');
    $('#list-summary').textContent = `Could not read the workbook: ${e.message}`;
    return false;
  }
}

// ---- shared form helpers -----------------------------------------------------------------
function fillCategories(select, type) {
  const names = type === 'Deposit' ? DEPOSIT_CATEGORIES : type === 'Withdrawal' ? WITHDRAWAL_CATEGORIES : [];
  const current = select.value;
  select.replaceChildren(h('option', { value: '' }, 'Choose a category'), ...names.map(n => h('option', { value: n }, n)));
  if (names.includes(current)) select.value = current;
}
function showErrors(form, errors) {
  for (const e of form.querySelectorAll('.error')) e.remove();
  for (const [name, msg] of Object.entries(errors || {})) {
    const input = field(form, name);
    if (input && input.closest('.field')) input.closest('.field').append(h('span', { className: 'error', role: 'alert' }, msg));
  }
}
function formValues(form) { return Object.fromEntries(new FormData(form).entries()); }
const describeTxn = t => t ? `#${t.id} · ${fmtDate(t.date, 'long')} · ${t.description} · ${fmtMoney(toCents(t.amount))} · ${t.type} · ${t.category}` : '';

function saveStateText(c) {
  switch (c.state) {
    case 'unsaved': return c.pending ? 'Unsaved changes (an earlier attempt is still unconfirmed; Save checks the workbook first)' : 'Unsaved changes';
    case 'saving': return c.phase === 'checking' ? 'Checking the workbook (reading only)…' : c.phase === 'resuming' ? 'Finishing the earlier attempt…' : 'Saving to the workbook…';
    case 'saved': {
      const r = c.result || {};
      const t = r.txn || r;
      const id = t && t.id ? `#${t.id}` : '';
      const extra = r.renumberedFrom ? ` (number changed from #${r.renumberedFrom} because another entry took it at the same time)` : '';
      return `Saved to workbook${id ? ' · ' + id : ''}${extra}`;
    }
    case 'failed': {
      const e = c.error || {};
      const retry = e.retryAfter ? ` Microsoft asked to wait ${e.retryAfter} s before trying again.` : '';
      if (c.incomplete) return `Not finished: ${e.message}`;
      if (c.checkFailed) {
        const again = c.checkFailed.blocked ? 'Reload the page, then press "Check workbook" again: this page stopped sending requests after that session error.' : 'Press "Check workbook" to read again.';
        return `Could not check the workbook: ${c.checkFailed.message || 'unknown error'} Your earlier save attempt remains unconfirmed; the check wrote nothing. ${again}`;
      }
      return c.needsVerification
        ? `Could not save: the answer from Microsoft was lost, so this may or may not be in the workbook.${retry} Press "Check workbook" (reads only) or Save: the page checks the workbook before it writes anything.`
        : `Could not save: ${e.message || 'unknown error'}${retry}`;
    }
    case 'conflict': return c.conflict && c.conflict.name === 'MarkerCollisionError' ? `Could not save: ${c.conflict.message}` : `Someone else changed this record: ${c.conflict ? c.conflict.message : ''}`;
    default: return '';
  }
}

// ---- drafts (entry + correction, with their unconfirmed operations) ----------------------
/** The single persisted record for both forms; each part is kept or dropped on its own (T4). Never cleared from one form's success path. */
function persistDraft() {
  if (!state.drafts || !state.owner) return;             // a read-only view never touches the writer's record
  const e = state.entryCtl, c = state.editCtl;
  const rec = combineDrafts({
    entry: e ? { draft: e.draft, state: e.state, pending: e.pending } : null,
    correction: c && state.editingRef ? { ref: state.editingRef, draft: c.draft, pending: c.pending, hasUnsavedEdits: c.hasUnsavedEdits } : null,
  });
  if (!rec) { state.drafts.clear(); state.draftStored = null; return; }
  try { state.draftStored = state.drafts.write(rec) === true; }
  catch (err) {
    state.draftStored = false;                           // the lock screen must not promise this text back
    if (err instanceof DraftStorageError && !state.draftWarned) { state.draftWarned = true; toast(err.message, 'error'); }
  }
}
function restoreDraft() {
  const d = state.drafts.read();
  if (!d) return;
  if (d.entry || d.pending) {
    const entry = d.entry || d.pending.payload;
    const form = $('#entry-form');
    for (const [k, v] of Object.entries(entry)) { const el = field(form, k); if (el && k !== 'category') el.value = v; }
    fillCategories(field(form, 'category'), entry.type);
    if (entry.category) field(form, 'category').value = entry.category;
    state.entryCtl.edit(entry);
    if (d.pending && d.pending.marker && d.pending.payload) {
      state.entryCtl.restorePending(d.pending);
      toast('An earlier save attempt was never confirmed. Checking the workbook (reading only)…', 'info');
      state.entryCtl.check().then(afterEntryCheck);
    } else {
      toast('Restored what you typed earlier. It is not in the workbook until you press Save.', 'info');
    }
  }
  if (d.correction && d.correction.ref) {
    const { ref, marker, payload, draft } = d.correction;
    openEdit(ref, { reset: false });
    const form = $('#edit-form');
    const shown = draft || payload;
    for (const [k, v] of Object.entries(shown)) { const el = field(form, k); if (el && k !== 'category') el.value = v; }
    fillCategories(field(form, 'category'), shown.type);
    if (shown.category) field(form, 'category').value = shown.category;
    if (draft) state.editCtl.edit(draft);
    if (marker && payload) {
      state.editCtl.restorePending({ marker, payload });
      toast(`An earlier correction to #${ref.id} was never confirmed. Checking the workbook (reading only)…`, 'info');
      state.editCtl.check().then(afterEditCheck);
    }
  }
}

// ---- entry form ----------------------------------------------------------------------------
function buildEntryForm() {
  const form = $('#entry-form');
  const stateEl = $('#save-state');
  const actions = $('#save-actions');
  const submit = $('#btn-submit');
  state.entryCtl = new SaveController({
    perform: (draft, { marker }) => withBusy(() => state.wb.addTransaction(draft, { marker, ...ctx() })),
    inspect: (payload, { marker }) => state.wb.inspectAppend(marker, payload),
    resume: (payload, { marker }) => withBusy(() => state.wb.completeAppend(marker, payload)),
    makeMarker,                                          // ISO 8601 with nine fraction digits, unique per operation (T3)
    onChange: c => {
      stateEl.dataset.state = c.state;
      stateEl.textContent = saveStateText(c);
      submit.disabled = state.secondaryTab || c.state === 'saving' || c.state === 'idle' || c.state === 'saved';
      submit.textContent = c.state === 'saving' ? (c.phase === 'checking' ? 'Checking…' : 'Saving…') : (c.incomplete ? 'Finish saving' : 'Save to workbook');
      actions.replaceChildren();
      if (c.state === 'failed') {
        actions.append(h('button', { type: 'button', id: 'btn-retry', className: 'btn', onClick: () => { if (writeAllowed()) state.entryCtl.retry().then(afterEntrySave); } }, c.incomplete ? 'Finish' : 'Retry'));
        if (c.pending) actions.append(h('button', { type: 'button', id: 'btn-verify', className: 'btn btn-primary', onClick: () => state.entryCtl.check().then(afterEntryCheck) }, 'Check workbook'));
      }
      persistDraft();
    },
  });
  // Dates belong to the opened year: the picker is limited to it, and today is offered only when it falls inside it.
  const today = todayIso();
  const dateInput = field(form, 'date');
  dateInput.min = `${state.year}-01-01`;
  dateInput.max = `${state.year}-12-31`;
  dateInput.value = today.startsWith(`${state.year}-`) ? today : '';
  field(form, 'type').addEventListener('change', () => fillCategories(field(form, 'category'), field(form, 'type').value));
  form.addEventListener('input', () => {
    const v = formValues(form);
    if (!v.description && !v.amount && !v.category && !v.chequeNum && !v.notes && !state.entryCtl.draft) return;   // nothing typed yet
    if (!same(v, state.entryCtl.draft)) state.entryCtl.edit(v);
  });
  form.addEventListener('submit', async e => {
    e.preventDefault();
    if (!writeAllowed()) return;
    const v = formValues(form);
    const check = validateEntry({ year: state.year }, v);
    showErrors(form, check.ok ? {} : check.errors);
    if (!check.ok) return;
    if (!same(v, state.entryCtl.draft)) state.entryCtl.edit(v);   // an unchanged form is not a new edit
    const reserved = reserveReportFormatting([monthOfIso(v.date)]);
    const r = await state.entryCtl.submit();
    if (r.ignored) { releaseReportFormatting(reserved); return; }
    afterEntrySave(r, reserved);
  });
}
function afterEntryCheck(c) {
  if (!c || c.ignored) return;
  if (c.found && c.outcome === 'landed') afterEntrySave({ ok: true, result: c.result, resolvedPending: true, currentDraftSaved: c.currentDraftSaved });
  else if (c.error instanceof UnresolvedOperationError) showIncident();
  else if (c.error) toast(`Could not check the workbook: ${c.error.message}`, 'error');
}
async function afterEntrySave(r, reserved = []) {
  if (!r || r.ignored) return;
  const c = state.entryCtl;
  const form = $('#entry-form');
  if (r.ok) {
    const res = r.result || {};
    const txn = res.txn || res;
    noteReportFormatting(res);
    if (c.state === 'saved') {
      for (const name of ['category', 'amount', 'description', 'chequeNum', 'notes']) field(form, name).value = '';
      fillCategories(field(form, 'category'), field(form, 'type').value);
      showErrors(form, {});
      persistDraft();                                    // drops the saved entry only; a correction's draft or pending operation stays (T4)
      toast(`Saved to workbook · #${txn.id}`);
    } else {
      toast(`Saved to workbook · #${txn.id} (the earlier attempt). What you typed after it is still unsaved and stays on screen.`, 'info');
    }
    if (r.resolvedPending && res.alreadyExisted) toast('The earlier attempt had reached the workbook. Nothing was written twice.', 'info');
    for (const w of res.warnings || []) toast(w, 'info');
    await reload();
    if (res.renumberedFrom) toast(`Another entry took #${res.renumberedFrom} at the same moment; yours is #${txn.id}.`, 'info');
  } else if (r.error instanceof UnresolvedOperationError) {
    showIncident();
  } else if (r.error instanceof VerificationError) {
    toast(r.error.message, 'error');
    await reload();
  }
  if (state.entryCtl.state === 'conflict') releaseReportFormatting(reserved);   // refused before anything was written
}

// ---- list ----------------------------------------------------------------------------------
function buildSearch() {
  const form = $('#search-form');
  form.addEventListener('input', renderList);
  form.addEventListener('submit', e => { e.preventDefault(); renderList(); });
}
function filteredTransactions() {
  if (!state.snapshot) return [];
  const form = $('#search-form');
  const from = field(form, 'from').value, to = field(form, 'to').value, text = field(form, 'text').value.trim().toLowerCase();
  return state.snapshot.transactions
    .filter(t => (!from || t.date >= from) && (!to || t.date <= to))
    .filter(t => !text || `${t.description} ${t.chequeNum} ${t.amount} ${t.category} ${t.id}`.toLowerCase().includes(text))
    .sort((a, b) => b.date.localeCompare(a.date) || b.id - a.id);
}
function renderList() {
  const rows = filteredTransactions();
  const table = $('#txn-table');
  table.querySelector('thead').replaceChildren(h('tr', {}, h('th', {}, 'Date'), h('th', {}, 'Description'), h('th', { className: 'num' }, 'Amount'), h('th', {}, 'Type · Category'), h('th', {}, 'Cheque'), h('th', {}, 'ID'), h('th', {}, '')));
  table.querySelector('tbody').replaceChildren(...rows.map(t => h('tr', { dataset: { id: String(t.id) } },
    h('td', {}, fmtDate(t.date, 'long')),
    h('td', {}, t.description, t.notes ? h('div', { className: 'small muted' }, t.notes) : null),
    h('td', { className: `num ${t.type === 'Deposit' ? 'dep' : 'wd'}` }, fmtMoney(toCents(t.amount))),
    h('td', {}, `${t.type} · ${t.category}`),
    h('td', {}, t.chequeNum || ''),
    h('td', {}, `#${t.id}`),
    h('td', { className: 'row', style: 'gap:.3rem;flex-wrap:nowrap' },
      h('button', { type: 'button', className: 'btn btn-sm btn-edit', onClick: async () => { if (tabAllowed() && await confirmSoleWriter()) openEdit(t); } }, 'Correct'),
      h('button', { type: 'button', className: 'btn btn-sm btn-danger btn-delete', disabled: state.busyCount > 0, onClick: () => deleteTxn(t) }, 'Delete')))));
  $('#list-summary').textContent = state.snapshot ? `${rows.length} of ${state.snapshot.transactions.length} transactions shown · read ${new Date(state.snapshot.loadedAt).toLocaleTimeString()}` : '';
  applyReadOnly();
}

function conflictDialog(err, { onReload }) {
  const cur = err.current;
  const dlg = h('dialog', { className: 'confirm conflict' },
    h('h3', {}, 'Someone else changed this record'),
    h('p', {}, err.reason === 'missing' ? (err.message || 'This record no longer exists in the workbook. It may have been deleted by another member or in Excel.') : 'The record in the workbook is different from the one you loaded, so nothing was changed.'),
    cur ? h('dl', { className: 'kv' }, h('dt', {}, 'Now in workbook'), h('dd', {}, describeTxn(cur))) : null,
    h('div', { className: 'row-end' },
      h('button', { type: 'button', className: 'btn', onClick: () => dlg.close() }, 'Cancel'),
      h('button', { type: 'button', className: 'btn btn-primary btn-reload', onClick: () => { dlg.close(); onReload(); } }, 'Reload')));
  dlg.addEventListener('close', () => dlg.remove());
  document.body.append(dlg);
  dlg.showModal();
}

async function deleteTxn(t) {
  if (!writeAllowed() || !(await confirmSoleWriter())) return;
  const ok = await confirmDialog(`Delete transaction ${describeTxn(t)} from the workbook?`, { okLabel: 'Delete from workbook', danger: true });
  if (!ok) return;
  if (!writeAllowed()) return;                           // something may have started while the dialog was open
  const reserved = reserveReportFormatting([monthOfIso(t.date)]);
  try {
    const r = await withBusy(() => state.wb.deleteTransaction(t));
    noteReportFormatting(r);
    toast(`Deleted #${t.id}`);
    for (const n of r.notices || []) toast(n, 'info');
    await reload();
  } catch (e) {
    if (e instanceof ConflictError) { releaseReportFormatting(reserved); conflictDialog(e, { onReload: () => reload() }); }
    else if (e instanceof UnresolvedOperationError) showIncident();
    else { toast(e.message, 'error'); await reload(); }
  }
}

// ---- incidents (unresolved changes): paused until verified -------------------------------------
function persistIncident() {
  if (!state.incidents || !state.owner) return;          // a read-only view never writes or clears the writer's record
  const rec = state.wb.incident;
  if (!rec) { state.incidents.clear(); return; }
  if (!state.incidents.write(rec)) toast('This browser could not keep the record of the unresolved change (storage full or blocked). It stays paused on this page; note the details before closing.', 'error');
}
function showIncident() {
  persistIncident();
  state.lastChecks = null;
  renderIncident();
  $('#halt-banner').scrollIntoView({ block: 'nearest' });
}
/** Read-only: asks the adapter whether the documented resolution conditions hold now. */
async function checkResolution({ quiet = false } = {}) {
  try {
    const v = await state.wb.verifyResolution();
    state.lastChecks = v;
    persistIncident();
    if (v.resolved && !quiet) toast('Verified: the unresolved change is resolved. Saving is enabled again.');
    else if (!quiet) toast(v.inconclusive ? 'Could not verify everything from the table alone; see the details.' : 'Not resolved yet; see which checks still fail.', 'info');
    return v;
  } catch (e) { toast(`Could not check the workbook: ${e.message}`, 'error'); return null; }
}
function dismissIncident() {
  if (state.wb.halted || !state.owner) return;
  state.wb.incident = null;
  state.incidents.clear();
  state.repaired.clear();
  state.lastChecks = null;
  renderIncident();
}
function renderIncident() {
  const inc = state.wb.incident;
  const b = $('#halt-banner');
  if (!inc) { b.hidden = true; b.classList.remove('resolved'); b.replaceChildren(); return; }
  const d = inc.details || {};
  const paused = Boolean(state.wb.halted);
  b.classList.toggle('resolved', !paused);
  const items = [];
  const repairButton = (key, label, action, danger = false) => state.repaired.has(key)
    ? h('span', { className: 'ok' }, ' Done.')
    : h('button', { type: 'button', className: `btn btn-sm ${danger ? 'btn-danger' : ''} btn-repair`, dataset: { repair: key }, onClick: action }, label);
  if (paused) {
    if (d.victim) {
      const key = `restore:${identityOf(d.victim)}`;
      items.push(h('li', {}, `Row removed by this change (values as this device last saw them; a newer change by someone else would not be included): ${describeTxn(d.victim)}. `,
        d.victim.values ? repairButton(key, `Restore #${d.victim.id} as last seen`, () => repairRestore(d.victim, key)) : null));
    } else if (inc.kind === 'wrong-row-deleted') {
      items.push(h('li', {}, 'The row that was removed could not be identified from the table. Compare with Excel\'s version history.'));
    }
    if (d.removedByOthers && d.removedByOthers.length) items.push(h('li', {}, `Removed by someone else meanwhile: ${d.removedByOthers.map(describeTxn).join('; ')}.`));
    if (d.missing && d.missing.length && !d.victim) items.push(h('li', {}, `Missing since the change: ${d.missing.map(describeTxn).join('; ')}.`));
    if (d.copies && d.copies.length) {
      const byFp = new Map();
      for (const c of d.copies) byFp.set(c.fingerprint, [...(byFp.get(c.fingerprint) || []), c]);
      items.push(h('li', {}, `Copies of #${d.id ?? d.copies[0].id} now in the workbook:`, h('ul', {}, [...byFp.values()].map(group => {
        const c = group[0];
        const tag = c.fingerprint === d.newFingerprint ? ' (your correction)' : c.fingerprint === d.oldFingerprint ? ' (old content)' : '';
        const key = `remove:${identityOf(c)}|${c.fingerprint}`;
        return group.length > 1
          ? h('li', {}, `${group.length} identical copies: ${describeTxn(c)}${tag} `, repairButton(key, 'Remove one of the identical copies', () => repairRemoveCopy(c, key, { allowIdentical: true }), true))
          : h('li', {}, `${describeTxn(c)}${tag} `, repairButton(key, 'Remove this copy', () => repairRemoveCopy(c, key), true));
      }))));
    } else if (d.duplicateCopy && d.identity && d.oldFingerprint) {
      const old = state.snapshot && state.snapshot.transactions.find(t => identityOf(t) === d.identity && t.fingerprint === d.oldFingerprint);
      const key = `remove:${d.identity}|${d.oldFingerprint}`;
      items.push(h('li', {}, `Your correction to #${d.id} is saved, but the OLD copy of #${d.id} may still be present${old ? ` (${describeTxn(old)})` : ''}. `,
        repairButton(key, `Remove the old copy of #${d.id}`, () => repairRemoveCopy({ id: d.id, timestamp: d.timestamp, fingerprint: d.oldFingerprint, ...(old || {}) }, key), true)));
    }
    if (d.possiblyAffected) items.push(h('li', {}, `Renumbered by mistake: ${describeTxn(d.possiblyAffected)} was #${d.previousNumber} and now carries #${d.number}. Restore its number in Excel, then check again.`));
  }
  const checks = state.lastChecks || (inc.checks ? { checks: inc.checks, resolved: inc.resolved, inconclusive: false } : null);
  const checksEl = checks && checks.checks.length ? h('ul', { className: 'checks', id: 'incident-checks' }, checks.checks.map(c => h('li', { dataset: { ok: String(c.ok) } },
    h('span', { className: c.ok === true ? 'ok' : c.ok === false ? 'no' : 'unknown' }, c.ok === true ? 'OK' : c.ok === false ? 'Not yet' : 'Cannot tell'), ` · ${c.name}${c.detail ? ` (${c.detail})` : ''}`))) : null;
  const actions = [];
  if (paused) {
    actions.push(h('button', { type: 'button', className: 'btn btn-primary btn-check-resolution', onClick: async () => { await checkResolution(); renderIncident(); } }, 'Check whether this is resolved'));
    if (checks && checks.inconclusive) actions.push(h('button', { type: 'button', className: 'btn btn-acknowledge', onClick: acknowledgeIncident }, 'I checked the workbook in Excel; mark as resolved'));
    actions.push(h('button', { type: 'button', className: 'btn btn-reload', onClick: () => reload('Refreshed from the workbook') }, 'Refresh (stays paused)'));
  } else {
    actions.push(h('button', { type: 'button', className: 'btn btn-primary btn-dismiss', onClick: dismissIncident }, 'Dismiss'));
  }
  b.replaceChildren(
    h('strong', {}, paused ? 'Changes are paused. ' : `Resolved (${inc.resolution === 'acknowledged' ? 'acknowledged by a member' : 'verified against the workbook'}). Saving is enabled again. `),
    h('span', {}, inc.message),
    items.length ? h('ul', { className: 'halt-details' }, items) : null,
    checksEl,
    paused ? h('p', { className: 'small' }, 'Nothing is repaired automatically. A repair happens only when you press one of the buttons above and confirm. Refresh and reloading the page keep this pause; it ends only when the checks above pass, or when nothing can be checked and you confirm you compared the workbook with Excel\'s version history.') : null,
    h('div', { className: 'row' }, actions));
  b.hidden = false;
  applyReadOnly();
}
async function acknowledgeIncident() {
  const ok = await confirmDialog('Mark this as resolved? Do this only after comparing the transaction table with Excel\'s version history and fixing anything missing. The app could not verify it from the table alone.', { okLabel: 'Mark as resolved', danger: true, title: 'Acknowledge' });
  if (!ok) return;
  try { await state.wb.acknowledgeIncident({ confirm: true, by: ctx().user }); persistIncident(); renderIncident(); toast('Marked as resolved. Saving is enabled again.'); }
  catch (e) { toast(e.message, 'error'); }
}
async function repairRestore(victim, key) {
  if (!writeAllowed()) return;
  const ok = await confirmDialog(`Add this row back exactly as this device last saw it? ${describeTxn(victim)}. If someone changed it after that, their change is not included; check Excel's version history first if unsure.`, { okLabel: 'Restore row' });
  if (!ok) return;
  if (!writeAllowed()) return;
  try {
    const t = await withBusy(() => state.wb.reappendRow(victim.values, { confirm: true }));
    state.repaired.add(key);
    toast(`Restored #${t.id}`);
    await checkResolution({ quiet: true });
    await reload();
  } catch (e) { if (e instanceof UnresolvedOperationError) showIncident(); else toast(e.message, 'error'); }
}
async function repairRemoveCopy(copy, key, { allowIdentical = false } = {}) {
  if (!writeAllowed()) return;
  const ok = await confirmDialog(`Remove ${allowIdentical ? 'one of the identical copies' : 'this copy'} from the workbook? ${describeTxn(copy) || `#${copy.id}`}`, { okLabel: 'Remove copy', danger: true });
  if (!ok) return;
  if (!writeAllowed()) return;
  try {
    const r = await withBusy(() => state.wb.removeCopy(identityOf(copy), copy.fingerprint, { confirm: true, allowIdentical }));
    if (r.removed) { state.repaired.add(key); toast('Copy removed'); for (const n of r.notices || []) toast(n, 'info'); await checkResolution({ quiet: true }); await reload(); }
    else toast(`Nothing was removed (${r.reason === 'not-found' ? 'that copy is no longer there' : r.reason === 'multiple' ? 'there is more than one identical copy' : r.reason === 'moving' ? 'the table kept changing' : 'the delete did not reach the workbook'}). Press Refresh and look again.`, 'error');
  } catch (e) { if (e instanceof UnresolvedOperationError) showIncident(); else toast(e.message, 'error'); }
}

// ---- unfinished monthly report formatting ----------------------------------------------------
const REPORT_INTERRUPTED = 'A change was interrupted before the monthly report rows were updated. Your transactions are unaffected; only which rows the monthly sheets show may be out of date.';
/**
 * Written BEFORE the first workbook change, not after it (review W2). If this page closes between the
 * transaction landing and the formatting finishing, the months are already recorded and the next visit offers
 * to finish them. Nothing is rendered here, so an ordinary save shows no banner on its way past.
 *
 * Returns only the months this call ADDED, never months that were already outstanding (review W2b), so a call
 * that turns out to write nothing can release its own reservation without erasing an older, still-unfinished
 * reminder for the same month. Only verified completion clears that, through noteReportFormatting.
 */
function reserveReportFormatting(months) {
  const wanted = [...new Set((months || []).filter(m => m >= 1 && m <= 12))];
  if (!wanted.length || !state.reportFmt) return [];
  try {
    const { rec, added } = state.reportFmt.reserve(wanted, REPORT_INTERRUPTED, 'interrupted');
    state.reportFmtRec = rec;
    return added;
  } catch (e) {
    if (e instanceof ReportFormattingStorageError && !state.reportFmtWarned) { state.reportFmtWarned = true; toast(e.message, 'error'); }
    state.reportFmtRec = e.fallback || { months: wanted, message: REPORT_INTERRUPTED, blockedBy: 'interrupted' };   // this page still knows
    return e.added || wanted;
  }
}
/**
 * Drops a reservation for an operation that provably wrote nothing. It is given only the months that operation
 * added, so an older reminder for the same month survives (review W2b).
 */
function releaseReportFormatting(months) {
  if (!months || !months.length || !state.reportFmt) return;
  state.reportFmtRec = state.reportFmt.remove(months);
  renderReportBanner();
}
/**
 * Records what a finished operation managed to format and what it did not, then shows it. Months are cleared
 * only on verified completion. This never runs anything: a member presses the button.
 */
function noteReportFormatting(result) {
  if (!result || !state.reportFmt) return;
  const unfinished = result.reportFormatting;
  try {
    if (unfinished && unfinished.pending) state.reportFmtRec = state.reportFmt.add(unfinished.months, unfinished.message, unfinished.blockedBy);
    else if (result.formattedMonths) state.reportFmtRec = state.reportFmt.remove(result.formattedMonths);
  } catch (e) {
    if (e instanceof ReportFormattingStorageError && !state.reportFmtWarned) { state.reportFmtWarned = true; toast(e.message, 'error'); }
  }
  renderReportBanner();
}
function renderReportBanner() {
  const b = $('#report-banner');
  if (!b) return;
  const rec = state.reportFmtRec;
  if (!rec) { b.hidden = true; b.replaceChildren(); return; }
  const names = rec.months.map(m => MONTH_NAMES[m - 1]).join(', ');
  const sheets = rec.months.length === 1 ? 'the monthly report sheet' : 'the monthly report sheets';
  const what = rec.blockedBy === 'sorted-table'
    ? `The sorted helper table that ${sheets} for ${names} read could not be confirmed, so the rows were left alone rather than set from figures that may be out of date. Finishing will rebuild that helper table first, then set the rows.`
    : `What is left is only which rows are shown on ${sheets} for ${names}. Until it is done, a transaction can sit in a hidden row when that sheet is opened or printed in Excel, even though this website shows it.`;
  b.replaceChildren(
    h('strong', {}, rec.message || 'Excel report formatting still needs updating.'),
    h('p', { className: 'small' }, `${what} Your transactions are not touched by this: finishing writes to the helper table and the monthly sheets only, never to the transaction table, so it cannot add or remove a transaction however many times it runs.`),
    h('div', { className: 'row' }, h('button', { type: 'button', className: 'btn btn-primary btn-finish-report', onClick: finishReportFormatting }, 'Finish report formatting')));
  b.hidden = false;
  applyReadOnly();
}
async function finishReportFormatting() {
  if (!state.reportFmtRec || !writeAllowed()) return;
  const months = state.reportFmtRec.months;
  try {
    const r = await withBusy(() => state.wb.finishReportRows(months));
    if (r.ok) {
      state.reportFmtRec = state.reportFmt.remove(months);
      toast(r.repairedSortedTable ? 'Helper table rebuilt and Excel report formatting finished.' : 'Excel report formatting finished.');
    } else {
      try { state.reportFmtRec = state.reportFmt.add(months, state.reportFmtRec.message, r.blockedBy); } catch { /* already shown on this page */ }
      toast(`Still not finished: ${r.error}`, 'error');
    }
  } catch (e) {
    toast(`Still not finished: ${e.message}`, 'error');
  }
  renderReportBanner();
}

// ---- correct (edit) ------------------------------------------------------------------------
function buildEditDialog() {
  const dlg = $('#edit-dialog'), form = $('#edit-form'), stateEl = $('#edit-state'), actions = $('#edit-actions');
  state.editCtl = new SaveController({
    perform: draft => withBusy(() => state.wb.updateTransaction(state.editingRef, draft)),
    inspect: payload => state.wb.inspectCorrection(state.editingRef, payload),
    resume: payload => withBusy(() => state.wb.completeCorrection(state.editingRef, payload)),
    makeMarker: () => `correction:${state.editingRef ? identityOf(state.editingRef) : ''}:${Date.now()}`,
    onChange: c => {
      stateEl.dataset.state = c.state;
      stateEl.textContent = saveStateText(c);
      $('#btn-edit-save').disabled = state.secondaryTab || c.state === 'saving';
      $('#btn-edit-save').textContent = c.incomplete ? 'Finish saving' : 'Save to workbook';
      actions.replaceChildren();
      if (c.state === 'conflict') actions.append(h('button', { type: 'button', className: 'btn btn-reload', onClick: reloadEditedRecord }, 'Reload record'));
      if (c.state === 'failed') {
        actions.append(h('button', { type: 'button', className: 'btn btn-edit-retry', onClick: () => { if (writeAllowed()) state.editCtl.retry().then(afterEditSave); } }, c.incomplete ? 'Finish' : 'Retry'));
        if (c.pending) actions.append(h('button', { type: 'button', className: 'btn btn-primary btn-edit-verify', onClick: () => state.editCtl.check().then(afterEditCheck) }, 'Check workbook'));
      }
      persistDraft();
    },
  });
  field(form, 'date').min = `${state.year}-01-01`;
  field(form, 'date').max = `${state.year}-12-31`;
  field(form, 'type').addEventListener('change', () => fillCategories(field(form, 'category'), field(form, 'type').value));
  form.addEventListener('input', () => { const v = formValues(form); if (!same(v, state.editCtl.draft)) state.editCtl.edit(v); });
  form.addEventListener('submit', async e => {
    e.preventDefault();
    if (!writeAllowed()) return;
    const v = formValues(form);
    const check = validateEntry({ year: state.year }, v);
    showErrors(form, check.ok ? {} : check.errors);
    if (!check.ok) return;
    if (!same(v, state.editCtl.draft)) state.editCtl.edit(v);
    const reserved = reserveReportFormatting([monthOfIso(state.editingRef && state.editingRef.date), monthOfIso(v.date)]);
    const r = await state.editCtl.submit();
    if (r.ignored) { releaseReportFormatting(reserved); return; }
    afterEditSave(r, reserved);
  });
  $('#btn-edit-cancel').addEventListener('click', cancelEdit);
  dlg.addEventListener('cancel', e => { e.preventDefault(); cancelEdit(); });   // Escape goes through the same check
}
async function cancelEdit() {
  const dlg = $('#edit-dialog');
  if (state.editCtl.state === 'saving') { toast('Please wait for the save to finish.', 'info'); return; }
  if (state.editCtl.hasUnsavedEdits && !(await confirmDialog(state.editCtl.pending ? 'An attempt to save this correction was never confirmed. Discard it without checking the workbook?' : 'Discard the changes to this record? They are not in the workbook.', { okLabel: 'Discard', danger: true }))) return;
  state.editCtl.reset({ discardPending: true });
  state.editingRef = null;
  persistDraft();
  dlg.close();
}
/** The values a transaction puts into the Correct form, in the shape formValues() returns. */
const txnToForm = t => ({ date: t.date, type: t.type, category: t.category, amount: Number(t.amount).toFixed(2), description: String(t.description ?? ''), chequeNum: String(t.chequeNum ?? ''), notes: String(t.notes ?? '') });
/** Reloading a record must never throw away typed text without asking (review finding U1). */
function reloadChoiceDialog(fresh, typed) {
  return new Promise(resolve => {
    let done = false;
    const finish = v => { if (done) return; done = true; dlg.close(); resolve(v); };
    const dlg = h('dialog', { className: 'confirm reload-choice' },
      h('h3', {}, 'Keep what you typed, or use the workbook version?'),
      h('p', {}, 'This record was read again from the workbook and it differs from what is on your screen. Nothing is written until you press Save.'),
      h('dl', { className: 'kv' },
        h('dt', {}, 'Now in workbook'), h('dd', {}, describeTxn(fresh)),
        h('dt', {}, 'What you typed'), h('dd', {}, `${fmtDate(typed.date, 'long')} · ${typed.description} · ${fmtMoney(toCents(typed.amount))} · ${typed.type} · ${typed.category}`)),
      h('div', { className: 'row-end' },
        h('button', { type: 'button', className: 'btn btn-cancel', onClick: () => finish('cancel') }, 'Cancel'),
        h('button', { type: 'button', className: 'btn btn-use-workbook', onClick: () => finish('workbook') }, 'Use the workbook version'),
        h('button', { type: 'button', className: 'btn btn-primary btn-keep-typed', onClick: () => finish('keep') }, 'Keep what I typed')));
    dlg.addEventListener('close', () => { dlg.remove(); if (!done) { done = true; resolve('cancel'); } });
    document.body.append(dlg);
    dlg.showModal();
  });
}
async function reloadEditedRecord() {
  const ref = state.editingRef;
  if (!ref) return;
  await reload();
  const fresh = state.snapshot.transactions.find(x => x.id === ref.id && x.timestamp === ref.timestamp);
  if (!fresh) {
    state.editCtl.reset({ discardPending: true });
    state.editingRef = null;
    persistDraft();
    $('#edit-dialog').close();
    toast('That record no longer exists in the workbook.', 'error');
    return;
  }
  const typed = state.editCtl.draft;
  if (!typed || same(typed, txnToForm(fresh))) {
    openEdit(fresh);                                                  // nothing typed that reloading would lose
    toast('The record now shows the values in the workbook. Your change was not applied.', 'info');
    return;
  }
  const choice = await reloadChoiceDialog(fresh, typed);
  if (choice === 'cancel') return;                                    // the dialog stays exactly as it is
  if (choice === 'workbook') { openEdit(fresh); toast('The Correct form now shows the values in the workbook. What you had typed was replaced.', 'info'); return; }
  state.editingRef = fresh;                                           // keep the typed text, aimed at the version just read and shown
  state.editCtl.edit(typed);
  persistDraft();
  toast(`Your text is kept. Press Save to apply it to #${fresh.id} as it now stands in the workbook.`, 'info');
}
function openEdit(t, { reset = true } = {}) {
  state.editingRef = t;
  const form = $('#edit-form');
  $('#edit-title').textContent = `Correct transaction #${t.id}`;
  field(form, 'date').value = t.date;
  field(form, 'type').value = t.type;
  fillCategories(field(form, 'category'), t.type);
  field(form, 'category').value = t.category;
  field(form, 'amount').value = Number(t.amount).toFixed(2);
  field(form, 'description').value = t.description;
  field(form, 'chequeNum').value = t.chequeNum;
  field(form, 'notes').value = t.notes;
  showErrors(form, {});
  if (reset) state.editCtl.reset({ discardPending: true });
  if (!$('#edit-dialog').open) $('#edit-dialog').showModal();
}
function afterEditCheck(c) {
  if (!c || c.ignored) return;
  if (c.found && c.outcome === 'landed') afterEditSave({ ok: true, result: c.result, resolvedPending: true, currentDraftSaved: c.currentDraftSaved });
  else if (c.error instanceof UnresolvedOperationError) showIncident();
  else if (c.error) toast(`Could not check the workbook: ${c.error.message}`, 'error');
}
async function afterEditSave(r, reserved = []) {
  if (!r || r.ignored) return;
  const c = state.editCtl;
  if (r.ok) {
    const saved = r.result;
    noteReportFormatting(saved);
    if (saved && saved.id !== undefined) {
      state.editingRef = saved;      // later saves must target the corrected copy…
      persistDraft();                // …and the stored record must carry that reference with any newer draft (U1)
    }
    for (const w of saved.warnings || []) toast(w, 'info');
    for (const n of saved.notices || []) toast(n, 'info');
    if (c.state === 'saved') {
      $('#edit-dialog').close();
      state.editingRef = null;
      persistDraft();
      toast(`Saved to workbook · #${saved.id}`);
    } else {
      toast(`Saved to workbook · #${saved.id} (the earlier attempt). The changes you typed after it are still unsaved.`, 'info');
    }
    await reload();
  } else if (r.error instanceof UnresolvedOperationError) {
    showIncident();
  } else if (r.error instanceof VerificationError) {
    toast(r.error.message, 'error');
    await reload();
  }
  if (state.editCtl.state === 'conflict') releaseReportFormatting(reserved);   // nothing was written
}

// ---- months and annual (workbook figures) ------------------------------------------------
function docForCheck() {
  const s = state.snapshot;
  return { year: s.year, priorYearBalance: s.priorYearBalance, transactions: s.transactions.map(t => ({ ...t, number: t.id, createdAt: t.timestamp, deleted: false })) };
}
async function renderMonths() {
  const chips = $('#month-chips');
  chips.replaceChildren(...MONTH_NAMES.map((name, i) => h('button', { type: 'button', className: `chip${state.month === i + 1 ? ' active' : ''}`, dataset: { month: String(i + 1) }, onClick: () => { state.month = i + 1; renderMonths(); } }, name.slice(0, 3))));
  const view = $('#month-view');
  view.replaceChildren(h('p', { className: 'muted' }, 'Reading the workbook…'));
  let m;
  try {
    if (!state.monthCache.has(state.month)) state.monthCache.set(state.month, await state.wb.readMonth(state.month));
    m = state.monthCache.get(state.month);
  } catch (e) { view.replaceChildren(h('p', { className: 'warn' }, `Could not read the ${MONTH_NAMES[state.month - 1]} sheet: ${e.message}`)); return; }
  $('#month-source').textContent = `Workbook figures (${m.name} sheet)`;
  const app = monthView(docForCheck(), state.month);
  const agrees = toCents(m.subtotal.amount) === app.totals.amountCents && toCents(m.recon.closing) === app.recon.closingCents && CATEGORIES.every(c => toCents(m.subtotal.byCategory[c.name]) === app.totals.byCategory[c.name]);
  const check = $('#month-check');
  check.textContent = agrees ? 'Matches the app calculation' : 'Differs from the app calculation: the sorted table in the workbook may be out of date. Tell the treasurer.';
  check.className = agrees ? 'ok' : 'warn';
  const money = c => fmtMoney(toCents(c));
  const table = h('table', { id: 'month-table' },
    h('thead', {},
      h('tr', {}, h('th', { colspan: 4 }), h('th', { className: 'dep-head', colspan: 4 }, 'DEPOSITS'), h('th', { className: 'wd-head', colspan: 4 }, 'WITHDRAWALS'), h('th')),
      h('tr', {}, h('th', {}, 'Date'), h('th', {}, 'Description'), h('th', { className: 'num' }, 'Amount'), h('th', {}, 'Check#'), ...CATEGORIES.map(c => h('th', { className: 'num' }, c.name)), h('th', { className: 'num' }, 'Balance'))),
    h('tbody', {}, m.rows.length ? m.rows.map(r => h('tr', {},
      h('td', { className: 'date', dataset: { label: 'Date' } }, fmtDate(r.date)),
      h('td', { className: 'title', dataset: { label: 'Description' } }, r.description),
      h('td', { className: 'num', dataset: { label: 'Amount' } }, money(r.amount)),
      h('td', { className: r.chequeNum ? '' : 'empty', dataset: { label: 'Check#' } }, r.chequeNum),
      ...CATEGORIES.map(c => r.cells[c.name] === null ? h('td', { className: 'num empty', dataset: { label: c.name } }) : h('td', { className: `num ${DEPOSIT_CATEGORIES.includes(c.name) ? 'dep' : 'wd'}`, dataset: { label: c.name } }, money(r.cells[c.name]))),
      h('td', { className: `num ${r.net < 0 ? 'neg' : ''}`, dataset: { label: 'Balance' } }, money(r.net)),
    )) : h('tr', {}, h('td', { className: 'muted title', colspan: 13 }, 'No transactions this month.'))),
    h('tfoot', {}, h('tr', { className: 'subtotal' },
      h('td', { className: 'title' }, 'SUBTOTAL'), h('td', { className: 'empty' }),
      h('td', { className: 'num', dataset: { label: 'Amount', cat: 'amount' } }, money(m.subtotal.amount)), h('td', { className: 'empty' }),
      ...CATEGORIES.map(c => h('td', { className: 'num', dataset: { label: c.name, cat: c.name } }, money(m.subtotal.byCategory[c.name]))),
      h('td', { className: `num ${m.subtotal.net < 0 ? 'neg' : ''}`, dataset: { label: 'Balance', cat: 'net' } }, money(m.subtotal.net)))));
  const recon = h('dl', { className: 'kv recon', id: 'recon' },
    h('dt', {}, 'Opening Balance'), h('dd', { dataset: { recon: 'opening' } }, money(m.recon.opening)),
    h('dt', {}, 'Add: Total Deposits'), h('dd', { dataset: { recon: 'deposits' }, className: 'dep' }, money(m.recon.deposits)),
    h('dt', {}, 'Less: Total Expenses'), h('dd', { dataset: { recon: 'expenses' }, className: 'wd' }, money(m.recon.expenses)),
    h('dt', {}, 'Closing Balance'), h('dd', { dataset: { recon: 'closing' }, className: 'total' }, money(m.recon.closing)));
  view.replaceChildren(...[
    h('h2', {}, m.title || `${m.name} ${state.snapshot.year} Transactions`, h('span', { className: 'muted small' }, `${m.rows.length} transaction${m.rows.length === 1 ? '' : 's'}`)),
    m.truncated ? h('p', { className: 'warn small' }, 'The workbook sheet shows at most 30 transactions for a month; more exist in the transaction table.') : null,
    h('div', { className: 'table-wrap cards' }, table),
    h('h3', { style: 'margin-top:1rem' }, 'BANK RECONCILIATION'), recon,
    openingBlankNote(),
  ].filter(Boolean));   // replaceChildren would render a null as the text "null"
}
/** Compares the year totals and balances on the workbook's annual sheet with the same figures computed from the transaction table. */
function annualCheck(a) {
  const app = annualView(docForCheck());
  const rowFor = re => a.rows.find(x => re.test(String(x[0])));
  const year = re => { const r = rowFor(re); return r && r[13] !== '' && r[13] !== undefined ? toCents(r[13]) : null; };
  const bal = re => { const r = rowFor(re); return r && r[1] !== '' && r[1] !== undefined ? toCents(r[1]) : null; };
  const pairs = [
    ['Total income', year(/^Total Income/), app.yearTotalIncome], ['Total expenses', year(/^Total Expenses/), app.yearTotalExpenses], ['Net', year(/^Net/), app.yearNet],
    ['Opening balance', bal(/Opening/), app.openingCents], ['Closing balance', bal(/Closing/), app.closingCents],
  ];
  if (pairs.some(([, w]) => w === null)) return { ok: null, text: 'Could not compare with the app calculation: the annual sheet layout was not recognised.' };
  const diffs = pairs.filter(([, w, c]) => w !== c);
  return diffs.length
    ? { ok: false, text: `Differs from the app calculation (${diffs.map(([n, w, c]) => `${n}: workbook ${fmtMoney(w)}, app ${fmtMoney(c)}`).join('; ')}). The monthly sheets or the sorted table may be out of date. Tell the treasurer.` }
    : { ok: true, text: 'Matches the app calculation' };
}
async function renderAnnual() {
  const view = $('#annual-view');
  view.replaceChildren(h('p', { className: 'muted' }, 'Reading the workbook…'));
  let a;
  try { a = state.annualCache || (state.annualCache = await state.wb.readAnnual()); }
  catch (e) { view.replaceChildren(h('p', { className: 'warn' }, `Could not read the annual sheet: ${e.message}`)); return; }
  const money = v => (typeof v === 'number' ? fmtMoney(toCents(v)) : String(v ?? ''));
  const keyFor = label => /^Total Income/.test(label) ? 'income-year' : /^Total Expenses/.test(label) ? 'expenses-year' : /^Net/.test(label) ? 'net-year' : null;
  const tableRows = a.rows.filter(r => r.length >= 14 && !/Balance/.test(String(r[0])));
  const balances = a.rows.filter(r => /Balance/.test(String(r[0])));
  const check = annualCheck(a);
  const checkEl = $('#annual-check');
  checkEl.textContent = check.text;
  checkEl.className = check.ok === true ? 'ok' : check.ok === false ? 'warn' : 'muted';
  view.replaceChildren(
    h('h2', {}, `${a.year} Financial Summary`, h('span', { className: 'muted small' }, 'Workbook figures')),
    h('div', { className: 'table-wrap' }, h('table', { id: 'annual-table' },
      h('thead', {}, h('tr', {}, ...a.header.map((x, i) => h('th', { className: i ? 'num' : '' }, String(x))))),
      h('tbody', {}, ...tableRows.map(r => { const key = keyFor(String(r[0])); return h('tr', { className: key ? 'subtotal' : '' }, h('th', { scope: 'row' }, String(r[0])), ...r.slice(1, 13).map(v => h('td', { className: 'num' }, money(v))), h('td', { className: 'num', dataset: key ? { cell: key } : {} }, money(r[13]))); })))),
    h('dl', { className: 'kv recon' }, ...balances.flatMap(r => [h('dt', {}, String(r[0])), h('dd', { dataset: { cell: /Opening/.test(String(r[0])) ? 'opening' : 'closing' } }, money(r[1]))])),
    ...[openingBlankNote()].filter(Boolean));
}
function renderTab() {
  if (!state.snapshot) return;
  if (state.tab === 'months') renderMonths();
  if (state.tab === 'annual') renderAnnual();
  if (state.tab === 'settings') renderSettings();
}

// ---- settings -----------------------------------------------------------------------------
function buildSettings() {
  const form = $('#settings-form'), stateEl = $('#settings-state'), btn = $('#btn-save-settings');
  const input = field(form, 'priorYearBalance');
  const setState = (s, text) => { stateEl.dataset.state = s; stateEl.textContent = text; };
  // A typed balance is never kept as a draft and never saved by itself: say so while it is on screen (review 2026-12-13, section 3).
  const UNSAVED_BALANCE = `Unsaved changes. A balance you type is not kept: if the page locks (${idleMinutes()} minutes without activity), is closed or is left before you press Save to workbook, it has to be entered again.`;
  form.addEventListener('input', () => { state.settingsDirty = true; setState('unsaved', state.settingsSaving ? 'Saving the previous value… what you typed since is unsaved and is not kept if the page locks or is left.' : UNSAVED_BALANCE); });
  form.addEventListener('submit', async e => {
    e.preventDefault();
    if (!writeAllowed()) return;
    if (state.settingsSaving) return;                       // no duplicate submissions
    const raw = input.value;
    state.settingsSaving = true;
    btn.disabled = true;
    setState('saving', 'Saving to the workbook…');
    try {
      const v = await withBusy(() => state.wb.setPriorYearBalance(raw, state.snapshot.priorYearBalance));
      if (input.value !== raw) setState('unsaved', `Saved ${fmtMoney(toCents(v))} to the workbook. The value you typed since is not saved yet.`);
      else { state.settingsDirty = false; setState('saved', `Saved to workbook · ${fmtMoney(toCents(v))}`); }
      await reload();
    } catch (err) {
      if (err instanceof ConflictError) setState('conflict', `Someone else changed this record: ${err.message} Press Refresh, then try again.`);
      else if (err instanceof UnresolvedOperationError) { showIncident(); setState('failed', `Could not save: ${err.message}`); }
      else setState('failed', `Could not save: ${err.message}`);
    } finally {
      state.settingsSaving = false;
      btn.disabled = false;
    }
  });
  $('#btn-copy-log').addEventListener('click', async () => {
    const text = requestLogText();
    if (!text) { toast('No requests have been made yet.', 'info'); return; }
    try {
      if (!navigator.clipboard || !navigator.clipboard.writeText) throw new Error('no clipboard');
      await navigator.clipboard.writeText(text);
      toast(`Request log copied (${requestLog.length} entries).`);
    } catch {
      // The log lives on this page only (Diagnostics keeps its own), so it must stay reachable here.
      showRequestLog(true);
      const area = $('#request-log-text');
      area.focus();
      area.select();
      toast('Could not copy automatically. The log is shown below: it is selected, so copy it from there, or download it.', 'error');
    }
  });
  $('#btn-show-log').addEventListener('click', () => showRequestLog($('#request-log-panel').hidden));
}
let requestLogUrl = null;
/** Shows (or hides) the request log on the page with the download link pointing at the same text. */
function showRequestLog(show) {
  const panel = $('#request-log-panel');
  const btn = $('#btn-show-log');
  if (!show) { panel.hidden = true; btn.textContent = 'Show request log'; btn.setAttribute('aria-expanded', 'false'); return; }
  const text = requestLogText();
  $('#request-log-text').value = text || '(no requests have been made yet)';
  const link = $('#btn-download-log');
  try {
    if (requestLogUrl) URL.revokeObjectURL(requestLogUrl);
    requestLogUrl = URL.createObjectURL(new Blob([text], { type: 'text/plain;charset=utf-8' }));
    link.href = requestLogUrl;
    link.download = `tpaha-request-log-${new Date().toISOString().replace(/[:.]/g, '-').slice(0, 16)}.txt`;
    link.hidden = false;
  } catch { link.hidden = true; }
  panel.hidden = false;
  btn.textContent = 'Hide request log';
  btn.setAttribute('aria-expanded', 'true');
}
// A blank balance cell is not a confirmed zero. The page says which it is and never fills the cell in by itself.
const OPENING_BLANK = 'The prior-year balance has not been entered in this workbook yet, so the opening balance is counted as $0.00 for now.';
const openingBlankNote = () => (state.snapshot && state.snapshot.priorYearBalanceBlank ? h('p', { className: 'small warn', dataset: { note: 'opening-blank' } }, `${OPENING_BLANK} The treasurer enters the approved figure in Settings.`) : null);
function renderSettings() {
  const form = $('#settings-form');
  const isBlank = Boolean(state.snapshot.priorYearBalanceBlank);
  const input = field(form, 'priorYearBalance');
  if (!state.settingsDirty) input.value = isBlank ? '' : state.snapshot.priorYearBalance.toFixed(2);
  input.placeholder = isBlank ? 'not entered yet' : '';
  const note = $('#balance-note');
  note.textContent = isBlank ? `${OPENING_BLANK} A blank cell is not the same as a confirmed $0.00: enter the approved closing balance of the year before here once it is final, or type 0 only if it really is zero. Nothing is filled in automatically.` : '';
  note.hidden = !isBlank;
  const account = app.gate.account;
  $('#account-info').textContent = account ? `Signed in as ${account.name} (${account.username})${app.mode === 'test' ? ' · test mode: a made-up account, not a Microsoft sign-in' : ''}` : '';
  $('#lock-info').textContent = `This page asks for your Microsoft sign-in each time it is opened. It locks when you leave it, and after ${idleMinutes()} minutes without activity. Locking ends this page's access only: you stay signed in to Microsoft 365 in other tabs and apps, and other tabs stay open. To work as someone else, close this tab and open the page again.`;
  renderWorkbookInfo();
}
function renderWorkbookInfo() {
  const info = $('#workbook-info');
  const m = (state.snapshot && state.snapshot.meta) || {};
  info.replaceChildren(h('dl', { className: 'kv' },
    h('dt', {}, 'Financial year'), h('dd', {}, yearLabel(state.year)),
    h('dt', {}, 'Workbook'), h('dd', {}, m.name || state.workbook.name || ''),
    h('dt', {}, 'Last changed'), h('dd', {}, m.lastModifiedDateTime ? new Date(m.lastModifiedDateTime).toLocaleString() : ''),
    h('dt', {}, 'Where'), h('dd', {}, app.mode === 'test' ? 'In-memory sample (test mode)' : 'The club workbook set for this year in the site configuration; the same for every member and device'),
    h('dt', {}, 'Read'), h('dd', {}, state.snapshot ? new Date(state.snapshot.loadedAt).toLocaleTimeString() : ''),
    h('dt', {}, 'Writer model'), h('dd', {}, CONFIG.pilot && CONFIG.pilot.writerModel === 'single' ? 'Pilot: one designated writer at a time; simultaneous editing is not supported.' : 'not set')));
}

/** The page could not start at all (the sign-in library or a script did not load): say so, show nothing else. */
function showStartError(e) {
  console.error(e);
  try {
    setYearHeader(null);
    showGate(h('section', { className: 'card gate', id: 'start-error', role: 'alert' },
      h('h2', {}, 'TPAHA Treasurer could not start'),
      h('p', {}, 'Part of the page did not load. Check the connection, then reload. Nothing was opened and nothing was written.'),
      h('p', { className: 'small muted' }, String((e && e.message) || e).slice(0, 200)),
      h('div', { className: 'gate-actions' }, h('button', { type: 'button', className: 'btn btn-primary', id: 'btn-reload', onClick: () => location.reload() }, 'Reload'))));
  } catch { /* the document itself is not there */ }
}
main().catch(showStartError);
