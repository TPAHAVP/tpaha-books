// Sign-in wrapper around the vendored MSAL UMD build (window.msal). An empty clientId means local (test) mode.
//
// Files.ReadWrite.All (not Files.ReadWrite) since 2026-11-05: the club workbook lives in one member's OneDrive and
// every other member reaches it by drive id. Microsoft defines delegated Files.ReadWrite as "the signed-in user's
// files" and Files.ReadWrite.All as "all files the signed-in user can access"; with the narrower scope Graph answered
// 403 accessDenied for a member who could open the same file in Excel. Still delegated: the site acts only as the
// signed-in member and can open nothing that member cannot open in OneDrive themselves.
//
// Since 2026-12-13 the sign-in state is kept in the TAB (sessionStorage), not in the browser profile, for every
// page of the site. Closing the tab ends this site's access; it does not sign the member out of Microsoft 365
// and cannot close other tabs. What an earlier version left in localStorage is removed (this app's sign-in
// entries only: drafts, incident records and other sites' data are never touched).
//
// Two ways to use it:
//
// initAuth(config, { treasurer: true }) — the Treasurer. The account is handed over ONLY when Microsoft answered
//   an interactive redirect in this very document. A cached account, the first account found, a silent token or a
//   stored flag never sign the page in, so every new document (first visit, reload, restored or duplicated tab)
//   starts signed out. signIn() asks Microsoft for a fresh login (prompt=login). There is no sign-out: lock()
//   forgets this tab's tokens and leaves the Microsoft session alone. When Microsoft wants interaction again
//   getToken() reports `signInRequired` instead of navigating away by itself.
//
// initAuth(config) — Diagnostics and Winter Storage, as before: an account already signed in within this tab is
//   used, and they keep their own sign-out.
//
// The one registered redirect URI is the site root, which is the Treasurer page. It therefore handles EVERY
// callback first, exactly once, where it lands (no second navigation, so no loop); a callback that belongs to
// another tool is then handed back to that tool, which finds the account in the tab.
const SCOPES = ['Files.ReadWrite.All', 'User.Read'];
const RETURN_KEY = 'tpaha:auth:return-to';
const RETURN_TOOLS = new Set(['diagnostics.html', 'storage.html']);

const shape = a => (a ? { name: a.name || a.username, username: a.username, homeAccountId: a.homeAccountId, tenantId: a.tenantId, localAccountId: a.localAccountId } : null);
const hasAuthResponse = s => /(?:^|[#?&])(?:code|error)=/.test(String(s || ''));

function keysOf(storage) {
  const keys = [];
  try { for (let i = 0; i < storage.length; i++) { const k = storage.key(i); if (k !== null && k !== undefined) keys.push(k); } } catch { /* storage unavailable */ }
  return keys;
}
/**
 * Removes this app registration's MSAL entries from a storage area: keys that carry its client id or its tenant
 * id. Keys of this site's own data (`tpaha:…`: drafts, incidents, report reminders, Winter Storage) carry the
 * tenant id too and are never touched. MSAL's shared account index goes only when every account it lists
 * belonged to this organisation.
 */
function removeSignInState(storage, config) {
  if (!storage) return;
  const mine = k => !k.startsWith('tpaha:') && ((config.clientId && k.includes(config.clientId)) || (config.tenantId && k.includes(config.tenantId)));
  const keys = keysOf(storage);
  for (const k of keys) { if (mine(k)) { try { storage.removeItem(k); } catch { /* ignore */ } } }
  for (const k of keys) {
    if (!/^msal\.(\d+\.)?account\.keys$/.test(k)) continue;
    try {
      const list = JSON.parse(storage.getItem(k));
      if (Array.isArray(list) && config.tenantId && list.every(x => typeof x === 'string' && x.includes(config.tenantId))) storage.removeItem(k);
    } catch { /* not ours to judge */ }
  }
}
function describeRedirectError(e) {
  const code = String((e && (e.errorCode || e.code)) || 'sign_in_failed');
  const sub = String((e && e.subError) || '');
  const message = String((e && (e.errorMessage || e.message)) || '').slice(0, 300);
  const cancelled = /cancel/i.test(sub) || /user_cancel/i.test(code) || /AADSTS65004|user (has )?(cancel|declin)/i.test(message);
  return { code, message, cancelled };
}

export async function initAuth(config, { treasurer = false, env = {} } = {}) {
  if (!config.clientId) {
    return {
      mode: 'local', account: null,
      signIn: async () => {}, signOut: async () => {},
      getToken: async () => { throw new Error('Local mode has no OneDrive access.'); },
    };
  }
  const msal = env.msal || globalThis.msal;
  const loc = env.location || globalThis.location;
  const session = env.sessionStorage || globalThis.sessionStorage;
  const local = env.localStorage || globalThis.localStorage;
  if (!msal) throw new Error('The Microsoft sign-in library failed to load.');
  const redirectUri = new URL('./', loc.href).href;   // site root; must match the Entra app registration
  const pca = new msal.PublicClientApplication({
    auth: {
      clientId: config.clientId,
      authority: `https://login.microsoftonline.com/${config.tenantId || 'organizations'}`,
      redirectUri,
      postLogoutRedirectUri: redirectUri,
    },
    cache: { cacheLocation: 'sessionStorage' },
  });
  await pca.initialize();
  try { removeSignInState(local, config); } catch { /* an old sign-in left in localStorage is not read by this version either way */ }

  // The redirect answer, if this document was loaded by one: handled once, here, before anything else is decided.
  const attempted = hasAuthResponse(loc.hash) || hasAuthResponse(loc.search);
  let result = null;
  let redirectError = null;
  try { result = await pca.handleRedirectPromise({ navigateToLoginRequestUrl: false }); }
  catch (e) { redirectError = describeRedirectError(e); console.error('Sign-in redirect failed', redirectError.code); }

  const interactionNeeded = e => (msal.InteractionRequiredAuthError && e instanceof msal.InteractionRequiredAuthError)
    || /interaction_required|login_required|consent_required|no_tokens_found|invalid_grant|monitor_window_timeout|no_account/i.test((e && (e.errorCode || e.message)) || '');
  const tenantOf = a => config.tenantId || (a && a.tenantId) || '';
  const pageName = () => { try { return new URL(loc.href).pathname.split('/').pop() || ''; } catch { return ''; } };
  const takeReturn = () => { let v = null; try { v = session.getItem(RETURN_KEY); session.removeItem(RETURN_KEY); } catch { /* ignore */ } return v; };

  if (treasurer) {
    // A callback started by Diagnostics or Winter Storage: hand it back. Only those two pages, only when a
    // callback really arrived, and the marker is used once, so a fresh visit to the root can never bounce.
    const returnTo = takeReturn();
    if (attempted && returnTo && RETURN_TOOLS.has(returnTo) && pageName() !== returnTo) {
      loc.replace(new URL(returnTo, redirectUri).href);
      return { mode: 'onedrive', treasurer: true, navigating: true, account: null, tenantId: tenantOf(null), redirect: { attempted, error: redirectError }, signIn: async () => {}, lock: async () => {}, getToken: async () => new Promise(() => {}) };
    }
    const st = { account: result && result.account ? result.account : null, redirecting: false, locking: null };
    const signInRequired = message => Object.assign(new Error(message), { code: 'sign_in_required', status: 401, signInRequired: true });
    return {
      mode: 'onedrive', treasurer: true,
      /** The account of the interactive sign-in completed in this document, or null. */
      get account() { return shape(st.account); },
      tenantId: tenantOf(st.account),
      redirect: { attempted, error: redirectError },
      /** A fresh Microsoft login, returning to the registered root (this page). */
      async signIn() {
        if (st.locking) { try { await st.locking; } catch { /* best effort */ } }   // a lock still clearing must not wipe the new request
        st.redirecting = true;          // the page is about to leave for Microsoft: its request state must survive lock()
        try { session.removeItem(RETURN_KEY); } catch { /* ignore */ }
        try { await pca.loginRedirect({ scopes: SCOPES, prompt: 'login', redirectStartPage: redirectUri }); }
        catch (e) { st.redirecting = false; throw e; }
      },
      /** Silent renewal while signed in. Never navigates: when interaction is needed the page locks and asks. */
      async getToken() {
        if (!st.account) throw signInRequired('Not signed in.');
        try {
          return (await pca.acquireTokenSilent({ scopes: SCOPES, account: st.account })).accessToken;
        } catch (e) {
          if (interactionNeeded(e)) throw signInRequired('Your Microsoft sign-in has expired.');
          throw e;
        }
      },
      /**
       * Forgets this tab's sign-in for this app: no token is handed out afterwards and the cached tokens are
       * removed. It does not sign the member out of Microsoft 365. While signIn() is taking the page to
       * Microsoft the stored request is left alone, or the answer could not be matched when it comes back.
       */
      async lock() {
        st.account = null;
        if (st.redirecting) return;
        removeSignInState(session, config);                 // synchronous first: the page may be leaving
        const clearing = (async () => {
          try { await pca.clearCache(); } catch { /* best effort */ }
          if (!st.redirecting) removeSignInState(session, config);
        })();
        st.locking = clearing;
        try { await clearing; } finally { if (st.locking === clearing) st.locking = null; }
      },
    };
  }

  // ---- Diagnostics and Winter Storage ------------------------------------------------------------------
  let account = (result && result.account) || pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
  if (account) pca.setActiveAccount(account);
  const markReturn = () => { const page = pageName(); try { if (RETURN_TOOLS.has(page)) session.setItem(RETURN_KEY, page); } catch { /* ignore */ } };
  return {
    mode: 'onedrive',
    account: shape(account),
    tenantId: tenantOf(account),
    async signIn() {
      markReturn();
      await pca.loginRedirect({ scopes: SCOPES, redirectStartPage: loc.href, prompt: 'select_account' });
    },
    async signOut() {
      await pca.logoutRedirect({ account, postLogoutRedirectUri: redirectUri });
    },
    async getToken() {
      if (!account) throw Object.assign(new Error('Not signed in'), { code: 'not_signed_in', status: 401 });
      try {
        return (await pca.acquireTokenSilent({ scopes: SCOPES, account })).accessToken;
      } catch (e) {
        if (interactionNeeded(e)) {
          markReturn();
          await pca.acquireTokenRedirect({ scopes: SCOPES, account, redirectStartPage: loc.href });
          return new Promise(() => {});   // page navigates away
        }
        throw e;
      }
    },
  };
}
