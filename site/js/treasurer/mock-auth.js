// TEST MODE only: a stand-in for the Microsoft sign-in, with the same shape as the Treasurer side of auth.js
// and the same rhythm as the real redirect. signIn() leaves the page and comes back to the site root with a
// one-time answer; the document that loads there is signed in only if that answer says so. A reload, a new tab
// or a restored page finds no answer and starts signed out, exactly as with Microsoft.
//
// No Microsoft account, no network, no credentials: the "accounts" are the two made-up ones below.
const CALLBACK_KEY = 'tpaha:mock-auth:callback';   // the answer waiting for the next document (used once)
const NEXT_KEY = 'tpaha:mock-auth:next';           // tests: how the next sign-in should end
const ACCOUNTS = {
  a: { name: 'Test Treasurer', username: 'test-user', homeAccountId: 'test-user', tenantId: 'test' },
  b: { name: 'Second Member', username: 'second-user', homeAccountId: 'test-user-b', tenantId: 'test' },
};
const take = (storage, key) => {
  try { const raw = storage.getItem(key); storage.removeItem(key); return raw ? JSON.parse(raw) : null; } catch { return null; }
};

export function initMockAuth({ session = globalThis.sessionStorage, loc = globalThis.location, history = globalThis.history } = {}) {
  const answer = take(session, CALLBACK_KEY);
  let account = answer && answer.outcome === 'ok' ? (ACCOUNTS[answer.account] || ACCOUNTS.a) : null;
  let error = null;
  if (answer && answer.outcome === 'cancel') error = { code: 'user_cancelled', message: 'The sign-in was cancelled.', cancelled: true };
  else if (answer && answer.outcome !== 'ok') error = { code: 'access_denied', message: 'AADSTS50105: The signed in user is not assigned to a role for the application.', cancelled: false };
  let expired = false;
  const signInRequired = message => Object.assign(new Error(message), { code: 'sign_in_required', status: 401, signInRequired: true });
  return {
    mode: 'local', treasurer: true, mock: true,
    get account() { return account ? { ...account } : null; },
    tenantId: 'test',
    redirect: { attempted: Boolean(answer), error },
    /** Leaves the page and returns to the site root, like the Microsoft redirect does. */
    async signIn() {
      const next = { outcome: 'ok', account: 'a', ...(take(session, NEXT_KEY) || {}) };
      try { session.setItem(CALLBACK_KEY, JSON.stringify(next)); } catch { /* the next document simply stays signed out */ }
      const root = new URL('./', loc.href);
      const here = new URL(loc.href);
      if (here.origin + here.pathname === root.origin + root.pathname) {
        try { history.replaceState(null, '', root.pathname); } catch { /* ignore */ }
        loc.reload();
      } else {
        loc.assign(root.href);
      }
      return new Promise(() => {});      // the page is leaving
    },
    async getToken() {
      if (!account) throw signInRequired('Not signed in.');
      if (expired) throw signInRequired('Your Microsoft sign-in has expired.');
      return 'test-mode';
    },
    async lock() { account = null; },
    /** Tests: the next token request finds the sign-in expired. */
    expire() { expired = true; },
  };
}
