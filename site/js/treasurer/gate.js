// The Treasurer lock: who is signed in to THIS document, and for how long without activity.
//
// It lives in memory only. A new document (first visit, reload, restored tab, duplicated tab) therefore starts
// locked whatever the browser kept, and is unlocked only by the account of a sign-in Microsoft has just
// completed interactively. Inactivity is judged against the wall clock at every check, not by a timer: a
// suspended tab runs no timers, so the first check after it resumes is what locks it.
const CLOCK_STEP_TOLERANCE_MS = 2 * 60 * 1000;

export function createGate({ idleLimitMs, now = () => Date.now(), onLock = () => {} } = {}) {
  if (typeof idleLimitMs !== 'number' || !Number.isFinite(idleLimitMs) || idleLimitMs <= 0) throw new Error('The Treasurer lock needs an inactivity limit in milliseconds.');
  let account = null;
  let lastActivity = 0;
  let epoch = 0;

  // A clock that moved backwards: a step of up to two minutes is what a device does when it syncs its clock, and
  // the limit is then counted from the corrected time. Anything larger is not explained that way and locks.
  const expired = () => {
    const idle = now() - lastActivity;
    if (idle >= 0) return idle >= idleLimitMs;
    if (idle < -CLOCK_STEP_TOLERANCE_MS) return true;
    lastActivity = now();
    return false;
  };
  const lock = reason => {
    if (!account) return false;
    account = null;
    epoch += 1;
    onLock(reason);
    return true;
  };

  return {
    get unlocked() { return account !== null; },
    get account() { return account; },
    /** Changes on every unlock and lock; work that started under another value is stale. */
    get epoch() { return epoch; },
    /** Only with the account of a completed interactive sign-in. */
    unlock(signedIn) {
      if (!signedIn || !(signedIn.homeAccountId || signedIn.username)) throw new Error('The Treasurer unlocks only after a completed interactive sign-in.');
      account = signedIn;
      lastActivity = now();
      epoch += 1;
    },
    /** Member activity. Never revives a session whose limit has already passed. */
    touch() {
      if (!account) return;
      if (expired()) { lock('idle'); return; }
      lastActivity = now();
    },
    /** True while unlocked and inside the limit; locks (once) when the limit has passed. */
    check() {
      if (!account) return false;
      if (expired()) { lock('idle'); return false; }
      return true;
    },
    lock,
    remainingMs() { return account ? Math.max(0, idleLimitMs - (now() - lastActivity)) : 0; },
  };
}
