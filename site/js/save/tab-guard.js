// One writer per browser. The pilot writer model allows one writer at a time; other tabs of the same browser
// are the one case the app itself can see. Other devices, other browsers, Excel and the old script buttons are
// outside what any page can detect.
//
// The decision is an EXCLUSIVE WEB LOCK (navigator.locks) asked for with `ifAvailable`. The browser's lock
// manager answers at once, from outside any tab, so the answer does not depend on another tab being awake,
// fast, or able to receive a message. A tab is the writer only while it actually holds the lock. Silence is
// never permission: where there is no lock manager, or it refuses, nobody is the writer and the page is read-only.
// (The earlier version asked the other tabs over a BroadcastChannel and treated 400 ms without an answer as
// "no other tab"; a busy first tab then let a second tab write too. Follow-up review, 2026-12-15.)
//
// The browser releases the lock by itself when the page is closed, reloaded or discarded.
export const WRITER_LOCK = 'tpaha-books-writer';
const defaultLocks = () => (typeof navigator !== 'undefined' && navigator && navigator.locks ? navigator.locks : null);

/**
 * True for a request that changes a workbook. Opening, refreshing and closing an Excel session change nothing in
 * the workbook, and every read is a GET. Used to refuse, at the last step before the network, any change sent by
 * a page that is not (or is no longer) the writer.
 */
export function isWorkbookMutation(url, opts) {
  const method = String((opts && opts.method) || 'GET').toUpperCase();
  if (method === 'GET' || method === 'HEAD') return false;
  return !/\/workbook\/(createSession|closeSession|refreshSession)(\?|$)/.test(String(url));
}

export function createTabGuard({ name = WRITER_LOCK, locks = defaultLocks() } = {}) {
  let primary = false;       // true only while this guard may write
  let release = null;        // resolves the promise that keeps the lock held
  let starting = null;
  let stopped = false;       // stop() was called; a lock granted after that is handed straight back
  const usable = Boolean(locks && typeof locks.request === 'function');
  const letGo = () => { if (release) { const r = release; release = null; r(); } };
  return {
    get primary() { return primary; },
    /**
     * Asks for the writer's place once. Resolves { primary: true } when this tab now holds it, { primary: false }
     * when another tab holds it, and { primary: false, unsupported: true } when the browser cannot say.
     */
    start() {
      if (starting) return starting;
      if (!usable) { starting = Promise.resolve({ primary: false, unsupported: true }); return starting; }
      starting = new Promise(resolve => {
        let request;
        try {
          request = locks.request(name, { mode: 'exclusive', ifAvailable: true }, lock => {
            if (!lock || stopped) { resolve({ primary: false }); return undefined; }
            primary = true;
            resolve({ primary: true });
            return new Promise(done => { release = done; });      // held until stop()
          });
        } catch { resolve({ primary: false, unsupported: true }); return; }
        Promise.resolve(request).catch(() => { primary = false; resolve({ primary: false, unsupported: true }); });
      });
      return starting;
    },
    /**
     * Gives the writer's place up. From this call on the guard is not the writer. With `after` (a promise), the
     * lock itself is kept until that promise settles: a request that is still on its way to the workbook keeps
     * every other tab out until it has been answered, so the next writer reads a settled workbook.
     */
    stop({ after } = {}) {
      stopped = true;
      primary = false;
      if (!release) return;
      if (after && typeof after.then === 'function') after.then(letGo, letGo);
      else letGo();
    },
  };
}
