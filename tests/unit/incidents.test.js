import { test } from 'node:test';
import assert from 'node:assert/strict';
import { incidentKey, IncidentStore } from '../../site/js/save/incidents.js';
import { createTabGuard } from '../../site/js/save/tab-guard.js';
import { reportFormattingKey, ReportFormattingStore, ReportFormattingStorageError } from '../../site/js/save/report-formatting.js';

class MemStorage {
  constructor() { this.m = new Map(); this.failWrites = false; }
  get length() { return this.m.size; }
  key(i) { return [...this.m.keys()][i] ?? null; }
  getItem(k) { return this.m.has(k) ? this.m.get(k) : null; }
  setItem(k, v) { if (this.failWrites) throw new Error('quota'); this.m.set(k, String(v)); }
  removeItem(k) { this.m.delete(k); }
}

test('incident keys separate tenant, account and workbook; records round-trip; junk is dropped', () => {
  const a = incidentKey({ tenantId: 't1', homeAccountId: 'u1', workbookId: 'D!I' });
  const b = incidentKey({ tenantId: 't1', homeAccountId: 'u2', workbookId: 'D!I' });
  const c = incidentKey({ tenantId: 't1', homeAccountId: 'u1', workbookId: 'D!J' });
  assert.notEqual(a, b); assert.notEqual(a, c);
  assert.throws(() => incidentKey({ tenantId: '', homeAccountId: 'u', workbookId: 'w' }));
  const s = new MemStorage();
  const store = new IncidentStore(s, a);
  assert.equal(store.read(), null);
  const rec = { kind: 'wrong-row-deleted', message: 'x', details: { victim: { id: 8 } }, at: '2026-09-07T00:00:00Z', resolved: false };
  assert.equal(store.write(rec), true);
  assert.deepEqual(store.read(), rec);
  s.setItem(a, '{not json');
  assert.equal(store.read(), null);
  s.setItem(a, JSON.stringify({ nokind: true }));
  assert.equal(store.read(), null);
  s.failWrites = true;
  assert.equal(store.write(rec), false, 'a storage failure is reported, not thrown');
  store.clear();
});

// ---- tab guard with a fake broadcast channel -------------------------------------------------
// A stand-in for the browser's lock manager (navigator.locks), shared by every "tab" created from it. Like the
// real one, it lives outside any tab: a tab that is busy, slow or silent cannot make it hand the lock to another.
function fakeLocks() {
  const held = new Set();
  return {
    held,
    request(name, options, callback) {
      if (held.has(name)) return Promise.resolve(callback(null));
      held.add(name);
      return Promise.resolve().then(() => callback({ name })).finally(() => held.delete(name));
    },
  };
}

test('the first tab holds the writer lock; a later tab is refused at once, with no waiting and no timer', async () => {
  const locks = fakeLocks();
  const first = createTabGuard({ locks });
  assert.deepEqual(await first.start(), { primary: true });
  const second = createTabGuard({ locks });
  assert.deepEqual(await second.start(), { primary: false });
  assert.equal(first.primary, true, 'the first tab keeps writing');
  assert.equal(second.primary, false);
});

test('silence is never permission: the first tab says nothing, ever, and the second is still refused', async () => {
  const locks = fakeLocks();
  const first = createTabGuard({ locks });
  await first.start();                                    // from here on the first tab does not run again
  for (let i = 0; i < 3; i++) assert.equal((await createTabGuard({ locks }).start()).primary, false);
});

test('two tabs starting at the same moment: exactly one becomes the writer', async () => {
  const locks = fakeLocks();
  const results = await Promise.all([createTabGuard({ locks }).start(), createTabGuard({ locks }).start(), createTabGuard({ locks }).start()]);
  assert.equal(results.filter(r => r.primary).length, 1);
});

test('without a lock manager nobody is the writer, and the result says the browser cannot guarantee it', async () => {
  assert.deepEqual(await createTabGuard({ locks: null }).start(), { primary: false, unsupported: true });
  assert.deepEqual(await createTabGuard({ locks: {} }).start(), { primary: false, unsupported: true });
});

test('a lock manager that refuses the request (blocked by the browser) gives a read-only result, not a writer', async () => {
  const locks = { request: () => Promise.reject(new Error('SecurityError')) };
  assert.deepEqual(await createTabGuard({ locks }).start(), { primary: false, unsupported: true });
  const throws = { request() { throw new Error('nope'); } };
  assert.deepEqual(await createTabGuard({ locks: throws }).start(), { primary: false, unsupported: true });
});

test('stop() gives the place up, and another tab can then take it; stop() twice is harmless', async () => {
  const locks = fakeLocks();
  const first = createTabGuard({ locks });
  await first.start();
  first.stop();
  first.stop();
  assert.equal(first.primary, false, 'a stopped guard is not the writer any more');
  await new Promise(r => setImmediate(r));
  assert.equal((await createTabGuard({ locks }).start()).primary, true);
});

test('stop({ after }) keeps the place until the pending work has been answered, and reports not-writer at once', async () => {
  const locks = fakeLocks();
  const first = createTabGuard({ locks });
  await first.start();
  let answered;
  first.stop({ after: new Promise(r => { answered = r; }) });
  assert.equal(first.primary, false, 'the closed year writes nothing more');
  assert.equal((await createTabGuard({ locks }).start()).primary, false, 'but nobody else may start while its request is in flight');
  answered();
  await new Promise(r => setImmediate(r));
  await new Promise(r => setImmediate(r));
  assert.equal((await createTabGuard({ locks }).start()).primary, true);
});

test('a guard that never got the lock releases nothing when stopped', async () => {
  const locks = fakeLocks();
  const first = createTabGuard({ locks });
  await first.start();
  const second = createTabGuard({ locks });
  await second.start();
  second.stop();
  await new Promise(r => setImmediate(r));
  assert.equal(locks.held.size, 1, 'the writer still holds its place');
  assert.equal((await createTabGuard({ locks }).start()).primary, false);
});

// ---- unfinished monthly report formatting ----------------------------------------------------
const fmtStore = () => new ReportFormattingStore(new MemStorage(), reportFormattingKey({ tenantId: 't', homeAccountId: 'u', workbookId: 'w' }));

test('W2b: reserving a month that is already outstanding adds nothing to release, so a conflict cannot erase the older reminder', () => {
  const s = fmtStore();
  s.add([9], 'Transaction saved. Excel report formatting still needs updating.', 'formatting');
  const { rec, added } = s.reserve([9], 'A change was interrupted…', 'interrupted');
  assert.deepEqual(added, [], 'September was already outstanding: this operation added nothing');
  assert.deepEqual(rec.months, [9]);
  assert.equal(rec.message, 'Transaction saved. Excel report formatting still needs updating.', 'the older, more precise reason is kept');
  assert.equal(rec.blockedBy, 'formatting');
  s.remove(added);                                      // the operation conflicted and released what it added
  assert.deepEqual(s.read().months, [9], 'the older reminder survives');
  assert.equal(s.read().message, 'Transaction saved. Excel report formatting still needs updating.');
});

test('W2b: a reservation releases only the months it introduced', () => {
  const s = fmtStore();
  s.add([9], 'older', 'formatting');
  const { added } = s.reserve([9, 10], 'newer', 'interrupted');
  assert.deepEqual(added, [10]);
  assert.deepEqual(s.read().months, [9, 10]);
  s.remove(added);
  assert.deepEqual(s.read().months, [9], 'only the month this operation brought in is dropped');
  assert.equal(s.read().message, 'older');
});

test('W2b: with nothing outstanding, a reservation owns what it reserves and uses its own wording', () => {
  const s = fmtStore();
  const { rec, added } = s.reserve([3], 'interrupted wording', 'interrupted');
  assert.deepEqual(added, [3]);
  assert.equal(rec.message, 'interrupted wording');
  assert.equal(rec.blockedBy, 'interrupted');
  s.remove(added);
  assert.equal(s.read(), null, 'nothing left');
});

test('W2b: only verified completion clears an outstanding month', () => {
  const s = fmtStore();
  s.add([9], 'pending', 'formatting');
  s.reserve([9], 'x', 'interrupted');
  assert.deepEqual(s.read().months, [9]);
  assert.equal(s.remove([9]), null, 'a completed, verified format clears it');
  assert.equal(s.read(), null);
});

test('a storage refusal is reported, and still tells the caller what it would have added', () => {
  const mem = new MemStorage();
  const s = new ReportFormattingStore(mem, reportFormattingKey({ tenantId: 't', homeAccountId: 'u', workbookId: 'w' }));
  s.add([9], 'pending', 'formatting');
  mem.failWrites = true;
  try { s.reserve([9, 11], 'x', 'interrupted'); assert.fail('should have thrown'); }
  catch (e) {
    assert.ok(e instanceof ReportFormattingStorageError);
    assert.deepEqual(e.added, [11]);
    assert.deepEqual(e.fallback.months, [9, 11]);
    assert.equal(e.fallback.message, 'pending', 'the existing reason is still the one to show');
  }
});

test('a lock granted after stop() is handed straight back (a year closed while it was still opening)', async () => {
  const locks = fakeLocks();
  const g = createTabGuard({ locks });
  const started = g.start();
  g.stop();
  assert.deepEqual(await started, { primary: false });
  await new Promise(r => setImmediate(r));
  assert.equal(locks.held.size, 0);
  assert.equal((await createTabGuard({ locks }).start()).primary, true);
});

test('isWorkbookMutation: reads and session housekeeping are not changes; everything else that is not a GET is', async () => {
  const { isWorkbookMutation } = await import('../../site/js/save/tab-guard.js');
  const base = 'https://graph.microsoft.com/v1.0/drives/D/items/I/workbook';
  assert.equal(isWorkbookMutation(`${base}/tables/LOG_Table/rows/add`, { method: 'POST' }), true);
  assert.equal(isWorkbookMutation(`${base}/worksheets/ENTRY/range(address='B23')`, { method: 'PATCH' }), true);
  assert.equal(isWorkbookMutation(`${base}/tables/LOG_Table/rows/itemAt(index=3)`, { method: 'DELETE' }), true);
  assert.equal(isWorkbookMutation(`${base}/tables/LOG_Table/dataBodyRange`, { method: 'GET' }), false);
  assert.equal(isWorkbookMutation(`${base}/tables/LOG_Table/dataBodyRange`, undefined), false);
  for (const s of ['createSession', 'closeSession', 'refreshSession']) assert.equal(isWorkbookMutation(`${base}/${s}`, { method: 'POST' }), false);
  assert.equal(isWorkbookMutation(`${base}/tables/createSessionLookalike/rows/add`, { method: 'post' }), true);
});
