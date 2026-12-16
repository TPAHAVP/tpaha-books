// Ownership of the recovery records, enforced where they are stored (independent review 2026-12-13, section 1).
// A view that is not the writer (a second tab of the same browser) may read these records and nothing else:
// no write, no clear, no "tidying" of a record it cannot parse.
import test from 'node:test';
import assert from 'node:assert/strict';
import { DraftStore } from '../../site/js/save/drafts.js';
import { IncidentStore } from '../../site/js/save/incidents.js';
import { ReportFormattingStore } from '../../site/js/save/report-formatting.js';

function memoryStorage(initial = {}) {
  const m = new Map(Object.entries(initial));
  const calls = [];
  return {
    m, calls,
    getItem: k => (m.has(k) ? m.get(k) : null),
    setItem: (k, v) => { calls.push(['set', k]); m.set(k, String(v)); },
    removeItem: k => { calls.push(['remove', k]); m.delete(k); },
  };
}
const snapshot = s => JSON.stringify([...s.m.entries()]);
const READ_ONLY = { canWrite: () => false };

test('drafts: a read-only view reads the writer\'s record and cannot write or clear it', () => {
  const pending = { entry: { description: 'x' }, pending: { marker: 'm-1', payload: { description: 'x' } }, correction: null, savedAt: '2026-09-06T12:00:00.000Z' };
  const s = memoryStorage({ k: JSON.stringify(pending) });
  const before = snapshot(s);
  const view = new DraftStore(s, 'k', READ_ONLY);
  assert.deepEqual(view.read().pending, pending.pending);
  assert.equal(view.write({ entry: { description: 'typed in the other tab' }, pending: null, correction: null }), false);
  view.clear();
  assert.equal(snapshot(s), before);
  assert.deepEqual(s.calls, []);
});

test('drafts: a read-only view does not remove a record it cannot parse', () => {
  const s = memoryStorage({ k: '{not json' });
  assert.equal(new DraftStore(s, 'k', READ_ONLY).read(), null);
  assert.equal(s.m.get('k'), '{not json');
  // The writer still tidies it, as before.
  assert.equal(new DraftStore(s, 'k').read(), null);
  assert.equal(s.m.has('k'), false);
});

test('drafts: ownership is asked at every call, so a view that becomes the writer starts storing', () => {
  const s = memoryStorage();
  let owner = false;
  const store = new DraftStore(s, 'k', { canWrite: () => owner });
  assert.equal(store.write({ entry: { description: 'a' } }), false);
  assert.equal(s.m.has('k'), false);
  owner = true;
  assert.equal(store.write({ entry: { description: 'a' } }), true);
  assert.equal(JSON.parse(s.m.get('k')).entry.description, 'a');
});

test('drafts: the writer\'s store behaves as before (writes, clears, default is writable)', () => {
  const s = memoryStorage();
  const store = new DraftStore(s, 'k');
  assert.equal(store.write({ entry: { description: 'a' } }), true);
  store.clear();
  assert.equal(s.m.has('k'), false);
});

test('incidents: a read-only view cannot write, clear or tidy the record', () => {
  const rec = { kind: 'unverified-delete', at: '2026-09-06T12:00:00.000Z' };
  const s = memoryStorage({ k: JSON.stringify(rec) });
  const before = snapshot(s);
  const view = new IncidentStore(s, 'k', READ_ONLY);
  assert.deepEqual(view.read(), rec);
  assert.equal(view.write({ kind: 'other' }), true, 'not a storage failure: this view simply keeps nothing');
  view.clear();
  assert.equal(snapshot(s), before);
  const bad = memoryStorage({ k: '{bad' });
  assert.equal(new IncidentStore(bad, 'k', READ_ONLY).read(), null);
  assert.equal(bad.m.get('k'), '{bad');
});

test('report reminders: a read-only view cannot add, reserve, remove or clear months', () => {
  const rec = { months: [9], message: 'm', blockedBy: 'formatting', at: '2026-09-06T12:00:00.000Z' };
  const s = memoryStorage({ k: JSON.stringify(rec) });
  const before = snapshot(s);
  const view = new ReportFormattingStore(s, 'k', READ_ONLY);
  assert.deepEqual(view.read().months, [9]);
  assert.deepEqual(view.add([10], 'x', 'formatting').months, [9], 'it reports what is stored, unchanged');
  const reserved = view.reserve([11], 'x', 'interrupted');
  assert.deepEqual(reserved.added, [], 'nothing was reserved, so there is nothing for it to release later');
  assert.deepEqual(reserved.rec.months, [9]);
  assert.deepEqual(view.remove([9]).months, [9]);
  assert.deepEqual(view.clear().months, [9]);
  assert.equal(snapshot(s), before);
  assert.deepEqual(s.calls, []);
});

test('report reminders: the writer\'s store behaves as before', () => {
  const s = memoryStorage();
  const store = new ReportFormattingStore(s, 'k');
  assert.deepEqual(store.reserve([3], 'm', 'interrupted').added, [3]);
  assert.equal(store.remove([3]), null);
  assert.equal(s.m.has('k'), false);
});
