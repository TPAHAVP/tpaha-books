// Financial years. One table in config.js says which years exist, which are enabled, and exactly which workbook
// (drive id + item id) each enabled year opens. A year is opened only through that table: never by filename
// search, never from a remembered file, never by falling back to another year.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { listYears, resolveYear, describeYearUnavailable, startupWorkbook, rememberWorkbook, recallWorkbook } from '../../site/js/workbook/locate.js';

class MemStorage {
  constructor() { this.m = new Map(); }
  getItem(k) { return this.m.has(k) ? this.m.get(k) : null; }
  setItem(k, v) { this.m.set(k, String(v)); }
  removeItem(k) { this.m.delete(k); }
}
const Y26 = { year: 2026, enabled: true, workbook: { name: 'TPAHA_2026.xlsx', driveId: 'b!DRIVE', itemId: '01ITEM26' } };
const Y27_OFF = { year: 2027, enabled: false, workbook: { name: 'TPAHA_2027.xlsx', driveId: '', itemId: '' } };
const Y27_ON = { year: 2027, enabled: true, workbook: { name: 'TPAHA_2027.xlsx', driveId: 'b!DRIVE', itemId: '01ITEM27' } };
const cfg = (...years) => ({ years });
const who = { tenantId: 'T', homeAccountId: 'U1.T', app: 'ledger' };

test('listYears: 2026 is available, 2027 is listed but disabled ("Coming soon")', () => {
  const list = listYears(cfg(Y26, Y27_OFF));
  assert.deepEqual(list.map(y => [y.year, y.label, y.available, y.reason]), [
    [2026, '2026 Financials', true, ''],
    [2027, '2027 Financials', false, 'disabled'],
  ]);
  assert.equal(list[1].note, 'Coming soon');
});

test('resolveYear: an enabled year resolves to exactly its configured drive and item ids', () => {
  const r = resolveYear(cfg(Y26, Y27_OFF), 2026);
  assert.equal(r.ok, true);
  assert.equal(r.year, 2026);
  assert.deepEqual(r.workbook, { driveId: 'b!DRIVE', itemId: '01ITEM26', name: 'TPAHA_2026.xlsx', source: 'config' });
});

test('resolveYear: a disabled year is refused, even if ids were typed in ahead of time, and nothing else is offered in its place', () => {
  for (const entry of [Y27_OFF, { ...Y27_ON, enabled: false }, { ...Y27_ON, enabled: 'yes' }]) {
    const r = resolveYear(cfg(Y26, entry), 2027);
    assert.equal(r.ok, false);
    assert.equal(r.reason, 'disabled');
    assert.equal('workbook' in r, false, 'no workbook is handed out, so there is nothing to fall back to');
  }
});

test('resolveYear: an unknown year is refused; there is no fallback to 2026', () => {
  for (const y of [2025, 2028, '2026abc', '', null, undefined, 2026.5, '26', ' 2026', NaN, {}, '2026/../2027']) {
    const r = resolveYear(cfg(Y26, Y27_OFF), y);
    assert.equal(r.ok, false, `year ${JSON.stringify(y)}`);
    assert.equal(r.reason, 'unknown');
    assert.equal('workbook' in r, false);
  }
  assert.equal(resolveYear(cfg(Y26), '2026').ok, true, 'a plain four-digit string, as a button carries it, is the year');
  assert.equal(resolveYear({}, 2026).reason, 'unknown', 'no table, no year');
  assert.equal(resolveYear(null, 2026).reason, 'unknown');
});

test('resolveYear: an enabled year without a name, a drive id or an item id is refused as not set up', () => {
  for (const workbook of [{ name: 'x.xlsx', driveId: '', itemId: '01' }, { name: 'x.xlsx', driveId: 'b!D', itemId: '' }, { name: '', driveId: 'b!D', itemId: '01' }, undefined]) {
    const r = resolveYear(cfg(Y26, { year: 2027, enabled: true, workbook }), 2027);
    assert.equal(r.ok, false);
    assert.equal(r.reason, 'unconfigured');
  }
});

test('resolveYear: a year listed twice is refused', () => {
  const r = resolveYear(cfg(Y26, { ...Y26, workbook: { ...Y26.workbook, itemId: '01OTHER' } }, Y27_OFF), 2026);
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'duplicate');
});

test('resolveYear: two years pointing at the same workbook are both refused', () => {
  const same = { ...Y27_ON, workbook: { ...Y27_ON.workbook, itemId: Y26.workbook.itemId } };
  for (const y of [2026, 2027]) {
    const r = resolveYear(cfg(Y26, same), y);
    assert.equal(r.ok, false, `year ${y}`);
    assert.equal(r.reason, 'duplicate');
  }
  // A disabled year that already carries another year's ids poisons that year too: the table is wrong.
  assert.equal(resolveYear(cfg(Y26, { ...same, enabled: false }), 2026).reason, 'duplicate');
  // Blank ids on a disabled year are not a duplicate of anything.
  assert.equal(resolveYear(cfg(Y26, Y27_OFF, { year: 2028, enabled: false, workbook: { name: '', driveId: '', itemId: '' } }), 2026).ok, true);
});

test('listYears reports each unavailable year with its own reason and never marks a broken year available', () => {
  const list = listYears(cfg(Y26, { year: 2027, enabled: true, workbook: { name: 'x.xlsx', driveId: '', itemId: '' } }));
  assert.equal(list[0].available, true);
  assert.equal(list[1].available, false);
  assert.equal(list[1].reason, 'unconfigured');
  assert.equal(list[1].note, 'Unavailable');
});

test('describeYearUnavailable words each reason, says nothing was opened or written, and never names another year as a substitute', () => {
  for (const reason of ['disabled', 'unknown', 'unconfigured', 'duplicate']) {
    const t = describeYearUnavailable(reason, 2027);
    assert.match(t.title, /2027/);
    assert.match(t.reason, /\w/);
    assert.match(t.scope, /Nothing was opened|nothing was written/i);
    assert.doesNotMatch(JSON.stringify(t), /2026/, 'no other year is suggested');
    assert.doesNotMatch(JSON.stringify(t), /b!|01ITEM/, 'no ids in the wording');
  }
  assert.match(describeYearUnavailable('disabled', 2027).reason, /not open yet|coming soon/i);
});

test('startupWorkbook: opens the workbook of the chosen year from the configuration, writing nothing to the device', () => {
  const storage = new MemStorage();
  const r = startupWorkbook({ config: cfg(Y26, Y27_ON), year: 2027, storage, who });
  assert.deepEqual(r.workbook, { driveId: 'b!DRIVE', itemId: '01ITEM27', name: 'TPAHA_2027.xlsx', source: 'config' });
  assert.equal(r.year, 2027);
  assert.equal(r.replaced, null);
  assert.equal(storage.m.size, 0);
});

test('startupWorkbook: a workbook the device remembered for the account is ignored and forgotten, never opened', () => {
  const storage = new MemStorage();
  rememberWorkbook(storage, who, { driveId: 'b!OTHER', itemId: '01COPY', name: 'TPAHA_2026 (1).xlsx' });
  const r = startupWorkbook({ config: cfg(Y26, Y27_OFF), year: 2026, storage, who });
  assert.equal(r.workbook.itemId, '01ITEM26');
  assert.equal(r.replaced.name, 'TPAHA_2026 (1).xlsx');
  assert.equal(recallWorkbook(storage, who), null);
});

test('startupWorkbook: a disabled or unknown year opens nothing, with the reason, and a remembered file is not used instead', () => {
  const storage = new MemStorage();
  rememberWorkbook(storage, who, { driveId: 'b!OTHER', itemId: '01COPY', name: 'copy.xlsx' });
  for (const [year, reason] of [[2027, 'disabled'], [2030, 'unknown'], [undefined, 'unknown']]) {
    const r = startupWorkbook({ config: cfg(Y26, Y27_OFF), year, storage, who });
    assert.equal(r.workbook, null, `year ${year}`);
    assert.equal(r.reason, reason);
  }
});

test('describeYearMismatch: names the chosen year and the year the workbook holds, promises no repair, exposes no ids', async () => {
  const { describeYearMismatch } = await import('../../site/js/workbook/locate.js');
  const t = describeYearMismatch({ step: 'year-mismatch', expected: 2027, found: 2026, message: 'x' }, 2027, 'TPAHA_2027.xlsx');
  assert.match(t.title, /TPAHA_2027\.xlsx is not the 2027 workbook/);
  assert.match(t.reason, /says it is for 2026/);
  assert.match(t.reason, /Nothing was written/i);
  assert.match(t.scope, /does not correct the workbook/i);
  assert.match(t.scope, /open another year instead/);
  assert.doesNotMatch(JSON.stringify(t), /b!|01ITEM/);
  const unreadable = describeYearMismatch({ step: 'year', message: 'ConfigHidden!A1 should hold the workbook year, found "".' }, 2027, 'TPAHA_2027.xlsx');
  assert.match(unreadable.title, /Could not confirm that TPAHA_2027\.xlsx is the 2027 workbook/);
  assert.match(unreadable.reason, /does not hold a year/i);
});
