// A ledger opened for one financial year stays tied to that year's workbook. The workbook's own year cell
// (ConfigHidden!A1) must equal the chosen year before any record is read or anything is written, including on a
// session Microsoft re-creates later; a mismatch stops the client and is never "repaired" by a write.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { MockWorkbook } from '../../site/js/workbook/mock-excel.js';
import { ExcelClient } from '../../site/js/workbook/excel-client.js';
import { LedgerWorkbook, VerificationError, makeMarker } from '../../site/js/workbook/ledger-workbook.js';
import { SAMPLE_WORKBOOK, SAMPLE_WORKBOOK_2027 } from '../../site/js/workbook/sample-workbook.js';

function setup(fixture, expectedYear) {
  const mock = new MockWorkbook(fixture);
  const client = new ExcelClient({ getToken: async () => 't', driveId: 'D1', itemId: 'I1', fetchImpl: (u, o) => mock.fetch(u, o), sleep: async () => {} });
  const wb = new LedgerWorkbook(client, expectedYear === undefined ? {} : { expectedYear });
  return { mock, client, wb };
}
const urls = (mock, from = 0) => mock.log.slice(from).map(e => `${e.method} ${e.url}`);
const writes = (mock, from = 0) => mock.log.slice(from).filter(e => e.method !== 'GET' && !/Session/.test(e.url));
const recordReads = (mock, from = 0) => mock.log.slice(from).filter(e => /LOG_Table|LOG_Sorted|ENTRY|LISTS_Categories|worksheets\/(January|Annual)/.test(e.url));
const entry = (over = {}) => ({ date: '2026-09-06', type: 'Deposit', category: 'Membership', amount: '25.50', description: 'Year test', chequeNum: '', notes: '', ...over });
const isMismatch = e => e instanceof VerificationError && e.step === 'year-mismatch';

test('the 2026 workbook opened as 2026 loads normally', async () => {
  const { wb } = setup(SAMPLE_WORKBOOK, 2026);
  const snap = await wb.load();
  assert.equal(snap.year, 2026);
  assert.equal(snap.transactions.length, 12);
});

test('the 2027 sample is a distinct workbook: its own year, its own rows, its own annual sheet', async () => {
  const { wb, mock } = setup(SAMPLE_WORKBOOK_2027, 2027);
  const snap = await wb.load();
  assert.equal(snap.year, 2027);
  assert.notEqual(snap.transactions.length, 12);
  assert.ok(snap.transactions.every(t => t.date.startsWith('2027-')));
  assert.notEqual(snap.priorYearBalance, SAMPLE_WORKBOOK.priorYearBalance);
  const annual = await wb.readAnnual();
  assert.equal(annual.year, 2027);
  assert.ok(urls(mock).some(u => u.includes('Annual 2027')), 'the annual report is read from the sheet of the chosen year');
  assert.equal(urls(mock).some(u => u.includes('Annual 2026')), false);
});

test('a workbook whose internal year differs from the chosen year is refused before any record is read, and nothing is written', async () => {
  const { wb, mock } = setup(SAMPLE_WORKBOOK, 2027);                    // the 2026 file configured as "2027"
  await assert.rejects(() => wb.load(), e => isMismatch(e) && /2027/.test(e.message) && /2026/.test(e.message));
  assert.deepEqual(recordReads(mock), [], 'no transaction, balance, category or report was read');
  assert.deepEqual(writes(mock), [], 'no write to repair or otherwise');
});

test('a write attempted before any load is refused on a mismatched workbook without sending the write', async () => {
  const { wb, mock } = setup(SAMPLE_WORKBOOK, 2027);
  await assert.rejects(() => wb.addTransaction(entry({ date: '2027-03-01' }), { marker: makeMarker() }), isMismatch);
  // The client is stopped by then: the next write is refused without a request, naming the same cause.
  await assert.rejects(() => wb.setPriorYearBalance('1.00', 5000), e => e.blocked === true && e.innerCode === 'year-mismatch' && /2026/.test(e.message));
  assert.deepEqual(writes(mock), []);
});

test('after a mismatch the client sends nothing more for that workbook', async () => {
  const { wb, mock } = setup(SAMPLE_WORKBOOK, 2027);
  await assert.rejects(() => wb.load(), isMismatch);
  const sent = mock.log.length;
  await assert.rejects(() => wb.load());
  await assert.rejects(() => wb.deleteTransaction({ id: 2, timestamp: '2026-01-21T15:00:00.000Z' }));
  await assert.rejects(() => wb.readMonth(1));
  assert.equal(mock.log.length, sent, 'no further request of any kind');
});

test('a year cell that is not a year at all is refused the same way', async () => {
  for (const bad of ['', 'FY27', 0]) {
    const { wb, mock } = setup(SAMPLE_WORKBOOK, 2026);
    mock.setWorkbookYear(bad);
    await assert.rejects(() => wb.load(), e => e instanceof VerificationError);
    assert.deepEqual(recordReads(mock), []);
    assert.deepEqual(writes(mock), []);
  }
});

test('a session Microsoft re-creates is verified again before it serves a read or carries a write', async () => {
  const { wb, mock } = setup(SAMPLE_WORKBOOK, 2026);
  await wb.load();
  // The session is paused, and the file behind the same address now says another year (replaced or restored).
  mock.pauseSession();
  mock.setWorkbookYear(2027);
  const from = mock.log.length;
  await assert.rejects(() => wb.load(), isMismatch);
  assert.deepEqual(writes(mock, from), []);
  const sent = mock.log.length;
  await assert.rejects(() => wb.addTransaction(entry(), { marker: makeMarker() }));
  assert.equal(mock.log.length, sent, 'stopped: the write was never sent');
  assert.equal(mock.table('LOG_Table').rows.filter(r => r[6] === 'Year test').length, 0);
});

test('a re-created session on the right workbook carries on: the year is checked first, then the read is answered', async () => {
  const { wb, mock } = setup(SAMPLE_WORKBOOK, 2026);
  await wb.load();
  mock.pauseSession();
  const from = mock.log.length;
  const snap = await wb.load();
  assert.equal(snap.transactions.length, 12);
  const after = urls(mock, from);
  const created = after.findIndex(u => /createSession/.test(u));
  assert.ok(created >= 0, 'a new session was opened');
  assert.match(after[created + 1], /GET .*ConfigHidden.*A1/, 'the first request on the new session is the year check');
});

test('dates outside the chosen year are refused by the adapter itself, before any request', async () => {
  const { wb, mock } = setup(SAMPLE_WORKBOOK, 2026);
  await wb.load();
  const from = mock.log.length;
  for (const date of ['2027-01-01', '2025-12-31']) {
    await assert.rejects(() => wb.addTransaction(entry({ date }), { marker: makeMarker() }), e => e instanceof VerificationError && e.step === 'date-year' && /2026/.test(e.message));
  }
  const two = (await wb.load()).transactions.find(t => t.id === 2);
  const mid = mock.log.length;
  await assert.rejects(() => wb.updateTransaction(two, { date: '2027-01-20' }), e => e instanceof VerificationError && e.step === 'date-year');
  assert.deepEqual(writes(mock, from), []);
  assert.equal(mock.log.length, mid, 'the correction was refused without a request');
});

test('in the 2027 workbook a 2027 date saves and a 2026 date is refused', async () => {
  const { wb, mock } = setup(SAMPLE_WORKBOOK_2027, 2027);
  const before = (await wb.load()).transactions.length;
  await assert.rejects(() => wb.addTransaction(entry({ date: '2026-12-31' }), { marker: makeMarker() }), e => e.step === 'date-year' && /2027/.test(e.message));
  const r = await wb.addTransaction(entry({ date: '2027-02-10' }), { marker: makeMarker() });
  assert.equal(r.txn.date, '2027-02-10');
  assert.equal((await wb.load()).transactions.length, before + 1);
  assert.equal(mock.table('LOG_Table').rows.filter(r2 => r2[6] === 'Year test').length, 1);
});

test('without a chosen year (Diagnostics inspecting a file) the adapter reads the year from the workbook as before', async () => {
  const { wb, mock } = setup(SAMPLE_WORKBOOK_2027);
  assert.equal((await wb.load()).year, 2027);
  assert.equal(urls(mock).filter(u => /ConfigHidden/.test(u)).length, 1, 'no extra session check is installed');
});

test('a refused year is remembered on the adapter, so the page can explain it whichever request reports it', async () => {
  const { wb, mock } = setup(SAMPLE_WORKBOOK, 2026);
  await wb.load();
  assert.equal(wb.yearFailure, null);
  mock.setWorkbookYear(2025);          // the file behind the configured ids was swapped
  mock.expireSession();
  await assert.rejects(() => wb.readAnnual());
  assert.deepEqual(wb.yearFailure, { step: 'year-mismatch', expected: 2026, found: 2025 });
  await assert.rejects(() => wb.load(), e => e.blocked === true);
  assert.deepEqual(wb.yearFailure, { step: 'year-mismatch', expected: 2026, found: 2025 });
});
