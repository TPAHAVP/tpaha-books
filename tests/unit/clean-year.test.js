// The shape of a new year's workbook, as the finished TPAHA_2027.xlsx was read on 2026-12-15 (structure only):
// the year cell says 2027, the transaction table and the sorted helper table each hold a header and ONE BLANK
// row, the prior-year balance cell is BLANK, and rows 4 to 33 of every month sheet are hidden.
// A blank balance is not a confirmed zero: the adapter reports which it is, and never writes one by accident.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { MockWorkbook } from '../../site/js/workbook/mock-excel.js';
import { ExcelClient } from '../../site/js/workbook/excel-client.js';
import { LedgerWorkbook, VerificationError, makeMarker } from '../../site/js/workbook/ledger-workbook.js';
import { SAMPLE_WORKBOOK, SAMPLE_WORKBOOK_2027_CLEAN } from '../../site/js/workbook/sample-workbook.js';

function setup(fixture = SAMPLE_WORKBOOK_2027_CLEAN, expectedYear = 2027) {
  const mock = new MockWorkbook(fixture);
  const client = new ExcelClient({ getToken: async () => 't', driveId: 'D1', itemId: 'I1', fetchImpl: (u, o) => mock.fetch(u, o), sleep: async () => {} });
  return { mock, client, wb: new LedgerWorkbook(client, { expectedYear }) };
}
const writes = (mock, from = 0) => mock.log.slice(from).filter(e => e.method !== 'GET' && !/Session/.test(e.url));
const blank = row => row.every(v => v === '' || v === null || v === undefined);
const entry = (over = {}) => ({ date: '2027-01-05', type: 'Deposit', category: 'Membership', amount: '25.00', description: 'First entry of the year', chequeNum: '', notes: '', ...over });

test('the clean sample has the shape of the finished workbook: one blank row per log, a blank balance, hidden detail rows', () => {
  const { mock } = setup();
  assert.equal(mock.table('LOG_Table').rows.length, 1);
  assert.ok(blank(mock.table('LOG_Table').rows[0]));
  assert.equal(mock.table('LOG_Sorted_Table').rows.length, 1);
  assert.ok(blank(mock.table('LOG_Sorted_Table').rows[0]));
  assert.deepEqual(mock.hiddenRows('January'), Array.from({ length: 30 }, (_, i) => i + 4));
  assert.deepEqual(mock.hiddenRows('December'), Array.from({ length: 30 }, (_, i) => i + 4));
});

test('it loads as an empty 2027 ledger, the next number is 1, and the blank balance is reported as blank, not as zero', async () => {
  const { wb, mock } = setup();
  const snap = await wb.load();
  assert.equal(snap.year, 2027);
  assert.deepEqual(snap.transactions, []);
  assert.equal(snap.nextId, 1);
  assert.equal(snap.priorYearBalanceBlank, true);
  assert.equal(snap.priorYearBalance, 0, 'reports count from zero, as the workbook\'s own formulas do');
  assert.equal(writes(mock).length, 0, 'opening it writes nothing: the blank row is not cleared and the balance is not filled in');
});

test('a balance cell that holds 0 is a confirmed zero, not blank', async () => {
  const { wb } = setup({ ...SAMPLE_WORKBOOK_2027_CLEAN, priorYearBalance: 0 });
  const snap = await wb.load();
  assert.equal(snap.priorYearBalanceBlank, false);
  assert.equal(snap.priorYearBalance, 0);
});

test('the 2026 sample (a filled balance) is not reported as blank', async () => {
  const { wb } = setup(SAMPLE_WORKBOOK, 2026);
  assert.equal((await wb.load()).priorYearBalanceBlank, false);
});

test('the first entry becomes #1; the blank row of the log is left alone and the sorted table holds exactly that entry', async () => {
  const { wb, mock } = setup();
  await wb.load();
  const r = await wb.addTransaction(entry(), { marker: makeMarker() });
  assert.equal((r.txn || r).id, 1);
  const log = mock.table('LOG_Table').rows;
  assert.equal(log.length, 2);
  assert.ok(blank(log[0]), 'the template\'s blank first row is not cleared, filled or removed');
  assert.equal(log[1][0], 1);
  assert.equal(log[1][6], 'First entry of the year');
  const sorted = mock.table('LOG_Sorted_Table').rows.filter(row => !blank(row));
  assert.equal(sorted.length, 1);
  assert.equal(sorted[0][0], 1);
  assert.equal(mock.hiddenRows('January').includes(4), false, 'January shows its first detail row');
  assert.equal(mock.hiddenRows('January').length, 29);
  assert.equal(mock.hiddenRows('February').length, 30, 'other months are untouched');
  const snap = await wb.load();
  assert.equal(snap.transactions.length, 1);
  assert.equal(snap.nextId, 2);
});

test('a date outside 2027 is refused before anything is written', async () => {
  const { wb, mock } = setup();
  await wb.load();
  const from = mock.log.length;
  await assert.rejects(wb.addTransaction(entry({ date: '2026-12-31' }), { marker: makeMarker() }), e => e instanceof VerificationError && e.step === 'date-year');
  assert.equal(writes(mock, from).length, 0);
});

test('saving a balance into the blank cell writes exactly that value; an empty field is never written as zero', async () => {
  const { wb, mock } = setup();
  const snap = await wb.load();
  const from = mock.log.length;
  await assert.rejects(wb.setPriorYearBalance('', snap.priorYearBalance), /enter/i);
  await assert.rejects(wb.setPriorYearBalance('   ', snap.priorYearBalance), /enter/i);
  assert.equal(writes(mock, from).length, 0, 'an empty field writes nothing');
  assert.equal((await wb.load()).priorYearBalanceBlank, true);
  assert.equal(await wb.setPriorYearBalance('0', 0), 0);
  const after = await wb.load();
  assert.equal(after.priorYearBalanceBlank, false, 'a zero that was typed and saved is a confirmed zero');
  assert.equal(after.priorYearBalance, 0);
});

test('the clean 2027 workbook opened as 2026 is refused and nothing is written', async () => {
  const { wb, mock } = setup(SAMPLE_WORKBOOK_2027_CLEAN, 2026);
  await assert.rejects(wb.load(), e => e instanceof VerificationError && e.step === 'year-mismatch');
  assert.equal(writes(mock).length, 0);
});
