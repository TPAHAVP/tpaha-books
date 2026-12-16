import { test } from 'node:test';
import assert from 'node:assert/strict';
import { findCandidates, workbookKey, rememberWorkbook, recallWorkbook, forgetWorkbook, configuredWorkbooks } from '../../site/js/workbook/locate.js';

class MemStorage {
  constructor() { this.m = new Map(); }
  getItem(k) { return this.m.has(k) ? this.m.get(k) : null; }
  setItem(k, v) { this.m.set(k, String(v)); }
  removeItem(k) { this.m.delete(k); }
}

const searchResult = {
  value: [
    { id: 'ITEM-XLSX', name: 'TPAHA_2026 (1).xlsx', size: 104054, lastModifiedDateTime: '2026-09-06T01:23:54Z', webUrl: 'https://tenant-my.sharepoint.com/personal/x/Documents/TPAHA_2026%20(1).xlsx', parentReference: { driveId: 'DRIVE-ME', path: '/drive/root:/Documents' }, file: { mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' } },
    { id: 'ITEM-CSV', name: 'TPAHA_2026 export.csv', size: 10, lastModifiedDateTime: '2026-09-01T00:00:00Z', webUrl: 'https://x/csv', parentReference: { driveId: 'DRIVE-ME', path: '/drive/root:' }, file: { mimeType: 'text/csv' } },
    { id: 'FOLDER', name: 'TPAHA_2026 folder', lastModifiedDateTime: '2026-09-01T00:00:00Z', webUrl: 'https://x/folder', parentReference: { driveId: 'DRIVE-ME', path: '/drive/root:' }, folder: { childCount: 2 } },
  ],
};
const sharedResult = {
  value: [
    { id: 'LOCAL-REF-1', name: 'TPAHA_2026 (1).xlsx', remoteItem: { id: 'ITEM-XLSX', name: 'TPAHA_2026 (1).xlsx', size: 104054, lastModifiedDateTime: '2026-09-06T01:23:54Z', webUrl: 'https://tenant-my.sharepoint.com/personal/x/Documents/TPAHA_2026%20(1).xlsx', parentReference: { driveId: 'DRIVE-ME' }, file: { mimeType: 'x' }, shared: { sharedBy: { user: { displayName: 'Treasurer' } } } } },
    { id: 'LOCAL-REF-2', name: 'Winter storage.xlsx', remoteItem: { id: 'ITEM-STORAGE', name: 'Winter storage.xlsx', size: 77339, lastModifiedDateTime: '2026-08-01T00:00:00Z', webUrl: 'https://x/storage', parentReference: { driveId: 'DRIVE-OTHER', path: '/drives/DRIVE-OTHER/root:/Shared' }, file: { mimeType: 'x' }, shared: { sharedBy: { user: { displayName: 'Vice President' } } } } },
    { id: 'LOCAL-REF-3', name: 'Photos', remoteItem: { id: 'ITEM-FOLDER', name: 'Photos', parentReference: { driveId: 'DRIVE-OTHER' }, folder: {} } },
  ],
};
const graphGet = async path => {
  if (path.includes('/search(')) return searchResult;
  if (path.includes('/sharedWithMe')) return sharedResult;
  throw new Error('unexpected ' + path);
};

test('findCandidates lists only .xlsx files, merges shared items, dedupes, and sorts newest first', async () => {
  const c = await findCandidates(graphGet, { query: 'TPAHA_2026' });
  assert.deepEqual(c.map(x => x.itemId), ['ITEM-XLSX', 'ITEM-STORAGE']);
  const mine = c[0];
  assert.equal(mine.driveId, 'DRIVE-ME');
  assert.equal(mine.extension, 'xlsx');
  assert.equal(mine.path, '/Documents');
  assert.equal(mine.source, 'mine');
  assert.equal(mine.size, 104054);
  assert.equal(c[1].source, 'shared');
  assert.equal(c[1].sharedBy, 'Vice President');
  assert.equal(workbookKey(mine), 'DRIVE-ME!ITEM-XLSX');
});

test('findCandidates tolerates a failing sharedWithMe call', async () => {
  const c = await findCandidates(async p => { if (p.includes('/search(')) return searchResult; throw new Error('403'); }, { query: 'TPAHA' });
  assert.equal(c.length, 1);
  assert.equal(c[0].warnings.length, 0);
  assert.equal(c.warnings.length, 1);
});

test('remember / recall / forget are per tenant, account and app', () => {
  const storage = new MemStorage();
  const who = { tenantId: 'T', homeAccountId: 'U1.T', app: 'ledger' };
  const choice = { driveId: 'DRIVE-ME', itemId: 'ITEM-XLSX', name: 'TPAHA_2026 (1).xlsx', webUrl: 'https://x' };
  rememberWorkbook(storage, who, choice);
  const back = recallWorkbook(storage, who);
  assert.equal(back.itemId, 'ITEM-XLSX');
  assert.ok(back.chosenAt);
  assert.equal(recallWorkbook(storage, { ...who, homeAccountId: 'U2.T' }), null);
  assert.equal(recallWorkbook(storage, { ...who, app: 'storage' }), null);
  forgetWorkbook(storage, who);
  assert.equal(recallWorkbook(storage, who), null);
});

test('configuredWorkbooks lists the workbooks of the enabled years only, each with its year', () => {
  const years = [
    { year: 2026, enabled: true, workbook: { driveId: 'D', itemId: 'I26', name: 'a.xlsx' } },
    { year: 2027, enabled: false, workbook: { driveId: 'D', itemId: 'I27', name: 'b.xlsx' } },
    { year: 2028, enabled: true, workbook: { driveId: '', itemId: '', name: '' } },
  ];
  assert.deepEqual(configuredWorkbooks({ years }), [{ year: 2026, driveId: 'D', itemId: 'I26', name: 'a.xlsx', source: 'config' }]);
  assert.deepEqual(configuredWorkbooks({}), []);
});

// ---- Diagnostics: finding the workbook of a year that is listed but not enabled yet (2027 before activation) ----
import { configuredNames, describeNameMatch } from '../../site/js/workbook/locate.js';

const YEARS = { years: [
  { year: 2026, enabled: true, workbook: { name: 'TPAHA_2026.xlsx', driveId: 'D', itemId: 'I26' } },
  { year: 2027, enabled: false, workbook: { name: 'TPAHA_2027.xlsx', driveId: '', itemId: '' } },
] };
const file = (id, name, folder = '/drive/root:/Financial Records', when = '2026-12-14T00:00:00Z') => ({ id, name, size: 83716, lastModifiedDateTime: when, webUrl: '', parentReference: { driveId: 'DRIVE-ME', path: folder }, file: {} });

test('configuredNames lists the file name of every listed year, enabled or not, and nothing else', () => {
  assert.deepEqual(configuredNames(YEARS), [{ year: 2026, name: 'TPAHA_2026.xlsx', enabled: true }, { year: 2027, name: 'TPAHA_2027.xlsx', enabled: false }]);
  assert.deepEqual(configuredNames({ years: [{ year: 2028, enabled: false, workbook: { name: '' } }] }), []);
  assert.deepEqual(configuredNames({}), []);
});

test('findCandidates searches the member\'s own OneDrive for each configured file name, so a 2027 file is found before 2027 is enabled', async () => {
  const asked = [];
  const get = async path => {
    if (path.includes('/sharedWithMe')) return { value: [] };
    const q = decodeURIComponent(/search\(q='([^']*)'\)/.exec(path)[1]);
    asked.push(q);
    if (q === 'TPAHA_2026') return { value: [file('I26', 'TPAHA_2026.xlsx')] };
    if (q === 'TPAHA_2027') return { value: [file('I27', 'TPAHA_2027.xlsx'), file('I27T', 'TPAHA_2027_TEST_v2.xlsx'), file('I27B', 'TPAHA_2027 (1).xlsx')] };
    return { value: [] };
  };
  const c = await findCandidates(get, { query: 'TPAHA_2026', names: configuredNames(YEARS).map(n => n.name) });
  assert.deepEqual(asked, ['TPAHA_2026', 'TPAHA_2027'], 'one search per distinct name, the old term not repeated');
  assert.deepEqual(c.map(x => x.itemId).sort(), ['I26', 'I27', 'I27B', 'I27T']);
  assert.deepEqual(c.warnings, []);
});

test('one failing search does not hide what the others found', async () => {
  const get = async path => {
    if (path.includes('/sharedWithMe')) return { value: [] };
    if (path.includes('TPAHA_2027')) throw new Error('Graph 503');
    return { value: [file('I26', 'TPAHA_2026.xlsx')] };
  };
  const c = await findCandidates(get, { query: 'TPAHA_2026', names: ['TPAHA_2026.xlsx', 'TPAHA_2027.xlsx'] });
  assert.deepEqual(c.map(x => x.itemId), ['I26']);
  assert.equal(c.warnings.length, 1);
  assert.match(c.warnings[0], /TPAHA_2027/);
});

test('describeNameMatch tells the configured file from test copies, backups and numbered copies, and never chooses', () => {
  const names = configuredNames(YEARS);
  const list = [
    { name: 'TPAHA_2027.xlsx', driveId: 'D', itemId: 'A' },
    { name: 'TPAHA_2027_TEST_v2.xlsx', driveId: 'D', itemId: 'B' },
    { name: 'TPAHA_2027 (1).xlsx', driveId: 'D', itemId: 'C' },
    { name: 'TPAHA_2027 backup.xlsx', driveId: 'D', itemId: 'E' },
    { name: 'tpaha_2026.XLSX', driveId: 'D', itemId: 'F' },
    { name: 'Winter storage.xlsx', driveId: 'D', itemId: 'G' },
  ];
  const m = list.map(c => describeNameMatch(c, names, list));
  assert.deepEqual(m.map(x => x.kind), ['exact', 'similar', 'similar', 'similar', 'exact', 'other']);
  assert.deepEqual(m.map(x => x.year), [2027, 2027, 2027, 2027, 2026, null]);
  assert.match(m[0].text, /exact configured name for 2027/i);
  assert.match(m[0].text, /not enabled/i);
  assert.match(m[1].text, /not the configured name/i);
  assert.equal(m[0].ambiguous, false);
});

test('two files with the exact configured name are both flagged as ambiguous', () => {
  const names = configuredNames(YEARS);
  const list = [{ name: 'TPAHA_2027.xlsx', driveId: 'D1', itemId: 'A' }, { name: 'TPAHA_2027.xlsx', driveId: 'D2', itemId: 'B' }];
  const m = list.map(c => describeNameMatch(c, names, list));
  assert.deepEqual(m.map(x => x.ambiguous), [true, true]);
  assert.match(m[0].text, /more than one file has this exact name/i);
});
