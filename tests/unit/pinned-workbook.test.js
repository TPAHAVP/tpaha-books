// The published ledger page opens one workbook, the one pinned in config.js, for every member on every device.
// A workbook remembered earlier on the device (a test copy chosen through the old picker) is ignored and
// forgotten, and an access failure is reported as such: the page never searches for other copies.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { describeAccessFailure } from '../../site/js/workbook/locate.js';

// (Which workbook a year opens, and that a remembered copy is never used: tests/unit/years.test.js.)

// 2026-11-05: the secretary could open the workbook in Excel yet the page got 403 accessDenied. A 403 from Graph
// can mean the site's sign-in permission does not reach a workbook in another member's OneDrive, not only that
// the workbook is unshared, so the wording must not assert that the member lacks sharing permission.
test('describeAccessFailure: 403 names the refusal and both possible causes, never asserting the member is unshared', () => {
  const t = describeAccessFailure({ status: 403, code: 'AccessDenied', innerCode: 'accessDenied', message: 'Access denied', requestId: 'req-1' }, 'TPAHA_2026.xlsx');
  assert.match(t.title, /Could not open TPAHA_2026\.xlsx/);
  assert.match(t.reason, /refused|access denied/i, 'states what Microsoft 365 did');
  assert.match(t.reason, /permission/i, 'names the site sign-in permission as a possible cause');
  assert.match(t.reason, /Excel/, 'says this can happen even when Excel opens the file');
  assert.match(t.reason, /shared/i, 'sharing remains a possible cause');
  assert.doesNotMatch(t.reason, /does not have access|has been withdrawn|Ask the treasurer to share/i, 'no assertion that the member lacks sharing permission');
  assert.match(t.detail, /403/);
  assert.match(t.detail, /accessDenied/);
  assert.match(t.detail, /req-1/);
  assert.match(t.scope, /does not search for other copies/i);
  assert.doesNotMatch(JSON.stringify(t), /b!|01ITEM/, 'no drive or item id in the wording');
  assert.match(t.scope, /another year/i, 'and no other year is opened instead');
  // The same wording when only the code says access was denied.
  assert.equal(describeAccessFailure({ code: 'accessDenied', message: 'Access denied' }, 'TPAHA_2026.xlsx').reason, t.reason);
});

test('describeAccessFailure: 404 says the configured workbook was not found; other failures state status and code', () => {
  assert.match(describeAccessFailure({ status: 404, code: 'itemNotFound', message: 'The resource could not be found.' }, 'TPAHA_2026.xlsx').reason, /not found|moved|renamed|deleted/i);
  const t = describeAccessFailure({ status: 503, code: 'ServiceUnavailable', innerCode: 'serviceUnavailable', message: 'Try later' }, 'TPAHA_2026.xlsx');
  assert.match(t.reason, /Try later/);
  assert.match(t.detail, /503/);
  const n = describeAccessFailure({ status: 0, message: 'Failed to fetch' }, 'TPAHA_2026.xlsx');
  assert.match(n.reason, /could not be reached|Failed to fetch/i);
});
