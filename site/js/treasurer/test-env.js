// TEST MODE only. The page is served from a local address, config.js then carries no Microsoft ids, and the
// Treasurer runs against in-memory sample workbooks with made-up figures. Nothing here can reach Microsoft 365.
//
// Two sample workbooks exist, one per financial year, each behind its own made-up item id, so the tests can
// tell which workbook a request went to. Both years are on, as published. A test that needs a year that is not
// open yet switches 2027 off for its own tab (sessionStorage `tpaha:test-2027-disabled` = '1'): listed, "Coming
// soon", no ids. A request for any other item id is answered 404, as OneDrive answers for a file that is not there.
import { MockWorkbook } from '../workbook/mock-excel.js';
import { SAMPLE_WORKBOOK, SAMPLE_WORKBOOK_2027, SAMPLE_WORKBOOK_2027_CLEAN } from '../workbook/sample-workbook.js';

const OFF_2027_KEY = 'tpaha:test-2027-disabled';    // 2027 as it was before its activation: listed, disabled, no ids
const CLEAN_2027_KEY = 'tpaha:test-2027-clean';     // the 2027 sample takes the shape of a new year's workbook: no rows, blank balance
const ACK_KEY = 'tpaha:test-writer-ack';            // older tests skip the one-writer question; the published page has no such switch
const FAIL_KEY = 'tpaha:test-fail-first-request';   // a failure the sample workbook returns to the first matching request of the next year opened
const STATE_KEYS = { 2026: 'tpaha:test-mock-state', 2027: 'tpaha:test-mock-state:2027' };   // the samples survive a reload of this tab
const TEST_2027 = { name: 'TPAHA_2027 (test).xlsx', driveId: 'TEST', itemId: 'TEST-2027' };   // as in config.js for local pages
const OFF_2027 = { name: 'TPAHA_2027 (sample).xlsx', driveId: '', itemId: '' };

const itemIdOf = (url, opts) => {
  const path = new URL(url).pathname;
  let m = /\/items\/([^/?]+)/.exec(path);
  if (!m && /\/\$batch$/.test(path) && opts && opts.body) {
    try { const first = (JSON.parse(opts.body).requests || [])[0]; m = first ? /\/items\/([^/?]+)/.exec(first.url) : null; } catch { m = null; }
  }
  return m ? decodeURIComponent(m[1]) : null;
};
const notFound = () => new Response(JSON.stringify({ error: { code: 'itemNotFound', message: 'The resource could not be found.', innerError: { code: 'itemNotFound' } } }), { status: 404, headers: { 'Content-Type': 'application/json', 'request-id': `mock-${Date.now()}` } });

export function createTestEnv(config, { session = globalThis.sessionStorage } = {}) {
  const read = key => { try { return session.getItem(key); } catch { return null; } };
  const off2027 = read(OFF_2027_KEY) === '1';
  const years = (config.years || []).map(e => (off2027 && Number(e.year) === 2027 ? { ...e, enabled: false, workbook: { ...OFF_2027 } } : e));
  const sample2027 = read(CLEAN_2027_KEY) === '1' ? SAMPLE_WORKBOOK_2027_CLEAN : SAMPLE_WORKBOOK_2027;
  const mocks = { 2026: new MockWorkbook(SAMPLE_WORKBOOK), 2027: new MockWorkbook(sample2027, { name: TEST_2027.name }) };
  for (const [year, mock] of Object.entries(mocks)) {
    try { const saved = read(STATE_KEYS[year]); if (saved) mock.importState(JSON.parse(saved)); } catch { /* a fresh sample */ }
    mock.onChange = m => { try { session.setItem(STATE_KEYS[year], JSON.stringify(m.exportState())); } catch { /* ignore */ } };
  }
  const byItem = new Map();
  for (const e of years) {
    const mock = mocks[Number(e.year)];
    if (mock && e.enabled === true && e.workbook && e.workbook.itemId) byItem.set(e.workbook.itemId, mock);
  }
  return {
    /** The site configuration as the tests see it: identical to the served one unless a test switched 2027 off. */
    config: { ...config, years },
    mocks,
    fetch(url, opts) {
      const mock = byItem.get(itemIdOf(url, opts));
      return mock ? mock.fetch(url, opts) : Promise.resolve(notFound());
    },
    /** TEST MODE only: a test may answer the one-writer question in advance. The published page always asks. */
    writerAcknowledged() { return read(ACK_KEY) === '1'; },
    /** Hands a failure a test asked for to the workbook of the year being opened. Used once. */
    applyInjectedFailure(year) {
      const mock = mocks[Number(year)];
      if (!mock) return;
      try {
        const raw = session.getItem(FAIL_KEY);
        if (!raw) return;
        session.removeItem(FAIL_KEY);
        mock.failNext(JSON.parse(raw));
      } catch { /* no injected failure */ }
    },
  };
}
