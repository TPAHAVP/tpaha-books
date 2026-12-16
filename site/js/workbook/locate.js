// Find and confirm which workbook the app should use, and remember the choice per tenant + account.
// Workbooks are addressed by drive id + item id (opaque ids, not sharing links). Access is still
// decided by Microsoft 365: a member who cannot open the file in OneDrive cannot open it here.
const SELECT = 'id,name,size,lastModifiedDateTime,webUrl,parentReference,file,folder';
const seg = s => encodeURIComponent(String(s));

export function workbookKey({ driveId, itemId }) { return `${driveId}!${itemId}`; }

function extOf(name) { const m = /\.([A-Za-z0-9]+)$/.exec(name || ''); return m ? m[1].toLowerCase() : ''; }
function pathOf(parentReference) {
  const p = (parentReference && parentReference.path) || '';
  const i = p.indexOf('root:');
  return i >= 0 ? (p.slice(i + 5) || '/') : '';
}
function toCandidate(item, source, sharedBy) {
  return {
    driveId: (item.parentReference && item.parentReference.driveId) || '',
    itemId: item.id,
    name: item.name || '',
    extension: extOf(item.name),
    path: pathOf(item.parentReference),
    size: item.size ?? null,
    lastModified: item.lastModifiedDateTime || '',
    webUrl: item.webUrl || '',
    source,
    sharedBy: sharedBy || '',
    warnings: [],
  };
}

const stemOf = name => String(name || '').replace(/\.[A-Za-z0-9]+$/, '').trim();
/**
 * Lists .xlsx workbooks the signed-in member can see: their own OneDrive (by name) and files shared with them.
 * `graphGet(path)` performs an authenticated GET against Microsoft Graph v1.0 and returns parsed JSON.
 * `names` adds one search per configured file name (see configuredNames), so the workbook of a year that is
 * listed but not enabled yet can be found on the Diagnostics page. Used by Diagnostics only: the ledger page
 * never searches, and nothing in the list is ever chosen automatically.
 * The returned array carries a `warnings` property for partial failures.
 */
export async function findCandidates(graphGet, { query = 'TPAHA_2026', names = [] } = {}) {
  const found = [];
  const warnings = [];
  const terms = [];
  for (const t of [query, ...names.map(stemOf)]) if (t && !terms.some(x => x.toLowerCase() === t.toLowerCase())) terms.push(t);
  for (const term of terms) {
    try {
      const r = await graphGet(`/me/drive/root/search(q='${seg(term.replace(/'/g, "''"))}')?$select=${SELECT}`);
      for (const it of (r && r.value) || []) if (it.file && extOf(it.name) === 'xlsx') found.push(toCandidate(it, 'mine'));
    } catch (e) { warnings.push(`Searching your OneDrive for "${term}" failed: ${e.message}`); }
  }
  try {
    const r = await graphGet('/me/drive/sharedWithMe');
    for (const it of (r && r.value) || []) {
      const ri = it.remoteItem;
      if (!ri || !ri.file || extOf(ri.name) !== 'xlsx') continue;
      const by = ri.shared && ri.shared.sharedBy && ri.shared.sharedBy.user ? ri.shared.sharedBy.user.displayName : '';
      found.push(toCandidate(ri, 'shared', by));
    }
  } catch (e) { warnings.push(`Files shared with you could not be listed: ${e.message}`); }
  const byKey = new Map();
  for (const c of found) {
    const k = workbookKey(c);
    if (!byKey.has(k) || (byKey.get(k).source === 'shared' && c.source === 'mine')) byKey.set(k, c);
  }
  const list = [...byKey.values()].sort((a, b) => String(b.lastModified).localeCompare(String(a.lastModified)));
  list.warnings = warnings;
  return list;
}

const choiceKey = ({ tenantId, homeAccountId, app }) => `tpaha:workbook:${seg(app)}:${seg(tenantId || '-')}:${seg(homeAccountId || '-')}`;

export function rememberWorkbook(storage, who, choice) {
  const record = { driveId: choice.driveId, itemId: choice.itemId, name: choice.name || '', webUrl: choice.webUrl || '', chosenAt: new Date().toISOString() };
  storage.setItem(choiceKey(who), JSON.stringify(record));
  return record;
}
export function recallWorkbook(storage, who) {
  try {
    const raw = storage.getItem(choiceKey(who));
    if (!raw) return null;
    const obj = JSON.parse(raw);
    return obj && obj.driveId && obj.itemId ? obj : null;
  } catch { return null; }
}
export function forgetWorkbook(storage, who) { try { storage.removeItem(choiceKey(who)); } catch { /* ignore */ } }

// ---- financial years ---------------------------------------------------------------------------
// config.js carries ONE table: `years: [{ year, enabled, workbook: { name, driveId, itemId } }]`. A year is
// opened only through that table. Nothing here searches by filename, reads a remembered file, takes an id from a
// link, or substitutes one year for another: a year that cannot be resolved resolves to nothing.
const yearEntries = config => (config && Array.isArray(config.years) ? config.years : []);
const asYear = y => (typeof y === 'number' && Number.isInteger(y) ? y : (typeof y === 'string' && /^\d{4}$/.test(y) ? Number(y) : null));
const idsOf = e => (e && e.workbook && e.workbook.driveId && e.workbook.itemId ? `${e.workbook.driveId}!${e.workbook.itemId}` : '');

/**
 * The workbook of one financial year: { ok: true, year, workbook } or { ok: false, year, reason } with reason
 * 'unknown' (not in the table, or not a year), 'disabled', 'unconfigured' (enabled without a name and both ids)
 * or 'duplicate' (the year is listed twice, or its ids are also listed under another year). A refusal carries
 * no workbook, so a caller has nothing to fall back to.
 */
export function resolveYear(config, year) {
  const y = asYear(year);
  const all = yearEntries(config);
  const mine = y === null ? [] : all.filter(e => e && asYear(e.year) === y);
  if (!mine.length) return { ok: false, year: y, reason: 'unknown' };
  if (mine.length > 1) return { ok: false, year: y, reason: 'duplicate' };
  const e = mine[0];
  const ids = idsOf(e);
  if (ids && all.some(o => o !== e && idsOf(o) === ids)) return { ok: false, year: y, reason: 'duplicate' };
  if (e.enabled !== true) return { ok: false, year: y, reason: 'disabled' };
  if (!ids || !e.workbook.name) return { ok: false, year: y, reason: 'unconfigured' };
  return { ok: true, year: y, workbook: { driveId: e.workbook.driveId, itemId: e.workbook.itemId, name: e.workbook.name, source: 'config' } };
}

/** The years to offer, in table order: [{ year, label, available, reason, note }]. Only `available` years can be opened. */
export function listYears(config) {
  return yearEntries(config).filter(e => e && asYear(e.year) !== null).map(e => {
    const r = resolveYear(config, e.year);
    return { year: r.year, label: `${r.year} Financials`, available: r.ok, reason: r.ok ? '' : r.reason, note: r.ok ? '' : r.reason === 'disabled' ? 'Coming soon' : 'Unavailable' };
  });
}

/**
 * The file name config.js gives for each listed year, enabled or not: [{ year, name, enabled }]. Names only, for
 * the Diagnostics search and its "is this the configured file?" column. It carries no ids and opens nothing.
 */
export function configuredNames(config) {
  return yearEntries(config)
    .filter(e => e && asYear(e.year) !== null && e.workbook && typeof e.workbook.name === 'string' && e.workbook.name.trim() !== '')
    .map(e => ({ year: asYear(e.year), name: e.workbook.name.trim(), enabled: e.enabled === true }));
}

/**
 * How one search result relates to the configured names: 'exact' (the configured file name of a year), 'similar'
 * (contains a configured name but is not it: a test copy, a backup, a numbered copy) or 'other'. `ambiguous` is
 * true when more than one distinct file in `list` carries the same exact name. Words only: it never chooses.
 */
export function describeNameMatch(candidate, names, list = []) {
  const lower = String(candidate.name || '').trim().toLowerCase();
  const exact = names.find(n => n.name.toLowerCase() === lower);
  if (exact) {
    const same = new Set(list.filter(c => String(c.name || '').trim().toLowerCase() === lower).map(workbookKey));
    const ambiguous = same.size > 1;
    return {
      kind: 'exact', year: exact.year, ambiguous,
      text: `Exact configured name for ${exact.year}${exact.enabled ? '' : ` (${exact.year} is not enabled in config.js)`}.${ambiguous ? ' More than one file has this exact name: compare the folder, the owner and the ids before relying on either.' : ''}`,
    };
  }
  const near = names.find(n => lower.includes(stemOf(n.name).toLowerCase()));
  if (near) return { kind: 'similar', year: near.year, ambiguous: false, text: `Similar to ${near.name}, but not the configured name (a test copy, a backup or a numbered copy).` };
  return { kind: 'other', year: null, ambiguous: false, text: '' };
}

/** The enabled years' workbooks, for the Diagnostics page's list of configured files. */
export function configuredWorkbooks(config) {
  return listYears(config).filter(y => y.available).map(y => ({ year: y.year, ...resolveYear(config, y.year).workbook }));
}

/** Words for a year that cannot be opened. No ids, and no other year offered in its place. */
export function describeYearUnavailable(reason, year) {
  const name = asYear(year) === null ? 'That year' : `${asYear(year)} Financials`;
  const reasons = {
    disabled: `${name} is not open yet (coming soon). The treasurer enables a year once its workbook has been prepared and checked.`,
    unconfigured: `${name} is switched on in the site configuration, but its workbook is not fully set there. Tell the person who publishes the site.`,
    duplicate: `${name} cannot be opened because the site configuration lists a year or a workbook more than once, so the page cannot tell which workbook is meant. Tell the person who publishes the site.`,
    unknown: `${name} is not a financial year this site knows about.`,
  };
  return {
    title: `${name} is unavailable`,
    reason: reasons[reason] || reasons.unknown,
    scope: 'Nothing was opened and nothing was written. The page opens only the workbook configured for the year you choose; it does not search for files or open a different year instead.',
    detail: `reason: ${reasons[reason] ? reason : 'unknown'}`,
  };
}

/**
 * Words for a workbook that answered, but is not the workbook of the chosen year (its own year cell,
 * ConfigHidden!A1, holds another year or no year). The page stops there: it reads no record and writes nothing,
 * least of all a "corrected" year.
 */
export function describeYearMismatch(err, year, name) {
  const e = err || {};
  const y = asYear(year);
  const file = name || 'The configured workbook';
  const mismatch = e.step === 'year-mismatch' && e.found !== undefined && e.found !== null;
  return {
    title: mismatch ? `${file} is not the ${y} workbook` : `Could not confirm that ${file} is the ${y} workbook`,
    reason: mismatch
      ? `The workbook set for ${y} Financials says it is for ${e.found}. The page stopped before reading any record. Nothing was written.`
      : `The workbook set for ${y} Financials does not hold a year where the page expects one, so it cannot be confirmed as the ${y} workbook. The page stopped before reading any record. Nothing was written.`,
    scope: 'The page does not correct the workbook, and does not open another year instead. Tell the treasurer: either the wrong file is set for this year in the site configuration, or the year inside the workbook needs to be corrected in Excel.',
    detail: `check: ${e.step || 'year'} · expected ${y}${mismatch ? ` · found ${e.found}` : ''}`,
  };
}

/**
 * The workbook the ledger opens for the chosen year: the one in the year table, always. A choice this device
 * remembered for the signed-in account (a test copy picked through the old picker) is ignored and removed.
 * When the year cannot be resolved nothing is opened: no remembered copy, no other year, no search.
 * Returns { workbook, year, replaced, reason }.
 */
export function startupWorkbook({ config, year, storage, who }) {
  const r = resolveYear(config, year);
  if (!r.ok) return { workbook: null, year: r.year, replaced: null, reason: r.reason };
  const remembered = recallWorkbook(storage, who);
  if (remembered) forgetWorkbook(storage, who);
  return { workbook: r.workbook, year: r.year, replaced: remembered, reason: '' };
}

/**
 * Words for a failure to open the configured workbook. `title`, `reason`, `scope` and `detail` are sentences
 * for the page; the drive and item ids are deliberately not among them.
 */
export function describeAccessFailure(err, name) {
  const e = err || {};
  const status = Number(e.status) || 0;
  const code = String(e.innerCode || e.code || '');
  const message = e.message ? String(e.message) : '';
  let reason;
  // A 403 is not proof that the workbook is unshared: Graph also refuses when the permission the site signed in
  // with does not reach a file in another member's OneDrive (seen 2026-11-05 for a member who could open the
  // file in Excel). Name both causes; assert neither.
  if (status === 403 || /accessDenied|forbidden|unauthenticated/i.test(code)) reason = `Microsoft 365 refused this page's request to open ${name || 'the workbook'} (access denied). That happens when the permission the site signs in with does not reach a workbook kept in another member's OneDrive, even if you can open the same file in Excel, or when the workbook is not shared with your account. Nothing was changed. Tell the treasurer and quote the details below.`;
  else if (status === 401) reason = 'Your sign-in is no longer valid. Use "Use another account" below to sign in again, then choose the year.';
  else if (status === 404 || /itemNotFound|notFound/i.test(code)) reason = `The configured workbook was not found where the site expects it. It may have been moved, renamed or deleted. Nothing has been changed; tell the treasurer before doing anything else.`;
  else if (status === 0) reason = `Microsoft 365 could not be reached (${message || 'network problem'}). Check the connection and try again.`;
  else reason = `Microsoft 365 refused the request${message ? `: ${message}` : ''}. Try again in a moment; if it keeps failing, tell the treasurer.`;
  const parts = [status ? `HTTP ${status}` : 'no HTTP answer'];
  if (code) parts.push(`code ${code}`);
  if (e.requestId) parts.push(`request-id ${e.requestId}`);
  return {
    title: `Could not open ${name || 'the configured workbook'}`,
    reason,
    scope: 'This page opens only the workbook configured for the year you chose and does not search for other copies or open another year instead. Nothing was written.',
    detail: parts.join(' · '),
  };
}
