/**
 * Resilient TDoc list (Code.js 2.33.0, 2026-12-20) -- docs/RESILIENT_TDOC_LIST.md.
 *
 * The Portal's Excel export served the workbook of 87019 (5 TDocs) for MBS SWG post 138/1 (87018, 31 TDocs), and the
 * workbook of earlier calls for 86178. These tests run the REAL build, update, Linked Meetings preview and Close Report of
 * tests/helpers/template-report.js against REAL Portal responses of 2026-12-20 (tests/fixtures/portal-lists-20261220):
 * the TDoc list pages (TdocList.aspx) of 87018, 87019, 86178 and the unaffected 86172, and the workbooks
 * (GenerateDocumentList.aspx) the Portal served for them. Synthetic variants are derived from those (named so).
 *
 *   A.  control 86172: page and workbook agree -- the workbook is used, as before, byte for byte; its metadata is kept
 *   B.  87018: the reproduction (T-2026.10.39 refuses every update) and the fix (the page's 31 TDocs; nothing of 87019)
 *   C.  87018 + linked 87019: the preview (refused on .39, ok now), the update (36 TDocs), cross-year revisions,
 *       reallocations, idempotence, the snapshot of 87019 only
 *   D.  86178: the page's 116 TDocs, none of the earlier calls' workbook
 *   E.  sources that are wrong, behind, incomplete, paged, duplicated, unavailable -- each case
 *   F.  the snapshot: kept, used, merged (never removed), pieces, too large, damaged; refused runs and readers write nothing
 *   G.  sessions: an unknown time keeps the Session cell; the snapshot gives the times back
 *   H.  Close Report, a main meeting, TDOC_LIST_SOURCE_MODE
 *   I.  pure rules
 *   L., M.  owner decisions D1-D6 and their review; N.  owner decisions of 2026-12-21, the Portal defect and the MCC rename
 *   O.  the real responses of 2026-12-21, after the rename (tests/fixtures/portal-lists-20261221)
 *   P.  what the first validation on the disposable copy reported (2026-12-21)
 *   Q.  the agenda items Linked Meetings knows, in a copied and in an existing report (2026-12-21)
 *   R.  "Revised to": the number as the Portal spells it; the count of the Disposition Summary (2026-12-21)
 *   J.  what changed in Code.js and ReportCreator.js (ledger)
 *
 * Run: node tests/resilient-tdoc-list.test.js
 */

const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const { loadCode, CODE_JS_PATH } = require('./helpers/load-code.js');
const { templateReport } = require('./helpers/template-report.js');
const { codeWithoutResilientList, creatorWithoutResilientList, RESILIENT_LIST_SECTION_FUNCTIONS, RESILIENT_LIST_CHANGED_FUNCTIONS, RESILIENT_LIST_CREATOR_CHANGED_FUNCTIONS } = require('./helpers/before-structure-fix.js');

let failures = 0;
function check(name, actual, expected) {
  const a = JSON.stringify(actual);
  const e = JSON.stringify(expected);
  if (a === e) {
    console.log('  ok   ' + name);
  } else {
    failures++;
    console.log('  FAIL ' + name + '\n         expected ' + e + '\n         actual   ' + a);
  }
}

const FIX = path.join(__dirname, 'fixtures', 'portal-lists-20261220');
const PAGE = {};
const BOOK = {};
['87018', '87019', '86178', '86172'].forEach((m) => {
  PAGE[m] = zlib.gunzipSync(fs.readFileSync(path.join(FIX, 'html-' + m + '.html.gz'))).toString('utf8');
  BOOK[m] = JSON.parse(fs.readFileSync(path.join(FIX, 'xlsx-' + m + '.json'), 'utf8'));
});
const CODE = fs.readFileSync(CODE_JS_PATH, 'utf8').replace(/\r/g, '');
const MBS_AGENDA_CSV_86172 = fs.readFileSync(path.join(__dirname, 'fixtures', 'meeting-86172-agenda.csv'), 'utf8');
// The agenda.csv of the MBS series as captured for 86172 (October), with the titles of items 2.6 and 4.5 as the 87018 page
// gives them (synthetic: the series agenda moved on by December, and its current agenda.csv was not captured).
const MBS_AGENDA_CSV = (() => {
  const page = zlib.gunzipSync(fs.readFileSync(path.join(FIX, 'html-87018.html.gz'))).toString('utf8');
  const titles = {};
  page.replace(/<span[^>]*title="([^"]*)"[^>]*class="agendaItem"[^>]*>([^<]*)<\/span>/g, (m, title, item) => { titles[item.trim()] = title.replace(/&amp;/g, '&').replace(/&quot;/g, '"'); return m; });
  return MBS_AGENDA_CSV_86172.split('\n')
    .map((line) => { const m = /^"(2\.6|4\.5)",/.exec(line); return m ? '"' + m[1] + '","' + titles[m[1]] + '"' + (line.endsWith('\r') ? '\r' : '') : line; }).join('\n');
})();
const CREATOR = fs.readFileSync(path.join(__dirname, '..', 'template', 'ReportCreator.js'), 'utf8').replace(/\r/g, '');
const BEFORE = codeWithoutResilientList(CODE);
/** describeUpdateReportNowFailure_() of ReportCreator.js: the text Update Report Now shows. */
/** describeUpdateReportNowNotice_() of ReportCreator.js: the notice after a completed update (owner decision D3; not an error). */
const notice = (() => { const at = CREATOR.indexOf('function describeUpdateReportNowNotice_('); const end = CREATOR.indexOf('\n}\n', at) + 2; return new Function(CREATOR.slice(at, end) + '\nreturn describeUpdateReportNowNotice_;')(); })();
const describe = (() => { const at = CREATOR.indexOf('function describeUpdateReportNowFailure_('); const end = CREATOR.indexOf('\n}\n', at) + 2; return new Function(CREATOR.slice(at, end) + '\nreturn describeUpdateReportNowFailure_;')(); })();
const LIST_URL = (m) => 'https://portal.3gpp.org/ngppapp/GenerateDocumentList.aspx?meetingId=' + m;
const MBS_DOCS = 'https://ftp.3gpp.org/TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_MBS/Docs/';
const range = (a, b) => Array.from({ length: b - a + 1 }, (x, i) => a + i);
const I26 = (n) => 'S4aI2601' + String(n).padStart(2, '0');
const PAGE_87018 = range(27, 57).map(I26);
const PAGE_87019 = range(1, 5).map((n) => 'S4aI27000' + n);
const ANCHOR = (m, tdoc) => JSON.stringify({ tdoc: tdoc, meetingId: m, tdocListUrl: LIST_URL(m), acceptedAt: '2026-12-16T15:00:00.000Z' });
const MBS_AGENDA = [['1', 'Opening'], ['2', 'MBS'], ['2.4', '5G Media Streaming'], ['2.6', 'Energy'], ['2.7', 'Other work items'], ['4', 'Other'], ['4.5', 'Q4RTC'], ['5', 'Close']]
  .map(([number, title]) => ({ number: number, title: title, level: number.split('.').length, heading: 'NORMAL', text: '' }));
const SIXG_AGENDA = ['1', '2', '3', '4', '5', '6', '7', '8', '9', '10', '11', '12'].map((n) => ({ number: n, title: 'Item ' + n, level: 1, heading: 'NORMAL', text: '' }));
const CONTROL_AGENDA = MBS_AGENDA.concat(['2.1', '2.2', '2.3', '2.5', '2.8', '2.9', '3', '3.1', '3.2', '4.1', '4.2', '4.3', '4.4'].map((n) => ({ number: n, title: 'Item ' + n, level: n.split('.').length, heading: 'NORMAL', text: '' })));

const cellLink = (cell) => cell.editAsText().getLinkUrl(0) || '';
const snapshot = (body) => JSON.stringify(body._children.map((c) => (c.getType() === 'TABLE'
  ? ['T', Array.from({ length: c.getNumRows() }, (x, r) => Array.from({ length: c.getRow(r).getNumCells() }, (y, k) => [c.getRow(r).getCell(k).getText(), cellLink(c.getRow(r).getCell(k))]))]
  : ['P', c.getHeading(), c.getText()])));
const props = (r) => JSON.stringify(Object.keys(r.docProps._store).sort().map((k) => [k, r.docProps._store[k]]));
const propsNoClock = (r) => props(r).replace(/\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(\.\d+)?Z/g, 'iso').replace(/\\"ts\\":\d+/g, 'ts');
const keys = (r, re) => Object.keys(r.docProps._store).filter((k) => re.test(k)).sort();
const tableOf = (r, tdoc) => r.table(tdoc);
const cellOf = (table, label) => { for (let i = 0; i < table.getNumRows(); i++) if (table.getRow(i).getCell(0).getText().trim() === label) return table.getRow(i).getCell(1).getText(); return null; };
const registration = (r) => {
  const t = r.body._children.filter((c) => c.getType() === 'TABLE' && c.getRow(0).getNumCells() >= 4 && c.getRow(0).getCell(0).getText().trim() === 'TDoc' && c.getRow(0).getCell(3).getText().trim() === 'Agenda Item')[0];
  return t ? Array.from({ length: t.getNumRows() }, (x, i) => Array.from({ length: t.getRow(i).getNumCells() }, (y, k) => t.getRow(i).getCell(k).getText())) : [];
};

/** A workbook (fixture shape) as the fake sheet serves it: the values, the display values, the TDoc links. */
function sheetOf(book) {
  const values = [book.header].concat(book.rows);
  const noLink = { getLinkUrl: () => null };
  const tdocCol = book.header.indexOf('TDoc');
  const rich = [book.header.map(() => noLink)].concat(book.rows.map((row, i) => row.map((v, c) => (c === tdocCol && book.tdocLinks[i] ? { getLinkUrl: () => book.tdocLinks[i] } : noLink))));
  const sheet = { getDataRange: () => ({ getValues: () => values, getRichTextValues: () => rich }),
    getRange: (row, col, rows) => ({ getDisplayValues: () => values.map((v) => [String(v[col - 1] === undefined || v[col - 1] === null ? '' : v[col - 1])]).slice(row - 1, row - 1 + rows) }) };
  return { getSheets: () => [sheet], getSpreadsheetTimeZone: () => 'UTC' };
}
/** A synthetic variant of a real workbook: its rows filtered or added to (named as such where used). */
const bookWith = (book, rows) => ({ header: book.header, rows: rows.map((x) => x.row), tdocLinks: rows.map((x) => x.link) });
const bookRows = (book) => book.rows.map((row, i) => ({ row: row, link: book.tdocLinks[i] }));

/**
 * A report whose fake Portal serves, by meeting ID, `portal.pages[id]` (HTML text, a number for an HTTP status, or
 * 'throw') and `portal.books[id]` (a workbook, a number, or 'throw'). portal.reads: every Portal read, in order.
 */
function report(o) {
  const r = templateReport({ props: Object.assign({ MEETING_ID: '87018', TDOC_LIST_URL: LIST_URL('87018'), AGENDA_TDOC: null, REPORT_SUFFIX: 'MBS', FTP_BASE: MBS_DOCS,
    AGENDA_CSV_URL: 'https://ftp.3gpp.org/TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_MBS/Agenda/agenda.csv', MEETING_NAME: 'SA4-e (AH) MBS SWG post 138/1' }, o.props || {}), agenda: o.agenda || MBS_AGENDA, tableSeparators: true, endParagraph: true, code: o.code, requirePortalPage: true });
  r.portal = { pages: Object.assign({}, o.pages || {}), books: Object.assign({}, o.books || {}), reads: [] };
  let current = null;
  const fetch = r.s.UrlFetchApp.fetch;
  r.s.UrlFetchApp.fetch = (url, opt) => {
    const page = /TdocList\.aspx\?meetingId=(\d+)$/.exec(String(url));
    if (page) {
      r.portal.reads.push('page ' + page[1]);
      const answer = r.portal.pages[page[1]];
      if (answer === 'throw') throw new Error('Address unavailable: ' + url);
      if (answer === undefined || typeof answer === 'number') return { getResponseCode: () => (answer || 404), getContentText: () => '' };
      return { getResponseCode: () => 200, getContentText: () => answer };
    }
    const list = /GenerateDocumentList\.aspx\?meetingId=(\d+)$/.exec(String(url));
    if (list) {
      r.portal.reads.push('xlsx ' + list[1]);
      const answer = r.portal.books[list[1]];
      if (answer === 'throw') throw new Error('Address unavailable: ' + url);
      if (answer === undefined || typeof answer === 'number') return { getResponseCode: () => (answer || 404), getBlob: () => ({ getBytes: () => [], setName() { return this; }, getContentType: () => 'text/html' }) };
      current = answer;
      return { getResponseCode: () => 200, getBlob: () => ({ getBytes: () => [0x50, 0x4B, 3, 4], setName() { return this; } }) };
    }
    // The real agenda.csv of the MBS series (tests/fixtures/meeting-86172-agenda.csv): the agenda of an MBS report.
    if (/\/SA4_MBS\/Agenda\/agenda\.csv$/.test(String(url))) return { getResponseCode: () => 200, getContentText: () => (r.docProps.getProperty('MEETING_ID') === '86172' ? MBS_AGENDA_CSV_86172 : MBS_AGENDA_CSV) };
    return fetch(url, opt);
  };
  r.s.SpreadsheetApp.open = () => sheetOf(current);
  return r;
}
const groupsOf = (g) => Object.keys(g).sort().map((item) => [item, g[item].tdocs.map((td) => String(td.row[td.tdocCol])).sort()]);
const numbersOf = (g) => [].concat(...Object.keys(g).map((item) => g[item].tdocs.map((td) => String(td.row[td.tdocCol])))).sort();

// ---------------------------------------------------------------- A
console.log('A. Control 86172: the page and the workbook agree');
{
  const control = () => report({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172') }, agenda: CONTROL_AGENDA, pages: { 86172: PAGE['86172'] }, books: { 86172: BOOK['86172'] } });
  const now = control();
  const built = now.build();
  const u = now.update();
  check('build and update succeed; 47 TDoc tables', [built.ok, u.success, now.order().length], [true, true, 47]);
  check('the page and the workbook are read, page first', now.portal.reads.slice(0, 2), ['page 86172', 'xlsx 86172']);
  const before = report({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172') }, agenda: CONTROL_AGENDA, pages: { 86172: PAGE['86172'] }, books: { 86172: BOOK['86172'] }, code: BEFORE.code });
  before.build(); before.update();
  check('the document is that of T-2026.10.39, byte for byte', snapshot(now.body) === snapshot(before.body), true);
  const extra = keys(now, /^TDOC_LIST_/).filter((k) => !before.docProps.getProperty(k));
  check('... the properties too, but for the snapshot of 86172 and the export history (D2; nothing else; no status)', extra, ['TDOC_LIST_EXPORT_HISTORY', 'TDOC_LIST_SNAPSHOT_86172', 'TDOC_LIST_SNAPSHOT_86172_a1']);
  const snap = now.exec(() => now.s.readTdocListSnapshot_(now.s.getReportStateStore_(null), '86172'));
  const first = snap.tdocs.S4aI260080;
  check('the snapshot: 47 TDocs; S4aI260080 with its contact, upload and reservation time from the workbook', [Object.keys(snap.tdocs).length, !!first.c, first.u, first.r], [47, true, 'T2026-09-28T23:35:31', 'T2026-09-28T16:12:28']);
  check('Update Report Now says nothing more', [u.tdocListSources === undefined, describe(u)], [true, '']);
  check('with TDOC_LIST_SOURCE_MODE=excel: an update reads no page (the T-2026.10.39 path); the build did', (() => {
    const x = control(); x.docProps.setProperty('TDOC_LIST_SOURCE_MODE', 'excel'); x.build(); x.portal.reads.length = 0; x.update(); return [x.portal.reads.filter((s) => s.indexOf('page') === 0), snapshot(x.body) === snapshot(before.body)];
  })(), [[], true]);
}

// ---------------------------------------------------------------- B
console.log('B. 87018: the Portal serves 87019\'s workbook');
{
  check('the fixtures: the workbooks served for 87018 and 87019 are the same; the pages list 31 and 5 TDocs',
    [JSON.stringify(BOOK['87018']) === JSON.stringify(BOOK['87019']), BOOK['87018'].rows.map((x) => x[0]), (PAGE['87018'].match(/contributions found, displaying 1 to (\d+)/) || [])[1], (PAGE['87019'].match(/contributions found, displaying 1 to (\d+)/) || [])[1]],
    [true, PAGE_87019, '31', '5']);
  const live = (code) => report({ props: { TDOC_LIST_ANCHOR: ANCHOR('87018', 'S4aI260127') }, pages: { 87018: PAGE['87018'] }, books: { 87018: BOOK['87018'] }, code: code });
  // The report as it was (built when the workbook was right): here built from the page, then given the stored anchor.
  const old = live(BEFORE.code);
  const docBefore = snapshot(old.body);
  const refused = old.update();
  check('REPRODUCTION, T-2026.10.39: the update is refused for want of S4aI260127, nothing changed',
    [refused.success, refused.notUpdated, /no row for S4aI260127/.test(refused.error), snapshot(old.body) === docBefore], [false, true, true, true]);
  const r = live();
  const built = r.build();
  check('the build takes the page: 31 TDoc tables, S4aI260127 ... 157, none of 87019', [built.ok, r.order().slice().sort()], [true, PAGE_87018]);
  const u = r.update();
  check('the update passes the identity guard on the stored anchor S4aI260127', [u.success, r.logs.some((l) => /TDoc list identity: the list of this meeting \(anchor\)/.test(l))], [true, true]);
  check('... and says the workbook was not used: 5 of its 5 TDocs are not on the page', u.tdocListSources && /NOT used: 5 of its 5 TDocs are not on the meeting's page \(S4aI270001/.test(u.tdocListSources[0]), true);
  check('... nor invented: no contact for the 31 (no snapshot of 87018 was ever made)', /31 contact\(s\)/.test(u.tdocListSources[0]), true);
  check('the Contact cells are empty, Title, Source, Status and the links are the page\'s',
    [cellOf(tableOf(r, 'S4aI260127'), 'Contact'), cellOf(tableOf(r, 'S4aI260127'), 'Source'), cellOf(tableOf(r, 'S4aI260133'), 'Agenda Item'), cellLink(tableOf(r, 'S4aI260131').getRow(0).getCell(1)), cellLink(tableOf(r, 'S4aI260132').getRow(0).getCell(1))],
    ['', 'Orange, BBC', '4.5', 'https://www.3gpp.org/ftp/TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_MBS/Docs/S4aI260131.zip', '']);
  check('no snapshot of 87018 (nothing validated); the status is kept for Report Status Summary', [keys(r, /^TDOC_LIST_SNAPSHOT_/), !!r.docProps.getProperty('TDOC_LIST_SOURCE_STATUS')], [[], true]);
  check('Report Status Summary shows it', r.exec(() => r.s.tdocListSourceStatusLines_(null)).join('').indexOf('NOT used') !== -1, true);
  check('Update Report Now: "The report was updated, but METADATA INCOMPLETE -- ..." (D3: membership verified, metadata incomplete)',
    /^METADATA INCOMPLETE -- The TDocs of meeting 87018 were taken from the Portal's TDoc list page \(31 TDocs; membership verified\)/.test(notice(u)) && describe(u) === '', true);
  const doc = snapshot(r.body);
  const again = r.update();
  check('a second update changes nothing (idempotent)', [again.success, snapshot(r.body) === doc], [true, true]);
  // A wrong page (a page of another meeting): not the meeting's page (its form names 87019); and the export is known
  // to serve another meeting's list (the build compared it) -- D2: refused, not taken unverified; nothing changed.
  const swapped = live(); swapped.build(); swapped.portal.pages['87018'] = PAGE['87019'];
  const d2 = snapshot(swapped.body);
  const s2 = swapped.update();
  check('a page of another meeting (87019\'s for 87018) is not the meeting\'s page; the export is known foreign (D2): refused, nothing changed',
    [s2.success, s2.notUpdated, /the page shows meeting 87019, not 87018/.test(s2.error), /Excel export has served another meeting's list since/.test(s2.error), snapshot(swapped.body) === d2], [false, true, true, true, true]);
}

// ---------------------------------------------------------------- C
console.log('C. 87018 + linked 87019');
const RECORD = { key: 'L1', meetingId: '87019', name: 'SA4-e (AH) MBS SWG post 138/1', startDate: '2027-02-04', endDate: '2027-02-04', tdocListUrl: LIST_URL('87019'),
  agendaTdoc: '', anchor: { tdoc: 'S4aI270001', acceptedAt: '2026-12-20T19:00:00.000Z' }, ftpBase: MBS_DOCS, revisionsUrl: '', agendaMap: {} };
const linkedReport = (code) => {
  const r = report({ props: { TDOC_LIST_ANCHOR: ANCHOR('87018', 'S4aI260127') }, pages: { 87018: PAGE['87018'], 87019: PAGE['87019'] }, books: { 87018: BOOK['87018'], 87019: BOOK['87019'] }, code: code });
  r.s.resolveMeetingById_ = (id) => (String(id) === '87019' ? { meeting: { type: 'adhoc', name: RECORD.name, startDate: '2027-02-04 15:30:00', endDate: '2027-02-04 19:30:00' }, documents: {}, sources: { ftpBase: MBS_DOCS } } : null);
  return r;
};
{
  const old = linkedReport(BEFORE.code);
  const pOld = old.exec(() => old.s.linkedMeetingPreview_('87019', null));
  check('REPRODUCTION, T-2026.10.39: the preview cannot compare with the report\'s own list (no row for S4aI260127)',
    [pOld.incomplete, pOld.warnings.some((w) => /report's own meeting could not be read for the comparison .*no row for S4aI260127/.test(w))], [true, true]);
  const r = linkedReport();
  r.build();
  const docBuilt = snapshot(r.body);
  const propsBuilt = props(r);
  const p = r.exec(() => r.s.linkedMeetingPreview_('87019', null));
  check('the preview now: ok, complete, 5 TDocs, no duplicates, no unmapped item, first-use anchor S4aI270001',
    [p.ok, p.incomplete, p.counts.tdocs, p.duplicates, p.unmapped, p.record.anchor.tdoc], [true, false, 5, [], [], 'S4aI270001']);
  check('... read only: the document and the properties are unchanged', [snapshot(r.body) === docBuilt, props(r) === propsBuilt], [true, true]);
  r.docProps.setProperty('LINKED_MEETINGS', JSON.stringify({ v: 1, nextKey: 2, sources: [RECORD], sessionSources: {} }));
  const u = r.update();
  check('the linked update: 36 unique TDocs (31 + 5), each table once', [u.success, r.order().length, new Set(r.order()).size, r.order().slice().sort()], [true, 36, 36, PAGE_87018.concat(PAGE_87019).sort()]);
  const prov = JSON.parse(r.docProps.getProperty('LINKED_TDOC_SOURCES')).tdocs;
  check('provenance: the five 2027 TDocs are L1 (87019)', Object.keys(prov).sort().map((k) => [k, prov[k]]), PAGE_87019.map((t) => [t, 'L1']));
  check('agenda items of the 2027 TDocs as their own list has them', PAGE_87019.map((t) => cellOf(tableOf(r, t), 'Agenda Item')), ['2.6', '2.7', '2.6', '2.4', '2.7']);
  check('cross-year: S4aI260127 "Revised to S4aI270003", S4aI270003 placed right below it',
    [cellOf(tableOf(r, 'S4aI260127'), 'Disposition'), r.order()[r.order().indexOf('S4aI260127') + 1]], ['Revised to S4aI270003', 'S4aI270003']);
  check('cross-year: 260128 -> 270002, 260130 -> 270004, 260131 -> 270001', ['S4aI260128', 'S4aI260130', 'S4aI260131'].map((t) => cellOf(tableOf(r, t), 'Disposition')),
    ['Revised to S4aI270002', 'Revised to S4aI270004', 'Revised to S4aI270001']);
  check('the snapshot of 87019 is kept (its workbook agrees with its page), none of 87018', keys(r, /^TDOC_LIST_SNAPSHOT_\d+$/), ['TDOC_LIST_SNAPSHOT_87019']);
  check('the contacts of the 2027 TDocs come from 87019\'s own workbook', PAGE_87019.map((t) => cellOf(tableOf(r, t), 'Contact') !== ''), [true, true, true, true, true]);
  const doc = snapshot(r.body);
  const pr = propsNoClock(r);
  const again = r.update();
  check('a second linked update changes nothing (document; properties but clock values)', [again.success, snapshot(r.body) === doc, propsNoClock(r) === pr], [true, true, true]);
  // The reallocations of the report: applied to the page's rows as to the workbook's.
  const g = r.exec(() => r.s.downloadAndGroupTdocs_(r.s.getReportConfig_(), null, { S4aI260133: { new: '2.7' }, S4aI260128: { new: '2.6' } }, 'read'));
  const where = (t) => Object.keys(g).filter((item) => g[item].tdocs.some((td) => String(td.row[td.tdocCol]) === t));
  check('reallocations: S4aI260133 4.5 -> 2.7, S4aI260128 2.7 -> 2.6; S4aI270002 stays at 2.7 (its own list)', [where('S4aI260133'), where('S4aI260128'), where('S4aI270002')], [['2.7'], ['2.6'], ['2.7']]);
  // A linked page that is wrong (87018's page for 87019) is not 87019's page. 87019's export agreed with its page the
  // last time (not known foreign, D2): it is used, with the linked identity (anchor S4aI270001), and said to be
  // MEMBERSHIP NOT VERIFIED -- never as verified, and not as METADATA INCOMPLETE. The 36 TDocs stay as they are.
  const docNow = snapshot(r.body);
  r.portal.pages['87019'] = PAGE['87018'];
  const bad = r.update();
  const badText = (bad.tdocListSources || []).join('\n');
  check('a wrong linked page: not 87019\'s page; its export (agreed before) is used unverified, said so; the document unchanged',
    [bad.success, /^MEMBERSHIP NOT VERIFIED -- the TDocs of meeting 87019 \(L1\) were taken from the Excel export alone: .*the page shows meeting 87018, not 87019/.test(badText),
      /^MEMBERSHIP NOT VERIFIED/.test(notice(bad)) && describe(bad) === '', snapshot(r.body) === docNow, r.order().length],
    [true, true, true, true, 36]);
  check('... Report Status Summary: the heading TDOC LIST MEMBERSHIP NOT VERIFIED, apart from METADATA INCOMPLETE',
    (() => { const l = r.exec(() => r.s.tdocListSourceStatusLines_(null)).join('\n'); return [/⚠️ TDOC LIST MEMBERSHIP NOT VERIFIED/.test(l), /⚠️ TDOC LIST METADATA INCOMPLETE/.test(l), l.indexOf('MEMBERSHIP NOT VERIFIED') < l.indexOf('METADATA INCOMPLETE')]; })(), [true, true, true]);
  r.portal.pages['87019'] = PAGE['87019'];
}

// ---------------------------------------------------------------- D
console.log('D. 86178: the page, not the earlier calls\' workbook');
{
  const r = report({ props: { MEETING_ID: '86178', TDOC_LIST_URL: LIST_URL('86178'), AGENDA_TDOC: 'S4aP260098', REPORT_SUFFIX: '6G' }, agenda: SIXG_AGENDA, pages: { 86178: PAGE['86178'] }, books: { 86178: BOOK['86178'] } });
  const g = r.exec(() => r.s.downloadAndGroupTdocs_(r.s.getReportConfig_(), null, {}, 'read'));
  const n = numbersOf(g);
  check('the workbook served is the earlier calls\' (S4aP260008 ... 043): disjoint from the page', BOOK['86178'].rows.map((x) => x[0]).filter((t) => PAGE['86178'].indexOf('>' + t + '<') !== -1), []);
  check('the TDocs read: those of the page (agenda TDoc S4aP260098 checked), none of S4aP260008 ... 043',
    [r.logs.some((l) => /identity: the list of this meeting \(agenda\)/.test(l)), n.some((t) => t >= 'S4aP260008' && t <= 'S4aP260043'), n.every((t) => PAGE['86178'].indexOf('>' + t + '<') !== -1)], [true, false, true]);
}

// ---------------------------------------------------------------- E
console.log('E. Sources that are wrong, behind, incomplete, unavailable');
{
  const base = (pages, books, extra) => report({ props: Object.assign({ MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172'), TDOC_LIST_ANCHOR: ANCHOR('86172', 'S4aI260080') }, extra || {}), agenda: CONTROL_AGENDA, pages: { 86172: pages }, books: { 86172: books } });
  const read = (r) => { try { return { groups: r.exec(() => r.s.downloadAndGroupTdocs_(r.s.getReportConfig_(), null, {}, 'read')), error: '' }; } catch (e) { return { groups: null, error: e.message }; } };
  const all = BOOK['86172'].rows.map((x) => x[0]).sort();
  const runOf = (r) => r.exec(() => r.s.TDOC_LIST_SOURCE_RUN_.call[r.s.TDOC_LIST_SOURCE_RUN_.call.length - 1]);
  [['the page answers HTTP 500', 500], ['the page cannot be fetched', 'throw'], ['the page asks for a login', '<html><form action="Login.aspx">Sign in</form></html>'],
    ['the page is paged (displaying 1 to 20 of 47; synthetic edit)', PAGE['86172'].replace(/47 contributions found, displaying 1 to 47/, '47 contributions found, displaying 1 to 20')],
    ['the page lists a TDoc twice (synthetic edit)', PAGE['86172'].replace(/(<tr class="rgRow"[\s\S]*?<\/tr>)/, '$1$1').replace(/47 contributions found, displaying 1 to 47/, '48 contributions found, displaying 1 to 48')]].forEach(([what, page]) => {
    const r = base(page, BOOK['86172']);
    const x = read(r);
    check(what + ': the workbook alone, as T-2026.10.39 (unverified, said in the log)', [x.error, numbersOf(x.groups || {}), runOf(r).verdict, r.logs.some((l) => /could not be used .*the Excel export is used, checked by its identity only/.test(l))], ['', all, 'unverified', true]);
  });
  {
    const r = base(500, BOOK['87018'], { MEETING_ID: '87018', TDOC_LIST_URL: LIST_URL('87018'), TDOC_LIST_ANCHOR: ANCHOR('87018', 'S4aI260127') });
    r.portal.pages = { 87018: 500 }; r.portal.books = { 87018: BOOK['87018'] };
    const x = read(r);
    check('no page and a wrong workbook: refused by the identity guard, as T-2026.10.39 (fail closed)', /no row for S4aI260127/.test(x.error), true);
  }
  {
    const r = base(PAGE['86172'], 500);
    const x = read(r);
    check('the workbook cannot be downloaded: the page\'s 47 TDocs', [x.error, numbersOf(x.groups || {}), runOf(r).verdict, /could not be read/.test(runOf(r).excel)], ['', all, 'unavailable', true]);
  }
  {
    const r = base(500, 500);
    const x = read(r);
    check('neither: the download error, as before (unchanged text); the page\'s problem in the log', [x.error, r.logs.some((l) => /neither the Excel export \(Could not download TDOC list: HTTP 500\) nor the TDoc list page \(HTTP 500\)/.test(l))], ['Could not download TDOC list: HTTP 500', true]);
    const u = r.update();
    check('... an update is not made, nothing changed', [u.success, u.notUpdated], [false, true]);
  }
  {
    const behind = bookWith(BOOK['86172'], bookRows(BOOK['86172']).slice(0, 44));
    const r = base(PAGE['86172'], behind);
    const x = read(r);
    const run = runOf(r);
    check('a workbook behind the page (its last 3 rows taken out; synthetic): the page\'s 47, the workbook\'s metadata for its 44',
      [numbersOf(x.groups), run.verdict, run.unknown.contact.length, run.unknown.upload.length], [all, 'partial', 3, 3]);
  }
  {
    const twice = bookWith(BOOK['86172'], bookRows(BOOK['86172']).concat(bookRows(BOOK['86172']).slice(0, 1)));
    const r = base(PAGE['86172'], twice);
    const x = read(r);
    check('a workbook listing a TDoc twice (synthetic): the page\'s rows, each TDoc once', [numbersOf(x.groups), runOf(r).verdict], [all, 'partial']);
  }
  {
    const more = bookWith(BOOK['86172'], bookRows(BOOK['86172']).concat(bookRows(BOOK['87018'])));
    const r = base(PAGE['86172'], more);
    const x = read(r);
    check('a workbook with this meeting\'s TDocs AND another\'s (synthetic): foreign, nothing of it used', [numbersOf(x.groups), runOf(r).verdict, runOf(r).foreign], [all, 'foreign', PAGE_87019]);
  }
  {
    // A page behind the workbook (its first row taken out; synthetic): the workbook has a TDoc the page lacks.
    const page = PAGE['86172'].replace(/<tr class="rgRow"[\s\S]*?<\/tr>/, '').replace(/47 contributions found, displaying 1 to 47/, '46 contributions found, displaying 1 to 46');
    const r = base(PAGE['86172'], BOOK['86172']);
    r.build(); r.update();
    const tables = r.order().length;
    r.portal.pages['86172'] = page;
    const u = r.update();
    check('a page behind the workbook (synthetic): the workbook is not used, no table is removed', [u.success, r.order().length, /NOT used: 1 of its 47/.test((u.tdocListSources || [''])[0])], [true, tables, true]);
  }
}

// ---------------------------------------------------------------- F
console.log('F. The snapshot');
{
  const r = report({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172') }, agenda: CONTROL_AGENDA, pages: { 86172: PAGE['86172'] }, books: { 86172: BOOK['86172'] } });
  r.build(); r.update();
  const kept = r.exec(() => r.s.readTdocListSnapshot_(r.s.getReportStateStore_(null), '86172'));
  // The workbook turns wrong (87019's is served for 86172): the page's rows, with the kept metadata.
  r.portal.books['86172'] = BOOK['87018'];
  const g = r.exec(() => r.s.downloadAndGroupTdocs_(r.s.getReportConfig_(), null, {}, 'read'));
  const run = r.exec(() => r.s.TDOC_LIST_SOURCE_RUN_.call[0]);
  const td = [].concat(...Object.keys(g).map((k) => g[k].tdocs)).filter((x) => String(x.row[x.tdocCol]) === 'S4aI260080')[0];
  check('a wrong workbook later: contacts and times come from the snapshot (47), none unknown', [run.verdict, run.fromSnapshot, run.unknown.contact.length, run.unknown.upload.length], ['foreign', 47, 0, 0]);
  check('... S4aI260080: its contact as kept', String(td.row[td.contactCol]) === kept.tdocs.S4aI260080.c, true);
  const before = props(r);
  r.exec(() => r.s.downloadAndGroupTdocs_(r.s.getReportConfig_(), null, {}, 'read'));
  check('a read writes nothing', props(r) === before, true);
  const s = r.s;
  const merged = s.mergeTdocListSnapshot_({ tdocs: { A: { c: 'x', u: 'T2026-01-01T10:00:00', at: 'a' }, B: { c: 'y', at: 'a' } } }, { A: { c: '', u: '-', r: 'T2026-01-01T09:00:00' } }, '1', 'b');
  check('merge: a value is never replaced by none, a TDoc never removed', merged.tdocs, { A: { c: 'x', u: 'T2026-01-01T10:00:00', at: 'b', r: 'T2026-01-01T09:00:00' }, B: { c: 'y', at: 'a' } });
  const store = { p: {}, getProperty(k) { return Object.prototype.hasOwnProperty.call(this.p, k) ? this.p[k] : null; }, setProperty(k, v) { this.p[k] = String(v); }, deleteProperty(k) { delete this.p[k]; } };
  const big = { v: 1, meetingId: '9', at: 'now', tdocs: {} };
  for (let i = 0; i < 400; i++) big.tdocs['S4aI26' + String(1000 + i)] = { c: 'Contact name ' + i, u: 'T2026-10-01T10:00:00', r: 'T2026-10-01T09:00:00', at: 'now' };
  check('pieces: a snapshot of 400 TDocs is written in pieces and read back the same', [s.writeTdocListSnapshot_(store, big), Object.keys(store.p).length > 2, JSON.stringify(s.readTdocListSnapshot_(store, '9')) === JSON.stringify(big)], [true, true, true]);
  const small = { v: 1, meetingId: '9', at: 'later', tdocs: { S4aI261000: { c: 'x', at: 'later' } } };
  s.writeTdocListSnapshot_(store, small);
  check('... a smaller one later removes the pieces it no longer needs', [Object.keys(store.p).sort(), s.readTdocListSnapshot_(store, '9').at], [['TDOC_LIST_SNAPSHOT_9', 'TDOC_LIST_SNAPSHOT_9_b1'], 'later']);
  const huge = { v: 1, meetingId: '9', at: 'x', tdocs: {} };
  for (let i = 0; i < 2000; i++) huge.tdocs['S4aI26' + String(10000 + i).slice(1)] = { c: 'A rather long contact name ' + i, u: 'T2026-10-01T10:00:00', r: 'T2026-10-01T09:00:00', wi: 'WI_' + i, at: 'x' };
  check('too large: not written, the earlier one stays', [s.writeTdocListSnapshot_(store, huge), s.readTdocListSnapshot_(store, '9').at], [false, 'later']);
  store.p.TDOC_LIST_SNAPSHOT_9_b1 = store.p.TDOC_LIST_SNAPSHOT_9_b1.slice(0, 10);
  check('a damaged snapshot is not used (empty)', Object.keys(s.readTdocListSnapshot_(store, '9').tdocs), []);
  // A refused run writes neither the snapshot nor the status.
  const x = report({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172'), TDOC_LIST_ANCHOR: ANCHOR('86172', 'S4aI269999') }, agenda: CONTROL_AGENDA, pages: { 86172: PAGE['86172'] }, books: { 86172: BOOK['86172'] } });
  const p0 = props(x);
  const refused = x.update();
  check('a refused update (anchor not in the list) writes no snapshot and no status', [refused.success, props(x) === p0], [false, true]);
}

// ---------------------------------------------------------------- G
console.log('G. Sessions');
{
  const session = (id, date, start, end) => ({ id: id, label: '', date: date, start: start || '', end: end || '' });
  const SESSIONS = JSON.stringify({ v: 1, nextId: 4, sessions: [session('s1', '2026-10-01', '15:30', '18:30'), session('s2', '2026-10-15'), session('s3', '2026-11-12')] });
  const mk = (pages, books) => report({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172'), ADHOC_SESSIONS: SESSIONS }, agenda: CONTROL_AGENDA, pages: { 86172: pages }, books: { 86172: books } });
  const r = mk(PAGE['86172'], BOOK['86172']);
  r.build(); r.update();
  const reg = registration(r);
  check('the registration table has the Session column, filled from the real upload times', [reg[0][4], reg.slice(1).filter((row) => row[4]).length > 30], ['Session', true]);
  // No snapshot (taken away) and a wrong workbook: every upload time unknown -- the cells are kept.
  keys(r, /^TDOC_LIST_SNAPSHOT_/).forEach((k) => r.docProps.deleteProperty(k));
  r.portal.books['86172'] = BOOK['87018'];
  const u = r.update();
  check('unknown upload times: the update succeeds, every Session cell is kept', [u.success, JSON.stringify(registration(r)) === JSON.stringify(reg)], [true, true]);
  check('... and it is said: upload times not available', /Not available: 47 upload time\(s\)/.test((u.tdocListSources || [''])[0]), true);
  const resolver = { rule: 'upload', overrides: { S4aI260080: { mode: 'set', sessions: ['s2'] } } };
  const td = (n, uploaded) => ({ row: [n], tdocCol: 0, uploaded: uploaded });
  check('pure: unknown -> kept; known -> not; a manual "set" decides', [r.s.tdocSessionEvidenceUnknown_(td('S4aI260081', r.s.unknownTdocListTime_()), resolver),
    r.s.tdocSessionEvidenceUnknown_(td('S4aI260081', { at: '2026-10-01T10:00:00', dateOnly: null, unreadable: false }), resolver),
    r.s.tdocSessionEvidenceUnknown_(td('S4aI260080', r.s.unknownTdocListTime_()), resolver)], [true, false, false]);
  check('an unknown time assigns no session (no guess)', r.s.assignAdhocSession_(r.s.unknownTdocListTime_(), [session('s1', '2026-10-01')]).sessionId, null);
}

// ---------------------------------------------------------------- H
console.log('H. Close Report, main meetings, the mode');
{
  const r = report({ props: { TDOC_LIST_ANCHOR: ANCHOR('87018', 'S4aI260127') }, pages: { 87018: PAGE['87018'] }, books: { 87018: BOOK['87018'] } });
  r.build();
  const scope = r.exec(() => r.s.readMeetingTdocScope_());
  check('Close Report: the 31 TDocs of the page, the source named as Close Report names the page', [scope.ok, scope.allTdocs.length, scope.source, r.logs.some((l) => /^External TDoc verification source: Portal HTML fallback \(TdocList\.aspx; the Excel export was not used for 87018\)$/.test(l))], [true, 31, 'Portal HTML fallback', true]);
  const main = report({ props: { MEETING_TYPE: 'main', MEETING_ID: '87018' }, pages: { 87018: PAGE['87018'] }, books: { 87018: BOOK['87018'] } });
  check('a main-meeting report: the workbook alone (excel mode), no page read', [main.exec(() => main.s.tdocListSourceMode_(null)), (() => { try { main.exec(() => main.s.downloadAndGroupTdocs_(main.s.getReportConfig_(), null, {}, 'read')); } catch (e) { /* refused or not */ } return main.portal.reads.filter((x) => /^page/.test(x)); })()], ['excel', []]);
  main.docProps.setProperty('TDOC_LIST_SOURCE_MODE', 'verified');
  check('TDOC_LIST_SOURCE_MODE=verified turns it on for a main meeting; any other value is the default', [main.exec(() => main.s.tdocListSourceMode_(null)), (() => { main.docProps.setProperty('TDOC_LIST_SOURCE_MODE', 'maybe'); return main.exec(() => main.s.tdocListSourceMode_(null)); })()], ['verified', 'excel']);
  const d = r.exec(() => r.s.diagnoseTdocListSources());
  check('diagnoseTdocListSources(): page 31, workbook foreign, writes nothing', [/primary 87018: page 31 TDocs; Excel export foreign \(5 TDocs; not on the page: 5 S4aI270001/.test(d)], [true]);
}

// ---------------------------------------------------------------- I
console.log('I. Pure rules');
{
  const s = report({}).s;
  const parsed = { rows: [{ tdoc: 'S4aI260127', agendaItem: '2.6' }, { tdoc: 'S4aI260128', agendaItem: '2.6' }] };
  const data = (list) => [['TDoc', 'Agenda item']].concat(list.map((t) => [t, '2.6']));
  check('compare: exact / partial (behind) / partial (twice) / foreign / unusable', [
    s.compareTdocListToPage_(data(['S4aI260127', 'S4aI260128']), parsed).verdict, s.compareTdocListToPage_(data(['S4aI260127']), parsed).verdict,
    s.compareTdocListToPage_(data(['S4aI260127', 'S4aI260128', 'S4aI260128']), parsed).verdict, s.compareTdocListToPage_(data(['S4aI260127', 'S4aI270001']), parsed).verdict,
    s.compareTdocListToPage_(data([]), parsed).verdict, s.compareTdocListToPage_([['Title']], parsed).verdict], ['exact', 'partial', 'partial', 'foreign', 'unusable', 'unusable']);
  check('times: kept and read back; unreadable and ambiguous are not kept', [s.encodeTdocListTime_({ at: '2026-12-17T15:02:02' }), s.encodeTdocListTime_({ dateOnly: '2026-12-17' }), s.encodeTdocListTime_({ at: null, dateOnly: null, unreadable: false }),
    s.encodeTdocListTime_({ unreadable: true }), s.encodeTdocListTime_({ ambiguous: true, unreadable: true }), s.decodeTdocListTime_('T2026-12-17T15:02:02').at, s.decodeTdocListTime_('D2026-12-17').dateOnly, s.decodeTdocListTime_('x')],
    ['T2026-12-17T15:02:02', 'D2026-12-17', '-', '', '', '2026-12-17T15:02:02', '2026-12-17', null]);
  const rows = s.tdocListPageRowsWithMetadata_({ rows: [{ tdoc: 'S4aI260127', uploaded: true, url: 'u', title: 't', source: 's', type: 'CR', forAction: 'x', agendaItem: '2.6', agendaTopic: '', status: 'available', revisionOf: '', revisedTo: '' },
    { tdoc: 'S4aI260129', uploaded: false, url: '', title: 't', source: 's', type: 'CR', forAction: 'x', agendaItem: '2.7', agendaTopic: '', status: 'reserved', revisionOf: '', revisedTo: '' }] },
    null, { S4aI260129: { u: 'T2026-12-01T10:00:00', c: 'kept' } });
  check('page rows: an uploaded TDoc without a time is unknown; one the page shows not uploaded is not uploaded, whatever was kept',
    [rows.uploadTimes[1].unknown, rows.uploadTimes[2].at, rows.uploadTimes[2].unreadable, rows.data[2][rows.data[0].indexOf('Contact')], rows.unknown.upload], [true, null, false, 'kept', ['S4aI260127']]);
}

// ---------------------------------------------------------------- K
console.log('K. After the independent review');
{
  const { sandbox: s } = loadCode();
  const parsed = s.parsePortalTdocListPage_(PAGE['86172']);
  const first = parsed.rows[0].tdoc;
  const header = ['TDoc', 'Title', 'Agenda item'];
  // The page's own fields: an exact workbook agrees with the page field by field too (else it is a 'conflict', section L).
  const pageRows = parsed.rows.map((x) => [x.tdoc, x.title, x.agendaItem]);
  // 1. A TDoc cell that is not one TDoc number is not on the page: the workbook is not 'exact'.
  const odd = s.compareTdocListToPage_([header].concat(pageRows, [[first + 'r1', 't', '1'], ['S4-261234x', 't', '1'], ['', '', '']]), parsed);
  check('a cell that is not one TDoc number makes the workbook foreign (never exact); an empty one is ignored', [odd.verdict, odd.foreign], ['foreign', [first + 'r1', 'S4-261234x']]);
  check('... the same TDocs, each once, are exact', s.compareTdocListToPage_([header].concat(pageRows), parsed).verdict, 'exact');

  // 2. A failed update keeps nothing; the update after it does.
  const r = report({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172') }, agenda: CONTROL_AGENDA, pages: { 86172: PAGE['86172'] }, books: { 86172: BOOK['86172'] } });
  r.build();
  keys(r, /^TDOC_LIST_(SNAPSHOT|SOURCE)/).forEach((k) => r.docProps.deleteProperty(k));
  r.portal.books['86172'] = BOOK['87018'];
  const guard = r.s.minutesGuardAfterSave_;
  r.s.minutesGuardAfterSave_ = () => { throw new Error('a later stage failed'); };
  const failed = r.update();
  check('an update that fails after its download: no snapshot, no status', [failed.success, keys(r, /^TDOC_LIST_(SNAPSHOT|SOURCE)/)], [false, []]);
  r.s.minutesGuardAfterSave_ = guard;
  const ok = r.update();
  check('... the next update that succeeds keeps its status', [ok.success, keys(r, /^TDOC_LIST_SOURCE_STATUS$/)], [true, ['TDOC_LIST_SOURCE_STATUS']]);

  // 3. CENTRAL's store: nothing kept, for a background run and for an adopted report.
  const shared = (context, registered) => {
    const t = report({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172') }, agenda: CONTROL_AGENDA, pages: { 86172: PAGE['86172'] }, books: { 86172: BOOK['86172'] } });
    t.s.getRegisteredReportDocument_ = () => (registered ? { documentId: 'd' } : null);
    let written = 0;
    const store = { getProperty: () => null, setProperty: () => { written++; }, deleteProperty: () => { written++; } };
    t.s.getReportStateStore_ = () => store;
    t.exec(() => { t.s.beginTdocListSourceRun_(); t.s.recordTdocListRead_({ meetingId: '86172', key: '', membership: 'page', verdict: 'foreign', excel: 'x', page: 'ok', tdocs: 1, foreign: [], unknown: { upload: [], reservation: [], contact: [] } });
      t.s.stageTdocListSnapshot_('86172', { [first]: { c: 'x' } }); t.s.commitTdocListSources_(context); });
    return written;
  };
  check('CENTRAL: a background run and an adopted report write nothing; a report of its own does', [shared({ mode: 'addon-background', documentId: 'd' }, true), shared({ mode: 'addon-interactive', documentId: 'd' }, true), shared({ mode: 'addon-interactive', documentId: 'd' }, false) > 0], [0, 0, true]);

  // 4. One execution, several documents: what one read is not said for the next.
  const w = r.exec(() => {
    r.s.beginTdocListSourceRun_();
    r.s.recordTdocListRead_({ meetingId: '87018', key: '', membership: 'page', verdict: 'foreign', excel: 'x', page: 'ok', tdocs: 31, foreign: [], unknown: { upload: [], reservation: [], contact: [] } });
    const one = r.s.tdocListSourceRunWarnings_().length;
    r.s.beginTdocListSourceRun_();
    r.s.beginTdocListCall_();
    return [one, r.s.tdocListSourceRunWarnings_().length, r.s.tdocListRunSourceLabel_('Excel')];
  });
  check('a new run, and a new read, start empty (no warning, no page label carried over)', w, [1, 0, 'Excel']);
  const excel = report({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172'), TDOC_LIST_SOURCE_MODE: 'excel', TDOC_LIST_SOURCE_STATUS: '{"v":1,"at":"2026-12-20T00:00:00Z","reads":[{"meetingId":"1","tdocs":1,"excel":"x"}]}' }, agenda: CONTROL_AGENDA, pages: { 86172: PAGE['86172'] }, books: { 86172: BOOK['86172'] } });
  excel.portal.reads.length = 0;
  excel.docProps.deleteProperty('TDOC_LIST_SOURCE_STATUS');
  excel.build();
  excel.docProps.setProperty('TDOC_LIST_SOURCE_STATUS', '{"v":1,"at":"2026-12-20T00:00:00Z","reads":[{"meetingId":"1","tdocs":1,"excel":"x"}]}');
  excel.portal.reads.length = 0;
  excel.update();
  check('the excel mode: an update removes a status left from the verified mode; no page read', [keys(excel, /^TDOC_LIST_SOURCE_STATUS$/), excel.portal.reads.filter((x) => /^page/.test(x))], [[], []]);

  // 6. A workbook that agrees and says "not reserved" is believed; nothing is known only without any source.
  const rows = s.tdocListPageRowsWithMetadata_(parsed, { [first]: { c: 'x', u: 'T2026-10-01T10:00:00', r: '-' } }, {});
  check('"not reserved" from an agreeing workbook: not reserved, not unknown', [rows.unknown.reservation.indexOf(first), !!rows.reservationTimes[1].unknown, rows.reservationTimes[1].at], [-1, false, null]);
  check('... without any source: unknown', [rows.unknown.reservation.indexOf(parsed.rows[1].tdoc) !== -1, !!rows.reservationTimes[2].unknown], [true, true]);
  // 10. A time beats a date, fresh or kept; a date does not replace a time in the snapshot.
  const prec = s.tdocListPageRowsWithMetadata_(parsed, { [first]: { u: 'D2026-10-01' } }, { [first]: { u: 'T2026-10-01T10:00:00' } });
  check('a kept time beats a fresh date (the first TDoc of the page is uploaded)', [parsed.rows[0].uploaded, prec.uploadTimes[1].at], [true, '2026-10-01T10:00:00']);
  const stale = s.tdocListPageRowsWithMetadata_(parsed, null, { [first]: { r: '-' } });
  check('a kept "not reserved" with no agreeing workbook: unknown (it may be stale)', [stale.unknown.reservation.indexOf(first) !== -1, !!stale.reservationTimes[1].unknown], [true, true]);
  check('merge: a date does not replace a time', s.mergeTdocListSnapshot_({ tdocs: { A: { u: 'T2026-01-01T10:00:00' } } }, { A: { u: 'D2026-01-01' } }, '1', 'b').tdocs.A.u, 'T2026-01-01T10:00:00');

  // 7. The workbook agrees but its metadata cannot be read: it is still used, as before; no snapshot.
  const m = report({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172') }, agenda: CONTROL_AGENDA, pages: { 86172: PAGE['86172'] }, books: { 86172: BOOK['86172'] } });
  m.build();
  m.s.tdocListWorkbookMetadata_ = () => { throw new Error('time zone'); };
  const mg = m.exec(() => m.s.downloadAndGroupTdocs_(m.s.getReportConfig_(), null, {}, 'read'));
  check('agreeing workbook, metadata unreadable: the workbook is used (exact), every TDoc', [m.exec(() => m.s.TDOC_LIST_SOURCE_RUN_.call[0].verdict), numbersOf(mg)], ['exact', BOOK['86172'].rows.map((x) => x[0]).sort()]);

  // 8. A snapshot write that stops half-way leaves the earlier snapshot whole.
  const st = { p: {}, getProperty(k) { return Object.prototype.hasOwnProperty.call(this.p, k) ? this.p[k] : null; }, setProperty(k, v) { this.p[k] = String(v); }, deleteProperty(k) { delete this.p[k]; } };
  const one = { v: 1, meetingId: '9', at: 'one', tdocs: {} };
  for (let i = 0; i < 300; i++) one.tdocs['S4aI26' + String(1000 + i)] = { c: 'Contact ' + i, u: 'T2026-10-01T10:00:00', at: 'one' };
  s.writeTdocListSnapshot_(st, one);
  const two = JSON.parse(JSON.stringify(one)); two.at = 'two'; two.tdocs.S4aI261000.c = 'changed';
  let calls = 0;
  const set = st.setProperty;
  st.setProperty = function (k, v) { if (++calls === 2) throw new Error('quota'); return set.call(this, k, v); };
  let threw = false;
  try { s.writeTdocListSnapshot_(st, two); } catch (e) { threw = true; }
  st.setProperty = set;
  check('a write that stops half-way: the earlier snapshot is read back whole', [threw, s.readTdocListSnapshot_(st, '9').at, Object.keys(s.readTdocListSnapshot_(st, '9').tdocs).length], [true, 'one', 300]);

  // 9. A long status is kept as JSON that can be read: the reads that fit, and how many more.
  const many = Array.from({ length: 200 }, (x, i) => ({ meetingId: String(90000 + i), key: 'k' + i, verdict: 'foreign', excel: 'was NOT used: 5 of its 5 TDocs are not on the meeting\'s page (S4aI270001, S4aI270002, ...)', page: 'ok', tdocs: 31, foreign: [], unknownUpload: 31, unknownReservation: 31, unknownContact: 31, fromSnapshot: 0, snapshotAt: '' }));
  const text = s.tdocListSourceStatusText_(many, '2026-12-20T00:00:00Z');
  const back = JSON.parse(text);
  check('a long status: at most 8,500 characters, readable, the rest counted', [text.length <= 8500, back.reads.length > 0, back.reads.length + back.more], [true, true, 200]);
}

// ---------------------------------------------------------------- L
console.log('L. Owner decisions D1-D6 and the additional validation');
{
  const control86172 = (books) => {
    const x = report({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172') }, agenda: CONTROL_AGENDA, pages: { 86172: PAGE['86172'] }, books: { 86172: books || BOOK['86172'] } });
    x.build();
    return x;
  };
  const col = (name) => BOOK['86172'].header.indexOf(name);
  const statusOf = (r) => r.exec(() => r.s.tdocListSourceStatusLines_(null)).join('\n');
  const historyOf = (r, m) => (JSON.parse(r.docProps.getProperty('TDOC_LIST_EXPORT_HISTORY') || '{"meetings":{}}').meetings[m] || null);

  // 1. The same TDoc identifiers, fields that differ (synthetic: the real 86172 workbook with five fields changed).
  //    Field-level precedence: the page decides Title, Source, Type, For, Agenda item, TDoc Status, Is revision of,
  //    Revised to and Uploaded; the workbook supplies only what the page does not have (Contact, Release, Related
  //    WIs, the times).
  const exact = control86172(); exact.update();
  const changed = BOOK['86172'].rows.map((row) => row.slice());
  const at = (t) => changed.findIndex((row) => row[0] === t);
  changed[at('S4aI260080')][col('TDoc Status')] = 'agreed';
  changed[at('S4aI260080')][col('Title')] = 'Another title';
  changed[at('S4aI260080')][col('Agenda item')] = '2.6';
  changed[at('S4aI260080')][col('Revised to')] = 'S4aI260092';
  changed[at('S4aI260091')][col('Is revision of')] = '';
  const conflictBook = { header: BOOK['86172'].header, rows: changed, tdocLinks: BOOK['86172'].tdocLinks };
  const parsed86172 = exact.s.parsePortalTdocListPage_(PAGE['86172']);
  const cmp = exact.s.compareTdocListToPage_([conflictBook.header].concat(conflictBook.rows), parsed86172);
  check('same TDocs, different status/title/agenda item/revisions: the verdict is conflict, field by field',
    [cmp.verdict, cmp.conflicts.map((c) => c.tdoc + ' ' + c.field).sort()],
    ['conflict', ['S4aI260080 Agenda item', 'S4aI260080 Revised to', 'S4aI260080 TDoc Status', 'S4aI260080 Title', 'S4aI260091 Is revision of']]);
  const cf = control86172(conflictBook);
  const ucf = cf.update();
  // The tables are those of the agreeing workbook, cell for cell (only the order within an agenda item is the page's,
  // and the spaces of titles and sources as the page shows them; the page's '-' for no For is empty, as in the workbook).
  const tablesOf = (r) => r.order().slice().sort().map((t) => JSON.stringify(Array.from({ length: tableOf(r, t).getNumRows() }, (x, i) => [tableOf(r, t).getRow(i).getCell(0).getText(), tableOf(r, t).getRow(i).getCell(1).getText().replace(/\s+/g, ' ').trim()])));
  check('... every TDoc table is that of the agreeing workbook: the page decides every field it has',
    [ucf.success, cf.order().length, tablesOf(cf).filter((x, i) => x !== tablesOf(exact)[i]).length], [true, 47, 0]);
  check('... S4aI260080 stays at 2.5, "Revised to S4aI260091"; S4aI260091 below it',
    [cellOf(tableOf(cf, 'S4aI260080'), 'Agenda Item'), /S4aI260091/.test(cellOf(tableOf(cf, 'S4aI260080'), 'Disposition') + cellOf(tableOf(cf, 'S4aI260080'), 'Revisions')), cf.order()[cf.order().indexOf('S4aI260080') + 1]],
    ['2.5', true, 'S4aI260091']);
  check('... the contacts are the workbook\'s (it lists the meeting\'s TDocs); the snapshot is kept; the history says conflict, agreed',
    [cellOf(tableOf(cf, 'S4aI260080'), 'Contact'), keys(cf, /^TDOC_LIST_SNAPSHOT_\d+$/), historyOf(cf, '86172').verdict, !!historyOf(cf, '86172').agreedAt, historyOf(cf, '86172').foreignSince],
    [cellOf(tableOf(exact, 'S4aI260080'), 'Contact'), ['TDOC_LIST_SNAPSHOT_86172'], 'conflict', true, '']);
  check('... said as information, neither MEMBERSHIP NOT VERIFIED nor METADATA INCOMPLETE; 5 field(s) logged',
    [/ℹ TDOC LIST SOURCE/.test(statusOf(cf)), /NOT VERIFIED|METADATA INCOMPLETE/.test(statusOf(cf) + (ucf.tdocListSources || []).join('')), cf.logs.filter((l) => /S4aI2600(80|91)/.test(l) && /page/i.test(l) && /Excel|workbook/i.test(l)).length > 0],
    [true, false, true]);
  const docCf = snapshot(cf.body); const propsCf = propsNoClock(cf);
  check('... repeated updates change nothing', [cf.update().success, cf.update().success, snapshot(cf.body) === docCf, propsNoClock(cf) === propsCf], [true, true, true, true]);

  // 2. The page belongs to the requested meeting.
  const pr = report({ pages: {} });
  const readPage = (html) => { pr.portal.pages['87018'] = html; return pr.exec(() => pr.s.readTdocListPage_('87018')); };
  const p1 = readPage(PAGE['87018']);
  const p2 = readPage(PAGE['87019']);
  const p3 = readPage(PAGE['87018'].replace(/(<form[^>]*\saction=")[^"]*"/i, '$1./Other.aspx"'));
  const p4 = readPage(PAGE['87018'].replace('</form>', '<a href="./TdocList.aspx?meetingId=99999">x</a></form>'));
  check('page identity: its own page ok; 87019\'s page for 87018, a page naming no meeting, a page naming two: refused',
    [p1.ok, p1.parsed.rows.length, p2.ok, p2.error, p3.ok, p3.error, p4.ok, p4.error],
    [true, 31, false, 'the page shows meeting 87019, not 87018', false, 'the page does not name its meeting', false, 'the page is that of meeting 99999, not 87018']);

  // 3. Incomplete or paginated pages are never taken as complete.
  const pager = (html, s) => html.replace(/31 contributions found, displaying 1 to 31/, s);
  const cut = PAGE['87018'].slice(0, Math.floor(PAGE['87018'].length * 0.6));
  const variants = [['paginated (1 to 20 of 31)', pager(PAGE['87018'], '31 contributions found, displaying 1 to 20')],
    ['fewer rows than found (31 of 32)', pager(PAGE['87018'], '32 contributions found, displaying 1 to 32')],
    ['no pager', pager(PAGE['87018'], '')], ['truncated HTML', cut]];
  check('incomplete or paginated pages: none is read as a list', variants.map((v) => [v[0], readPage(v[1]).ok]), variants.map((v) => [v[0], false]));
  {
    const live87018 = () => { const x = report({ props: { TDOC_LIST_ANCHOR: ANCHOR('87018', 'S4aI260127') }, pages: { 87018: PAGE['87018'] }, books: { 87018: BOOK['87018'] } }); x.build(); x.update(); return x; };
    const x = live87018();
    const doc = snapshot(x.body); const pp = props(x);
    const out = variants.map((v) => { x.portal.pages['87018'] = v[1]; const u = x.update(); return [v[0], u.success, !!u.notUpdated, /Excel export has served another meeting's list/.test(u.error || '')]; });
    check('... an update with any of them is refused (D2: the export is known foreign), nothing changed',
      [out, snapshot(x.body) === doc, props(x) === pp], [variants.map((v) => [v[0], false, true, true]), true, true]);
  }

  // 4. D2: HTML unavailable.
  {
    // a. The export is known to have served another meeting's list: refused, whatever the outage.
    const x = report({ props: { TDOC_LIST_ANCHOR: ANCHOR('87018', 'S4aI260127') }, pages: { 87018: PAGE['87018'] }, books: { 87018: BOOK['87018'] } });
    x.build(); x.update();
    const doc = snapshot(x.body); const pp = props(x);
    const outs = [503, 'throw', 404].map((a) => { x.portal.pages['87018'] = a; const u = x.update(); return [u.success, !!u.notUpdated, /not used: its Portal TDoc list page could not be read/.test(u.error || ''), /has served another meeting's list since/.test(u.error || '')]; });
    check('D2: page down (503, no answer, 404) and the export known foreign: refused every time, nothing changed',
      [outs, snapshot(x.body) === doc, props(x) === pp], [[[false, true, true, true], [false, true, true, true], [false, true, true, true]], true, true]);
    // b. No history (a report that never compared), but the export lists exactly the TDocs another meeting of the
    //    same update has on its page: refused.
    const y = report({ props: { TDOC_LIST_ANCHOR: ANCHOR('87018', 'S4aI260127') }, pages: { 87018: PAGE['87018'], 87019: PAGE['87019'] }, books: { 87018: BOOK['87018'], 87019: BOOK['87019'] } });
    y.s.resolveMeetingById_ = (id) => (String(id) === '87019' ? { meeting: { type: 'adhoc', name: RECORD.name, startDate: '2027-02-04 15:30:00', endDate: '2027-02-04 19:30:00' }, documents: {}, sources: { ftpBase: MBS_DOCS } } : null);
    y.build();
    y.docProps.setProperty('LINKED_MEETINGS', JSON.stringify({ v: 1, nextKey: 2, sources: [RECORD], sessionSources: {} }));
    check('(the linked update first succeeds: 36 TDocs)', [y.update().success, y.order().length], [true, 36]);
    y.docProps.deleteProperty('TDOC_LIST_EXPORT_HISTORY');
    y.portal.pages['87018'] = 503;
    const docY = snapshot(y.body);
    const uy = y.update();
    check('D2: no history, the export of 87018 lists exactly the TDocs of 87019\'s page: refused, nothing changed',
      [uy.success, !!uy.notUpdated, /lists exactly the TDocs of meeting 87019/.test(uy.error || ''), snapshot(y.body) === docY, y.order().length], [false, true, true, true, 36]);
    // c. A legitimate outage: the export agreed the last time. Used, said MEMBERSHIP NOT VERIFIED, never INCOMPLETE.
    const z = control86172(); z.update();
    const docZ = snapshot(z.body);
    z.portal.pages['86172'] = 503;
    const uz = z.update();
    check('D2: page down, the export agreed the last time: used, MEMBERSHIP NOT VERIFIED (not METADATA INCOMPLETE), document unchanged',
      [uz.success, /^MEMBERSHIP NOT VERIFIED -- /.test((uz.tdocListSources || [])[0] || ''), /METADATA INCOMPLETE/.test((uz.tdocListSources || []).join('')), /^MEMBERSHIP NOT VERIFIED/.test(notice(uz)) && describe(uz) === '', snapshot(z.body) === docZ],
      [true, true, false, true, true]);
    check('... Report Status Summary: ⚠️ TDOC LIST MEMBERSHIP NOT VERIFIED; the snapshot is not rewritten from an unverified read',
      [/⚠️ TDOC LIST MEMBERSHIP NOT VERIFIED/.test(statusOf(z)), /⚠️ TDOC LIST METADATA INCOMPLETE/.test(statusOf(z)), historyOf(z, '86172').verdict], [true, false, 'exact']);
    const propsOut = props(z);
    const uz2 = z.update();
    check('... a second update during the outage: the same warning, the properties not rewritten (not even the status time)', [uz2.success, (uz2.tdocListSources || []).length, props(z) === propsOut], [true, 1, true]);
    const h = z.s.mergeTdocListExportHistory_({ v: 1, meetings: { 1: { verdict: 'exact', at: 'a', foreignSince: '', agreedAt: 'a' } } }, [{ meetingId: '1', verdict: 'exact' }, { meetingId: '2', verdict: 'foreign' }], 'b');
    check('... the history: an unchanged verdict keeps its entry (its times); a new one is added', [h.meetings[1], h.meetings[2]], [{ verdict: 'exact', at: 'a', foreignSince: '', agreedAt: 'a' }, { verdict: 'foreign', at: 'b', foreignSince: 'b', agreedAt: '' }]);
    // d. The outage ends: everything as before it; the status is removed.
    z.portal.pages['86172'] = PAGE['86172'];
    const rz = z.update();
    check('... the outage ends: nothing to say, the status removed, the document unchanged',
      [rz.success, rz.tdocListSources === undefined, describe(rz), z.docProps.getProperty('TDOC_LIST_SOURCE_STATUS'), snapshot(z.body) === docZ], [true, true, '', null, true]);
    // e. Both down: the update fails as before (no list), nothing changed.
    z.portal.pages['86172'] = 503; z.portal.books['86172'] = 503;
    const both = z.update();
    check('... both page and export down: not updated, nothing changed', [both.success, snapshot(z.body) === docZ], [false, true]);
  }

  // 5. MCC fixes the Excel export (synthetic: a workbook of 87018 made from its page, with invented contacts named as such).
  {
    const x = report({ props: { TDOC_LIST_ANCHOR: ANCHOR('87018', 'S4aI260127') }, pages: { 87018: PAGE['87018'] }, books: { 87018: BOOK['87018'] } });
    x.build(); x.update();
    // A minute typed into one table, and one contact typed by hand: neither is touched by anything below.
    const typed = tableOf(x, 'S4aI260128');
    for (let i = 0; i < typed.getNumRows(); i++) {
      const label = typed.getRow(i).getCell(0).getText().trim();
      if (label === 'Minutes') typed.getRow(i).getCell(1).setText('Typed minutes, kept.');
      if (label === 'Contact') typed.getRow(i).getCell(1).setText('Typed by hand');
    }
    const parsed = x.s.parsePortalTdocListPage_(PAGE['87018']);
    const H = BOOK['87018'].header;
    const fixedRows = parsed.rows.map((p, i) => {
      const row = H.map(() => '');
      const set = (name, v) => { row[H.indexOf(name)] = v; };
      set('TDoc', p.tdoc); set('Title', p.title); set('Source', p.source); set('Type', p.type); set('For', p.forAction);
      set('Agenda item', p.agendaItem); set('Agenda item description', p.agendaTopic); set('TDoc Status', p.status);
      set('Is revision of', p.revisionOf); set('Revised to', p.revisedTo); set('Contact', 'Synthetic Contact ' + i);
      set('Reservation date', '12/14/2026 10:00:00 AM'); set('Uploaded', p.uploaded ? '2026-12-15 10:00:00' : '');
      return { row: row, link: p.url || '' };
    });
    const fixed = bookWith(BOOK['87018'], fixedRows);
    check('(the synthetic fixed export agrees with the page)', x.s.compareTdocListToPage_([fixed.header].concat(fixed.rows), parsed).verdict, 'exact');
    check('(before: the history says foreign, the status is kept)', [!!historyOf(x, '87018').foreignSince, !!x.docProps.getProperty('TDOC_LIST_SOURCE_STATUS')], [true, true]);
    const doc = snapshot(x.body);
    x.portal.books['87018'] = fixed;
    const u = x.update();
    check('MCC fix: exact; the snapshot of 87018 kept; foreign no longer remembered; the status removed; nothing more to say',
      [u.success, historyOf(x, '87018').verdict, historyOf(x, '87018').foreignSince, keys(x, /^TDOC_LIST_SNAPSHOT_\d+$/), x.docProps.getProperty('TDOC_LIST_SOURCE_STATUS'), describe(u)],
      [true, 'exact', '', ['TDOC_LIST_SNAPSHOT_87018'], null, '']);
    check('... the document is not changed by it: no existing cell is overwritten (the typed minutes and contact kept, the empty contacts stay empty)',
      [snapshot(x.body) === doc, cellOf(tableOf(x, 'S4aI260128'), 'Minutes'), cellOf(tableOf(x, 'S4aI260128'), 'Contact'), cellOf(tableOf(x, 'S4aI260127'), 'Contact')],
      [true, 'Typed minutes, kept.', 'Typed by hand', '']);
    const propsBefore = props(x);
    const preview = x.exec(() => x.s.previewTdocMetadataBackfill());
    check('D5: the back-fill preview lists the 30 empty Contact cells with the validated contact, not the typed one; it writes nothing',
      [/^Back-fill preview \(nothing written\): 30 empty Contact cell\(s\)/.test(preview), /S4aI260157: "Synthetic Contact 0" \(meeting 87018/.test(preview), /S4aI260128:/.test(preview), snapshot(x.body) === doc, props(x) === propsBefore],
      [true, true, false, true, true]);
    // The export breaks again: remembered as foreign again; the page still decides.
    x.portal.books['87018'] = BOOK['87018'];
    const again = x.update();
    check('... the export breaks again: foreign remembered again, the update still from the page, the snapshot of 87018 kept',
      [again.success, !!historyOf(x, '87018').foreignSince, snapshot(x.body) === doc, keys(x, /^TDOC_LIST_SNAPSHOT_\d+$/)], [true, true, true, ['TDOC_LIST_SNAPSHOT_87018']]);
    check('... its metadata now comes from the snapshot (validated before): nothing is missing, so not METADATA INCOMPLETE',
      [/31 TDoc\(s\) with metadata kept from an earlier list/.test((again.tdocListSources || []).join('')), /METADATA INCOMPLETE|NOT VERIFIED/.test((again.tdocListSources || []).join(''))], [true, false]);
  }

  // 6. Snapshot isolation between linked meetings.
  {
    const x = linkedReport();
    x.build();
    x.docProps.setProperty('LINKED_MEETINGS', JSON.stringify({ v: 1, nextKey: 2, sources: [RECORD], sessionSources: {} }));
    x.update();
    const snap = (m) => x.exec(() => x.s.readTdocListSnapshot_(x.s.getReportStateStore_(null), m));
    const s19 = JSON.stringify(snap('87019'));
    check('isolation: the snapshot of 87019 has its 5 TDocs only; 87018 has none (its export was foreign)', [Object.keys(snap('87019').tdocs).sort(), Object.keys(snap('87018').tdocs)], [PAGE_87019, []]);
    // 87018's export is fixed (synthetic as above, from its page) while 87019's page is down.
    const parsed = x.s.parsePortalTdocListPage_(PAGE['87018']);
    const H = BOOK['87018'].header;
    x.portal.books['87018'] = bookWith(BOOK['87018'], parsed.rows.map((p, i) => {
      const row = H.map(() => ''); const set = (n, v) => { row[H.indexOf(n)] = v; };
      set('TDoc', p.tdoc); set('Title', p.title); set('Source', p.source); set('Type', p.type); set('For', p.forAction); set('Agenda item', p.agendaItem);
      set('Agenda item description', p.agendaTopic); set('TDoc Status', p.status); set('Is revision of', p.revisionOf); set('Revised to', p.revisedTo);
      set('Contact', 'Synthetic Contact ' + i); set('Uploaded', p.uploaded ? '2026-12-15 10:00:00' : '');
      return { row: row, link: p.url || '' };
    }));
    x.portal.pages['87019'] = 503;
    const u = x.update();
    check('... 87018 fixed, 87019\'s page down: 87018 kept with its 31 TDocs; 87019\'s snapshot untouched by either',
      [u.success, Object.keys(snap('87018').tdocs).length, Object.keys(snap('87018').tdocs).some((t) => /^S4aI27/.test(t)), JSON.stringify(snap('87019')) === s19, x.order().length],
      [true, 31, false, true, 36]);
    check('... the status says 87019 unverified, 87018 nothing', [/MEMBERSHIP NOT VERIFIED -- the TDocs of meeting 87019/.test(statusOf(x)), /meeting 87018/.test(statusOf(x))], [true, false]);
  }

  // 7. D6: the limit of all snapshots together; the TDoc list is never cut by it.
  {
    const x = report({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172'), TDOC_LIST_SNAPSHOT_99999: JSON.stringify({ v: 1, g: 'a', n: 12, length: 199000, at: 'x' }) },
      agenda: CONTROL_AGENDA, pages: { 86172: PAGE['86172'] }, books: { 86172: BOOK['86172'] } });
    const built = x.build();
    const u = x.update();
    check('D6: snapshots of other meetings near the limit: the snapshot of 86172 NOT kept, said so; all 47 TDoc tables; the contacts from the workbook',
      [built.ok, u.success, keys(x, /^TDOC_LIST_SNAPSHOT_86172/), /NOT kept/.test(statusOf(x)) || /not kept/i.test(statusOf(x)), x.order().length, cellOf(tableOf(x, 'S4aI260080'), 'Contact') !== ''],
      [true, true, [], true, 47, true]);
    check('... the document is that of an update without the limit', snapshot(x.body) === snapshot(exact.body), true);
    const y = report({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172'), BIG: 'x'.repeat(440000) }, agenda: CONTROL_AGENDA, pages: { 86172: PAGE['86172'] }, books: { 86172: BOOK['86172'] } });
    y.build(); const uy = y.update();
    check('D6: the report\'s properties near their limit: the snapshot NOT kept; the update and its 47 tables as without it',
      [uy.success, keys(y, /^TDOC_LIST_SNAPSHOT_86172/), y.order().length, snapshot(y.body) === snapshot(exact.body)], [true, [], 47, true]);
    const room = x.exec(() => x.s.tdocListSnapshotRoom_(x.s.getReportStateStore_(null), '99999', 150000));
    check('D6: a meeting\'s own earlier snapshot does not count against it', room.ok, true);
  }
}

// ---------------------------------------------------------------- M
console.log('M. After the independent review of the owner decisions');
{
  const historyOf = (r, m) => (JSON.parse(r.docProps.getProperty('TDOC_LIST_EXPORT_HISTORY') || '{"meetings":{}}').meetings[m] || null);
  // 5. The page's meeting selector (the content shown), not only its address: 87019's grid under 87018's address.
  const pr = report({ pages: {} });
  const readPage = (html) => { pr.portal.pages['87018'] = html; return pr.exec(() => pr.s.readTdocListPage_('87018')); };
  const other = PAGE['87019'].replace(/TdocList\.aspx\?meetingId=87019/g, 'TdocList.aspx?meetingId=87018').replace(/GenerateDocumentList\.aspx\?meetingId=87019/g, 'GenerateDocumentList.aspx?meetingId=87018');
  const noSelector = PAGE['87018'].replace(/"_uniqueId":"rcbMeeting"/, '"_uniqueId":"rcbOther"');
  check('page identity by content: another meeting\'s grid under this address, a page without its meeting selector: refused',
    [pr.s.tdocListPageMeetingIds_(PAGE['87018']).selector, readPage(other).error, readPage(noSelector).error],
    ['87018', 'the page shows meeting 87019, not 87018', 'the page\'s meeting selector does not name its meeting']);

  const ids = (s) => pr.s.tdocListPageMeetingIds_(s).selector;
  check('the selector is read in either order of its settings, never across two settings objects',
    [ids('{"_uniqueId":"rcbMeeting","x":1,"_value":"87018"}'), ids('{"_value":"87018","x":1,"_uniqueId":"rcbMeeting"}'), ids('{"_uniqueId":"rcbMeeting"},{"_value":"87018"}')], ['87018', '87018', '']);

  // 1. CENTRAL keeps no history and no warning: an unverified list is refused there, never taken silently.
  {
    const x = report({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172') }, agenda: CONTROL_AGENDA, pages: { 86172: PAGE['86172'] }, books: { 86172: BOOK['86172'] } });
    x.build(); x.update();
    x.portal.pages['86172'] = 503;
    x.s.getRegisteredReportDocument_ = () => ({ documentId: 'd' });
    // CENTRAL holds the adopted report's properties: here the report's own, as CENTRAL's store would give them.
    const own = x.docProps;
    const storeOf = x.s.getReportStateStore_;
    x.s.getReportStateStore_ = (context) => (context && context.mode === 'addon-background' ? own : storeOf(context));
    let error = '';
    try { x.exec(() => { x.s.beginTdocListSourceRun_(); x.s.downloadAndGroupTdocs_(x.s.getReportConfig_(), { mode: 'addon-background', documentId: 'd' }, {}, 'read'); }); } catch (e) { error = e.message + (e.tdocListIdentity ? ' [identity]' : ''); }
    check('CENTRAL (background), the page down: refused, with the reason; not taken unverified', /^The TDoc list of meeting 86172 was not used: .*kept by the CENTRAL add-on.* \[identity\]$/.test(error), true);
    let error2 = '';
    try { x.exec(() => { x.s.beginTdocListSourceRun_(); x.s.downloadAndGroupTdocs_(x.s.getReportConfig_(), null, {}, 'read'); }); } catch (e) { error2 = e.message; }
    check('... the same report in its own document: used unverified (its history has no foreign mark)', error2, '');
  }

  // 2. A foreign export of another meeting is no meeting's list: it does not make a correct export look foreign.
  {
    const x = report({ pages: {} });
    const read = { meetingId: '87018', verdict: 'foreign', pageSig: 'A', exportSig: 'B' };
    x.exec(() => { x.s.beginTdocListSourceRun_(); x.s.TDOC_LIST_SOURCE_RUN_.call.push(read); });
    const asForeign = x.exec(() => x.s.tdocListExportKnownForeign_('87019', 'B', null));
    read.verdict = 'exact';
    const asExact = x.exec(() => x.s.tdocListExportKnownForeign_('87019', 'B', null));
    const asPage = x.exec(() => x.s.tdocListExportKnownForeign_('87019', 'A', null));
    check('D2 signature: not against a foreign export of another meeting; against an agreeing export or a page', [asForeign, /^lists exactly the TDocs of meeting 87018 \(its Excel export\)$/.test(asExact), /\(its TDoc list page\)$/.test(asPage)], ['', true, true]);
  }

  // 3. An export behind the page (partial) is no agreement: the foreign mark stays.
  {
    const x = report({ pages: {} });
    const h = x.s.mergeTdocListExportHistory_({ v: 1, meetings: { 1: { verdict: 'foreign', at: 'a', foreignSince: 'a', agreedAt: '' } } }, [{ meetingId: '1', verdict: 'partial' }], 'b');
    const e = x.s.mergeTdocListExportHistory_(h, [{ meetingId: '1', verdict: 'exact' }], 'c');
    const c = x.s.mergeTdocListExportHistory_(h, [{ meetingId: '1', verdict: 'conflict' }], 'c');
    check('history: partial keeps the foreign mark; exact or conflict clears it', [h.meetings[1].foreignSince, e.meetings[1].foreignSince, c.meetings[1].foreignSince], ['a', '', '']);
  }

  // 4. A snapshot that cannot be written does not lose the history or the status.
  {
    const x = report({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172') }, agenda: CONTROL_AGENDA, pages: { 86172: PAGE['86172'] }, books: { 86172: BOOK['86172'] } });
    x.build();
    x.docProps.deleteProperty('TDOC_LIST_EXPORT_HISTORY');
    Object.keys(x.docProps._store).filter((k) => /^TDOC_LIST_SNAPSHOT_/.test(k)).forEach((k) => x.docProps.deleteProperty(k));
    const set = x.docProps.setProperty.bind(x.docProps);
    x.docProps.setProperty = (k, v) => { if (/^TDOC_LIST_SNAPSHOT_/.test(k)) throw new Error('quota'); return set(k, v); };
    const u = x.update();
    x.docProps.setProperty = set;
    const st = JSON.parse(x.docProps.getProperty('TDOC_LIST_SOURCE_STATUS') || '{}');
    check('a snapshot write that fails: the update succeeds; the history is kept; the status says the snapshot was not kept',
      [u.success, historyOf(x, '86172') && historyOf(x, '86172').verdict, st.notKept, x.order().length], [true, 'exact', ['86172'], 47]);
    // The room counts bytes and the peak of the write (old and new generations both exist).
    const store = { getProperties: () => ({ TDOC_LIST_SNAPSHOT_1: JSON.stringify({ length: 10 }), TDOC_LIST_SNAPSHOT_1_a1: 'é'.repeat(150000), OTHER: 'x'.repeat(100000) }) };
    const room = x.s.tdocListSnapshotRoom_(store, '1', 'é'.repeat(100000));
    check('D6: the properties limit in UTF-8 bytes, the earlier generation counted while the new one is written', [room.ok, /bytes while it is written/.test(room.reason)], [false, true]);
  }
}

// ---------------------------------------------------------------- N
console.log('N. Owner decisions of 2026-12-21: no build and no anchor without the page; CENTRAL failures; the Portal defect and the MCC rename');
{
  const anchorOf = (r) => { const a = r.docProps.getProperty('TDOC_LIST_ANCHOR'); return a ? JSON.parse(a).tdoc : null; };
  const statusOf = (r) => r.exec(() => r.s.tdocListSourceStatusLines_(null)).join('\n');
  const historyOf = (r, m) => (JSON.parse(r.docProps.getProperty('TDOC_LIST_EXPORT_HISTORY') || '{"meetings":{}}').meetings[m] || null);
  /** SYNTHETIC: the export the Portal should serve for a meeting, made from its real page, with invented contacts. */
  const correctExport = (s, m) => {
    const H = BOOK['87018'].header;
    return bookWith(BOOK['87018'], s.parsePortalTdocListPage_(PAGE[m]).rows.map((p, i) => {
      const row = H.map(() => ''); const set = (n, v) => { row[H.indexOf(n)] = v; };
      set('TDoc', p.tdoc); set('Title', p.title); set('Source', p.source); set('Type', p.type); set('For', p.forAction); set('Agenda item', p.agendaItem);
      set('Agenda item description', p.agendaTopic); set('TDoc Status', p.status); set('Is revision of', p.revisionOf); set('Revised to', p.revisedTo);
      set('Contact', 'Synthetic Contact ' + i); set('Reservation date', '12/14/2026 10:00:00 AM'); set('Uploaded', p.uploaded ? '2026-12-15 10:00:00' : '');
      return { row: row, link: p.url || '' };
    }));
  };

  // 1. A new report whose list cannot be verified is not built, and no anchor is recorded -- also when the export would be right.
  {
    // PARSED_AGENDA: the agenda as read again by every build, also a refused one (as before).
    const doc0 = (r) => [snapshot(r.body), JSON.stringify(JSON.parse(props(r)).filter((x) => x[0] !== 'PARSED_AGENDA'))];
    const cases = [['page down, the export is another meeting\'s', '87018', 503, BOOK['87018'], {}], ['page down, the export is right', '86172', 503, BOOK['86172'], {}],
      ['page of another meeting', '87018', PAGE['87019'], BOOK['87018'], {}], ['page paginated', '86172', PAGE['86172'].replace(/displaying 1 to 47/, 'displaying 1 to 20'), BOOK['86172'], {}],
      ['page down, TDOC_LIST_SOURCE_MODE=excel', '86172', 'throw', BOOK['86172'], { TDOC_LIST_SOURCE_MODE: 'excel' }]];
    const out = cases.map(([name, m, page, book, extra]) => {
      const r = report({ props: Object.assign({ MEETING_ID: m, TDOC_LIST_URL: LIST_URL(m) }, extra), agenda: m === '86172' ? CONTROL_AGENDA : MBS_AGENDA, pages: { [m]: page }, books: { [m]: book } });
      const before = doc0(r);
      const b = r.build();
      return [name, b.ok, b.failedPhase, /^The report was not built: which TDocs belong to meeting \d+ cannot be verified, .*The document was not changed/.test(b.error), anchorOf(r), JSON.stringify(doc0(r)) === JSON.stringify(before)];
    });
    check('a build without a verified list: refused, no anchor, document and properties unchanged (but the agenda read again)', out, cases.map((c) => [c[0], false, 'skeleton', true, null, true]));
    // An existing report: a rebuild is refused before the document is cleared; the page comes back: it is built.
    const r = report({ props: { TDOC_LIST_ANCHOR: ANCHOR('87018', 'S4aI260127') }, pages: { 87018: PAGE['87018'] }, books: { 87018: BOOK['87018'] } });
    r.build();
    const doc = snapshot(r.body);
    r.portal.pages['87018'] = 503;
    const again = r.build();
    r.portal.pages['87018'] = PAGE['87018'];
    const kept = snapshot(r.body) === doc;
    check('a rebuild while the page is down: refused, the report not cleared; built when the page is back', [again.ok, kept, r.build().ok, r.order().length], [false, true, true, 31]);
    // A new report without any anchor: the verified build records it from the page.
    const n = report({ pages: { 87018: PAGE['87018'] }, books: { 87018: BOOK['87018'] } });
    check('a verified build records an anchor of the meeting itself, not of the foreign export', [n.build().ok, PAGE_87018.indexOf(anchorOf(n)) !== -1, /^S4aI26/.test(anchorOf(n) || '')], [true, true, true]);
    // A main meeting: unchanged -- the export alone, no page read, an anchor as before.
    const main = report({ props: { MEETING_TYPE: 'main', MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172') }, pages: {}, books: { 86172: BOOK['86172'] } });
    main.exec(() => { try { main.s.downloadAndGroupTdocs_(main.s.getReportConfig_(), null, {}, 'build'); } catch (e) { main.failed = e.message; } });
    check('a main meeting: as before (the export alone, no page read, its anchor recorded)', [main.failed, main.portal.reads, !!anchorOf(main)], [undefined, ['xlsx 86172'], true]);
  }

  // 2. An update whose list is not verified records no anchor; the next verified one does.
  {
    const r = report({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172') }, agenda: CONTROL_AGENDA, pages: { 86172: PAGE['86172'] }, books: { 86172: BOOK['86172'] } });
    r.build();
    r.docProps.deleteProperty('TDOC_LIST_ANCHOR');
    r.portal.pages['86172'] = 503;
    const u = r.update();
    const during = anchorOf(r);
    r.docProps.setProperty('TDOC_LIST_SOURCE_MODE', 'excel');
    const e = r.update();
    const excel = anchorOf(r);
    r.docProps.deleteProperty('TDOC_LIST_SOURCE_MODE');
    r.portal.pages['86172'] = PAGE['86172'];
    const v = r.update();
    check('no anchor from an unverified update (nor in the excel mode); from the first verified one', [u.success, during, e.success, excel, v.success, BOOK['86172'].rows.some((x) => x[0] === anchorOf(r))], [true, null, true, null, true, true]);
  }

  // 3. Linking a meeting takes its anchor from the page only; a linked report is not rebuilt without every page.
  {
    const r = linkedReport();
    r.build();
    r.portal.pages['87019'] = 503;
    const p = r.exec(() => r.s.linkedMeetingPreview_('87019', null));
    check('linking while the page of the meeting is down: refused, no anchor taken', [p.ok, /The meeting was not linked: which TDocs belong to meeting 87019 cannot be verified/.test(p.error), p.record], [false, true, null]);
    r.docProps.setProperty('LINKED_MEETINGS', JSON.stringify({ v: 1, nextKey: 2, sources: [RECORD], sessionSources: {} }));
    const doc = snapshot(r.body);
    const b = r.build();
    check('a build while a LINKED meeting\'s page is down: refused, nothing changed', [b.ok, /which TDocs belong to meeting 87019 cannot be verified/.test(b.error), snapshot(r.body) === doc], [false, true, true]);
  }

  // 4. The current Portal defect (2026-12-21: both meetings named "MBS SWG post 138/1", 87018's export lists 87019's TDocs),
  //    then MCC's correction: 87019 renamed to "MBS SWG post 138/2" and, later, the exports right. Meeting 87018 is
  //    configured alone; 87019 is linked through the dialog's own functions.
  {
    const name = (id, n) => 'SA4-e (AH) MBS SWG post 138/' + n;
    const renamed = PAGE['87019'].replace(/MBS SWG post 138\/1(?! \(2026-12-17)/g, 'MBS SWG post 138/2');
    const in87018 = PAGE['87018'].replace(/MBS SWG post 138\/1 \(2027-02-04/g, 'MBS SWG post 138/2 (2027-02-04');
    check('(the pages: both meetings named 138/1 today; the synthetic rename changes 87019\'s name only)',
      [/MBS SWG post 138\/2/.test(PAGE['87019'] + PAGE['87018']), (renamed.match(/MBS SWG post 138\/2/g) || []).length > 5, /post 138\/1 \(2026-12-17/.test(renamed), /post 138\/1/.test(in87018)], [false, true, true, true]);
    const r = report({ props: { TDOC_LIST_ANCHOR: ANCHOR('87018', 'S4aI260127') }, pages: { 87018: PAGE['87018'], 87019: PAGE['87019'] }, books: { 87018: BOOK['87018'], 87019: BOOK['87019'] } });
    let suffix = '1';
    r.s.resolveMeetingById_ = (id) => (String(id) === '87019' ? { meeting: { type: 'adhoc', name: name(87019, suffix), startDate: '2027-02-04 15:30:00', endDate: '2027-02-04 19:30:00' }, documents: {}, sources: { ftpBase: MBS_DOCS } } : null);
    r.s.setLinkedMeetingsMarker_ = () => true; r.s.refreshLinkedMeetingsMarker_ = () => true;
    r.build(); const u1 = r.update();
    check('DEFECT: 87018 alone: 31 TDocs from its page, the export foreign', [u1.success, r.order().slice().sort(), historyOf(r, '87018').verdict], [true, PAGE_87018, 'foreign']);
    // Minutes typed, a disposition typed: to be there at the end.
    const typed = tableOf(r, 'S4aI260133');
    for (let i = 0; i < typed.getNumRows(); i++) { const l = typed.getRow(i).getCell(0).getText().trim(); if (l === 'Minutes') typed.getRow(i).getCell(1).setText('Typed minutes.'); if (l === 'Disposition') typed.getRow(i).getCell(1).setText('Typed disposition'); }
    // The rename happens between the preview and the acceptance: the meeting is previewed again.
    const p1 = r.exec(() => r.s.linkedMeetingPreview_('87019', null));
    suffix = '2'; r.portal.pages['87019'] = renamed; r.portal.pages['87018'] = in87018;
    const stale = r.exec(() => r.s.acceptLinkedMeeting('87019', p1.token, { duplicates: {}, agendaMap: {}, background: 'confirmed' }));
    const p2 = r.exec(() => r.s.linkedMeetingPreview_('87019', null));
    const ok = r.exec(() => r.s.acceptLinkedMeeting('87019', p2.token, { duplicates: {}, agendaMap: {}, background: 'confirmed' }));
    check('RENAME between preview and acceptance: preview again; then linked as 138/2, by its ID, anchor of its own', [p1.ok, stale.ok, /preview again/.test(stale.error), ok.ok, p2.record.name, p2.record.anchor.tdoc], [true, false, true, true, name(87019, '2'), 'S4aI270001']);
    const u2 = r.update();
    check('RENAMED, the exports not corrected yet: 36 TDocs (31 + 5), the predecessors, the export of 87018 still refused as foreign',
      [u2.success, r.order().slice().sort(), ['S4aI260131', 'S4aI260128', 'S4aI260127', 'S4aI260130'].map((t) => cellOf(tableOf(r, t), 'Disposition')), historyOf(r, '87018').verdict],
      [true, PAGE_87018.concat(PAGE_87019).sort(), ['S4aI270001', 'S4aI270002', 'S4aI270003', 'S4aI270004'].map((t) => 'Revised to ' + t), 'foreign']);
    const doc = snapshot(r.body);
    r.portal.pages['87018'] = 503;
    const down1 = r.update();
    r.portal.pages['87018'] = in87018;
    check('... the page of 87018 down now: refused (the export is known foreign), nothing changed', [down1.success, snapshot(r.body) === doc], [false, true]);
    // MCC's correction reaches the export.
    r.portal.books['87018'] = correctExport(r.s, '87018');
    const u3 = r.update();
    check('RECOVERY: the export of 87018 right: exact, by itself, without any setting; no warning, no status, the document unchanged',
      [u3.success, historyOf(r, '87018').verdict, historyOf(r, '87018').foreignSince, u3.tdocListSources === undefined, r.docProps.getProperty('TDOC_LIST_SOURCE_STATUS'), statusOf(r), snapshot(r.body) === doc],
      [true, 'exact', '', true, null, '', true]);
    check('... each meeting has its own snapshot; the typed minutes and disposition are kept', [keys(r, /^TDOC_LIST_SNAPSHOT_\d+$/), cellOf(tableOf(r, 'S4aI260133'), 'Minutes'), cellOf(tableOf(r, 'S4aI260133'), 'Disposition')],
      [['TDOC_LIST_SNAPSHOT_87018', 'TDOC_LIST_SNAPSHOT_87019'], 'Typed minutes.', 'Typed disposition']);
    r.portal.pages['87018'] = 503;
    const down2 = r.update();
    check('... the page of 87018 down after the recovery: the export (agreed since) is used, MEMBERSHIP NOT VERIFIED; the document unchanged',
      [down2.success, /^MEMBERSHIP NOT VERIFIED -- the TDocs of meeting 87018/.test((down2.tdocListSources || [''])[0]), snapshot(r.body) === doc], [true, true, true]);
    r.portal.pages['87018'] = in87018; r.portal.books['87018'] = BOOK['87018'];
    const back = r.update();
    check('RELAPSE: the export wrong again: the page decides, the contacts from the snapshot, the document unchanged', [back.success, historyOf(r, '87018').verdict, snapshot(r.body) === doc], [true, 'foreign', true]);
    // A report linked BEFORE the rename: the record keeps the old name (shown in the dialog only); everything goes by ID.
    const old = linkedReport();
    old.build();
    old.docProps.setProperty('LINKED_MEETINGS', JSON.stringify({ v: 1, nextKey: 2, sources: [RECORD], sessionSources: {} }));
    old.update();
    const d0 = snapshot(old.body);
    old.portal.pages['87019'] = renamed; old.portal.pages['87018'] = in87018; old.portal.books['87018'] = correctExport(old.s, '87018');
    const uo = old.update();
    check('linked BEFORE the rename: the update after it is the same document, 36 TDocs, both lists exact', [uo.success, snapshot(old.body) === d0, old.order().length, historyOf(old, '87018').verdict, historyOf(old, '87019').verdict], [true, true, 36, 'exact', 'exact']);
  }

  // 5. CENTRAL: a failed background update is visible in Add-on Status and in Report Status Summary.
  {
    const r = report({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172') }, agenda: CONTROL_AGENDA, pages: { 86172: PAGE['86172'] }, books: { 86172: BOOK['86172'] } });
    r.build();
    const s = r.s;
    const DOC = s.DocumentApp.getActiveDocument().getId();
    const own = r.docProps; const storeOf = s.getReportStateStore_;
    s.getReportStateStore_ = (context) => (context && context.mode === 'addon-background' ? own : storeOf(context));
    s.getAddonSchedulerTriggerStatus_ = () => ({ exists: true, count: 1 });
    r.exec(() => { s.registerReportDocument_(DOC, { enabled: true, meetingName: 'MBS control' }); s.registerReportDocument_('OTHER', { enabled: true, meetingName: 'RTC synthetic' }); s.registerReportDocument_('FINE', { enabled: true, meetingName: 'Fine', lastRunAt: new Date().toISOString() }); });
    s.recordAddonRunFailure_('OTHER', 'continuousUpdateForDocument_: continuousUpdateCore_() did not complete successfully for OTHER: a synthetic reason');
    s.unregisterReportDocument_('NONE'); s.recordAddonRunFailure_('NONE', 'x');
    const entry = () => s.getRegisteredReportDocument_(DOC);
    const dialog = () => { r.ui.alerts.length = 0; r.exec(() => s.showAddonSchedulerStatusForAddon()); return r.ui.alerts[0][1]; };
    // The scheduler takes this report only.
    const list = s.listRegisteredReportDocuments_;
    const schedule = () => { s.listRegisteredReportDocuments_ = () => [entry()]; const e = entry(); e.lastRunAt = null; s.updateRegisteredReportDocument_(DOC, { lastRunAt: null }); try { return r.exec(() => s.runAddonScheduler_()); } finally { s.listRegisteredReportDocuments_ = list; } };
    const doc = snapshot(r.body);
    r.portal.pages['86172'] = 503;
    const one = schedule(); const two = schedule();
    check('CENTRAL, the page down: both runs failed and are kept with the registration (count 2, since the first), the report unchanged',
      [one.failed, two.failed, entry().lastFailure.count, entry().lastFailure.since <= entry().lastFailure.at, /^The TDoc list of meeting 86172 was not used/.test(entry().lastFailure.error), entry().lastRunAt, snapshot(r.body) === doc], [1, 1, 2, true, true, null, true]);
    const shown = dialog();
    check('Add-on Status shows it with its reason, and the other report with a problem by name, not the one without',
      [/⚠️ AUTOMATIC UPDATE FAILED: 2 failed update\(s\) in a row since .* The report was last updated never\./.test(shown), /Reason: The TDoc list of meeting 86172 was not used/.test(shown), /Other registered reports with a problem:\nRTC synthetic:\n   ⚠️ AUTOMATIC UPDATE FAILED/.test(shown), /Fine/.test(shown), /NONE/.test(shown)], [true, true, true, false, false]);
    check('Report Status Summary shows it', /AUTOMATIC UPDATE FAILED/.test(r.exec(() => s.addonRunStatusLines_()).join('')), true);
    // The page is back: the next run succeeds and removes the failure; a foreign export is said (D3) although CENTRAL keeps no status.
    r.portal.pages['86172'] = PAGE['86172']; r.portal.books['86172'] = BOOK['87018'];
    const three = schedule();
    check('the next success removes the failure; what it said of its lists is kept and shown', [three.succeeded, entry().lastFailure === undefined, (entry().lastWarnings || []).length, /Last automatic update: METADATA INCOMPLETE|Last automatic update: The TDocs/.test(dialog())], [1, true, 1, true]);
    r.portal.books['86172'] = BOOK['86172'];
    schedule();
    check('... and removed by a success with nothing to say', [entry().lastWarnings === undefined, r.exec(() => s.addonRunStatusLines_())], [true, []]);
    const now = Date.now(); const h = 3600 * 1000; const at = (ms) => new Date(now - ms).toISOString();
    check('an update stopped before it could record anything: overdue (interval + 2 h); not for a disabled report',
      [[1 * h, 2.9 * h, 3.1 * h].map((ms) => s.addonRunProblemLines_({ enabled: true, intervalHours: 1, lastRunAt: at(ms), registeredAt: at(9 * h) }, now).length), s.addonRunProblemLines_({ enabled: false, intervalHours: 1, lastRunAt: at(99 * h) }, now).length, /OVERDUE: no update succeeded since the registration/.test(s.addonRunProblemLines_({ enabled: true, intervalHours: 1, lastRunAt: null, registeredAt: at(9 * h) }, now)[0])], [[0, 0, 1], 0, true]);
    const long = s.addonRunWarnings_(Array(9).fill('x'.repeat(5000)));
    check('what is kept is bounded (a property holds 9 KB)', [long.length, long[0].length], [3, 600]);
    const plain = report({});
    check('a report that is not registered shows nothing', plain.exec(() => plain.s.addonRunStatusLines_()), []);
  }

  // 6. The review of 2026-12-21: the other ways to a first list, a main meeting, and what CENTRAL shows.
  {
    const control = (o) => report(Object.assign({ props: { MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172'), AGENDA_TDOC: BOOK['86172'].rows[0][0] }, agenda: CONTROL_AGENDA, pages: { 86172: 503 }, books: { 86172: BOOK['86172'] } }, o || {}));
    ['', 'excel'].forEach((mode) => {
      const r = control();
      if (mode) r.docProps.setProperty('TDOC_LIST_SOURCE_MODE', mode);
      const b = r.build(); const doc = snapshot(r.body); const u = r.update();
      check('a refused build is not completed by an update' + (mode ? ' (excel mode)' : '') + ': no TDoc table yet, the page down -- refused, although the agenda TDoc is in the export',
        [b.ok, u.success, /has no TDoc table yet and was not updated: which TDocs belong to meeting 86172 cannot be verified/.test(u.error), r.order().length, snapshot(r.body) === doc, anchorOf(r)], [false, false, true, 0, true, null]);
      const f = control(); if (mode) f.docProps.setProperty('TDOC_LIST_SOURCE_MODE', mode);
      const file = { getId: () => 'x', setTrashed() {} }; f.s.DriveApp.getFileById = () => file; f.s.DriveApp.createFile = () => file;
      let imported = 0; f.s.processWebDownloadedSheet_ = () => { imported++; };
      const before = snapshot(f.body);
      let error = '';
      f.exec(() => { try { f.s.downloadAndProcessFromWeb(); } catch (e) { error = e.message; } });
      check('Legacy import' + (mode ? ' (excel mode)' : '') + ', the page down: refused, nothing changed', [/^The report was not built: which TDocs belong to meeting 86172/.test(error), snapshot(f.body) === before], [true, true]);
      f.portal.pages['86172'] = PAGE['86172']; f.portal.books['86172'] = BOOK['87018']; f.docProps.deleteProperty('AGENDA_TDOC'); f.docProps.setProperty('TDOC_LIST_ANCHOR', ANCHOR('86172', 'S4aI270001')); error = '';
      f.exec(() => { try { f.s.downloadAndProcessFromWeb(); } catch (e) { error = e.message; } });
      check('... and an export of another meeting is refused by the page', [/^The TDoc list was not imported: the Excel export of meeting 86172 does not list the TDocs/.test(error), snapshot(f.body) === before, imported], [true, true, 0]);
      f.portal.books['86172'] = BOOK['86172']; f.docProps.deleteProperty('TDOC_LIST_ANCHOR'); f.docProps.setProperty('AGENDA_TDOC', BOOK['86172'].rows[0][0]); error = '';
      f.exec(() => { try { f.s.downloadAndProcessFromWeb(); } catch (e) { error = e.message; } });
      check('... and one that agrees with the page is imported as before', [error, imported], ['', 1]);
    });
    // A main meeting set to 'verified' (not the default): the page down is as before this rule -- built, its anchor recorded.
    const m = control({ props: { MEETING_TYPE: 'main', TDOC_LIST_SOURCE_MODE: 'verified', MEETING_ID: '86172', TDOC_LIST_URL: LIST_URL('86172'), AGENDA_TDOC: null } });
    let e = '';
    m.exec(() => { try { m.s.downloadAndGroupTdocs_(m.s.getReportConfig_(), null, {}, 'build'); } catch (x) { e = x.message; } });
    check('a main meeting in the verified mode, the page down: the rule for ad-hoc reports does not apply', [e, !!anchorOf(m)], ['', true]);
    // CENTRAL: a report whose updates are switched off, on again, and one without a name.
    const s = m.s;
    m.exec(() => {
      s.registerReportDocument_('ENDED', { enabled: true, meetingName: 'Ended' }); s.recordAddonRunFailure_('ENDED', 'x');
      s.registerReportDocument_('ENDED', { enabled: false });
      s.registerReportDocument_('NAMELESS', { enabled: true }); s.recordAddonRunFailure_('NAMELESS', 'y');
    });
    const others = m.exec(() => s.addonOtherProblemLines_('X', Date.now())).join('\n');
    check('switched off: not shown; without a name: shown without its document ID', [/Ended/.test(others), /NAMELESS/.test(others), /A registered report without a meeting name/.test(others)], [false, false, true]);
    m.exec(() => { s.registerReportDocument_('ENDED', { lastRunAt: '2026-01-01T00:00:00.000Z' }); s.registerReportDocument_('ENDED', { enabled: true }); });
    const again = m.exec(() => s.getRegisteredReportDocument_('ENDED'));
    check('switched on again: the old failure is gone, and it is not overdue at once', [again.lastFailure === undefined, s.addonRunProblemLines_(again, Date.now()), s.addonRunProblemLines_(again, Date.now() + 4 * 3600 * 1000).length], [true, [], 1]);
  }
}

// O. The Portal on 2026-12-21, after MCC renamed 87019 to "MBS SWG post 138/2" (real responses, tests/fixtures/portal-lists-20261221).
console.log('O. Real responses after the MCC rename of 2026-12-21');
{
  const historyOf = (r, m) => (JSON.parse(r.docProps.getProperty('TDOC_LIST_EXPORT_HISTORY') || '{"meetings":{}}').meetings[m] || null);
  const FIX2 = path.join(__dirname, 'fixtures', 'portal-lists-20261221');
  const page2 = (m) => zlib.gunzipSync(fs.readFileSync(path.join(FIX2, 'html-' + m + '.html.gz'))).toString('utf8');
  const book2 = (m) => JSON.parse(fs.readFileSync(path.join(FIX2, 'xlsx-' + m + '.json'), 'utf8'));
  const M1 = JSON.parse(fs.readFileSync(path.join(FIX, 'MANIFEST.json'), 'utf8')).files;
  const M2 = JSON.parse(fs.readFileSync(path.join(FIX2, 'MANIFEST.json'), 'utf8')).files;
  const sha2 = (m) => M2['(export ' + m + ', not stored again)'].sha256OfOriginal;
  const P = { 87018: page2('87018'), 87019: page2('87019') };
  const N19 = book2('87019');
  check('(the evidence: 87019 renamed; the export of 87018 still the file of 2026-12-20; 84512 and 86178, of one name, one file)',
    [/MBS SWG post 138\/2/.test(P[87019]), sha2('87018') === M1['xlsx-87018.json'].sha256OfOriginal, sha2('84512') === sha2('86178'), sha2('86178') === M1['xlsx-86178.json'].sha256OfOriginal, M2['xlsx-87019.json'].sha256OfOriginal === M1['xlsx-87019.json'].sha256OfOriginal],
    [true, true, true, true, false]);
  const s = report({}).s;
  const verdict = (book, page) => { const c = s.compareTdocListToPage_([book.header].concat(book.rows), s.parsePortalTdocListPage_(page)); return [c.verdict, c.rows, c.foreign.length, c.missing.length]; };
  check('the verdicts: 87018 foreign, 87019 exact (its new workbook too), 84512 exact and 86178 foreign with the same file',
    [verdict(BOOK['87018'], P[87018]), verdict(N19, P[87019]), verdict(BOOK['86178'], page2('84512')), verdict(BOOK['86178'], PAGE['86178'])],
    [['foreign', 5, 5, 31], ['exact', 5, 0, 0], ['exact', 36, 0, 0], ['foreign', 36, 36, 116]]);

  // The report linked before the rename, updated with today's answers: the same document; only the dates of the new workbook are written another way.
  const r = linkedReport();
  r.build();
  r.docProps.setProperty('LINKED_MEETINGS', JSON.stringify({ v: 1, nextKey: 2, sources: [RECORD], sessionSources: {} }));
  r.update();
  const doc = snapshot(r.body);
  const times = (x) => JSON.stringify(x.exec(() => x.s.readTdocListSnapshot_(x.docProps, '87019').tdocs));
  const t0 = times(r);
  r.portal.pages['87018'] = P[87018]; r.portal.pages['87019'] = P[87019]; r.portal.books['87019'] = N19;
  const u = r.update();
  check('after the rename, no setting changed: 36 TDocs, the document unchanged, 87018 from its page, 87019 with full metadata',
    [u.success, r.order().length, snapshot(r.body) === doc, historyOf(r, '87018').verdict, historyOf(r, '87019').verdict], [true, 36, true, 'foreign', 'exact']);
  check('the reservation times of the new workbook (12/17/2026 3:02:02 PM) are those of the old one (17/12/2026 15:02:02)', [t0.length > 50, times(r) === t0], [true, true]);

  // 87027 (6G Media): the right TDocs, but a workbook of 14 December: "Revised to S4aP270001" (reserved on 16 December in 87028) is not in it.
  const c = s.compareTdocListToPage_([book2('87027').header].concat(book2('87027').rows), s.parsePortalTdocListPage_(page2('87027')));
  check('87027: the same 35 TDocs, a workbook older than the page: conflict, the page decides', [c.verdict, c.rows, c.conflicts.map((x) => [x.tdoc, x.field, x.page, x.excel])], ['conflict', 35, [['S4aP260183', 'Revised to', 'S4aP270001', '']]]);
}

// P. The first validation on the disposable MBS copy (2026-12-21): what it reported, reproduced on T-2026.10.39 and on this code.
console.log('P. The primary validation of 2026-12-21: e-mail cells, a reallocation not applied, the notice');
{
  // The messages of the MBS list about these TDocs, by their real dates (UTC); the authors are synthetic.
  const MAIL = [['127', '2026-12-15T23:31:06Z A|2026-12-16T18:01:44Z B|2026-12-17T07:41:53Z C|2026-12-17T08:59:59Z B|2026-12-17T09:36:18Z D|2026-12-17T09:42:32Z D|2026-12-17T13:37:48Z B'],
    ['128', '2026-12-15T23:31:14Z A|2026-12-17T09:11:57Z C|2026-12-17T12:15:42Z B|2026-12-18T19:59:37Z B'], ['130', '2026-12-15T23:31:18Z A|2026-12-16T18:01:59Z B'],
    ['131', '2026-12-15T23:31:22Z A|2026-12-17T10:57:26Z C|2026-12-17T13:33:18Z B|2026-12-18T14:35:20Z B'], ['134', '2026-12-15T23:31:25Z A'],
    ['148', '2026-12-15T23:31:29Z A|2026-12-16T18:37:23Z B|2026-12-16T21:47:32Z E|2026-12-16T22:56:39Z A|2026-12-17T02:21:23Z E|2026-12-17T09:18:36Z B'], ['149', '2026-12-15T23:31:33Z A|2026-12-16T20:51:57Z B|2026-12-16T23:05:21Z A'],
    ['150', '2026-12-15T23:31:36Z A|2026-12-16T20:59:18Z B|2026-12-16T23:09:53Z A'], ['151', '2026-12-15T23:31:39Z A'], ['152', '2026-12-15T23:31:44Z A|2026-12-17T14:25:27Z B'],
    ['153', '2026-12-16T15:37:35Z A|2026-12-16T21:07:41Z B|2026-12-16T21:55:27Z A'], ['154', '2026-12-16T10:43:58Z B|2026-12-16T15:37:43Z A|2026-12-16T23:23:42Z A|2026-12-17T11:52:09Z F']];
  const messages = [].concat(...MAIL.map(([n, list]) => list.split('|').map((x, i) => { const [date, who] = x.split(' '); return { title: 'Re: [S4aI260' + n + '] Discussion', author: 'Delegate ' + who, date: date, link: 'https://list.example/' + n + '-' + i, messageId: n + '-' + i, preview: '' }; })));
  const all = MAIL.map((x) => 'S4aI260' + x[0]);
  const REPORTED = ['S4aI260127', 'S4aI260128', 'S4aI260131', 'S4aI260148', 'S4aI260152', 'S4aI260154']; // what the validation named
  const mailOf = (r) => { const out = {}; all.forEach((n) => { out[n] = cellOf(tableOf(r, n), 'E-mail Discussion') || ''; }); return out; };
  const lines = (text) => text.split('\n').map((l) => l.trim()).filter(String);
  const lostIn = (before, after) => all.filter((n) => lines(before[n]).some((l) => lines(after[n]).indexOf(l) === -1));
  const exportOf = (s) => { const H = BOOK['87018'].header; return bookWith(BOOK['87018'], s.parsePortalTdocListPage_(PAGE['87018']).rows.map((p) => { const row = H.map(() => ''); const set = (k, v) => { row[H.indexOf(k)] = v; };
    set('TDoc', p.tdoc); set('Title', p.title); set('Source', p.source); set('Type', p.type); set('For', p.forAction); set('Agenda item', p.agendaItem); set('Agenda item description', p.agendaTopic); set('TDoc Status', p.status); set('Is revision of', p.revisionOf); set('Revised to', p.revisedTo);
    return { row: row, link: p.url || '' }; })); };
  const R39 = 'T-2026.10.39, a right export'; const NOW = 'now, the wrong export';
  const run = (code, wrong, start) => {
    const r = report({ code: code, props: { TDOC_LIST_ANCHOR: ANCHOR('87018', 'S4aI260127'), EMAIL_START_DATE: start }, pages: { 87018: PAGE['87018'] }, books: { 87018: BOOK['87018'] } });
    if (!wrong) r.portal.books['87018'] = exportOf(report({}).s);
    r.s.collectHybridListservMessages_ = (cfg) => messages.filter((m) => new Date(m.date) >= new Date(cfg.EMAIL_START_DATE)).map((m) => Object.assign({}, m));
    r.s.collectorUpdate_ = () => { r.s.checkRSSFeed_(r.s.getCollectorConfig_()); return { failures: [] }; };
    r.build();
    return r;
  };
  /** What a Drive copy does not carry: the stored messages. */
  const asCopy = (r, start) => { Object.keys(r.docProps._store).filter((k) => /^DISCUSS_/.test(k)).forEach((k) => r.docProps.deleteProperty(k)); r.docProps.setProperty('EMAIL_START_DATE', start); };

  [[R39, BEFORE.code, false], [NOW, undefined, true]].forEach(([name, code, wrong]) => {
    const r = run(code, wrong, '2026-12-15');
    const u0 = r.update(); const before = mailOf(r);
    asCopy(r, '2026-12-17');
    const u1 = r.update(); const cut = mailOf(r);
    check(name + ': a copy whose e-mail start date is LATER (17 December) loses the older lines, in exactly the six cells reported; the six with older mail only are left alone',
      [u0.success, u1.success, lostIn(before, cut), all.filter((n) => before[n] === cut[n]).length], [true, true, REPORTED, 6]);
    check('... only lines of before the start date are lost, none of later',
      REPORTED.every((n) => lines(before[n]).filter((l) => lines(cut[n]).indexOf(l) === -1).every((l) => / on 2026-12-1[56]/.test(l)) && lines(cut[n]).every((l) => / on 2026-12-1[78]/.test(l))), true);
    r.docProps.setProperty('EMAIL_START_DATE', '2026-12-15');
    const u2 = r.update();
    check('... with the right start date the next update writes every cell as before, character by character', [u2.success, mailOf(r)], [true, before]);
    // The other explanation of the same six names: cells that said "No e-mail discussion." and get their first message.
    const p = run(code, wrong, '2026-12-17'); const collect = p.s.collectHybridListservMessages_;
    p.s.collectHybridListservMessages_ = () => []; p.update(); const none = mailOf(p);
    p.s.collectHybridListservMessages_ = collect; p.update();
    check('... the same six names also when "No e-mail discussion." is replaced by the first messages: the validation must tell the two apart',
      [all.every((n) => none[n] === 'No e-mail discussion.'), lostIn(none, mailOf(p))], [true, REPORTED]);
  });

  // S4aI260128 2.7 -> 2.6: in the Document Reallocations table, "Apply Document Reallocations" not run.
  const sectionOf = (r, tdoc) => { let at = ''; let found = ''; r.body._children.forEach((c) => { if (c.getType() !== 'TABLE') { const m = /^(\d+(?:\.\d+)*)\s/.exec(c.getText()); if (m && c.getHeading() !== 'NORMAL') at = m[1]; } else if (c.getRow(0).getCell(0).getText() === 'TDoc' && c.getRow(0).getCell(1).getText().trim() === tdoc) found = at; }); return [found, cellOf(tableOf(r, tdoc), 'Agenda Item')]; };
  [[R39, BEFORE.code, false], [NOW, undefined, true]].forEach(([name, code, wrong]) => {
    const r = run(code, wrong, '2026-12-15');
    r.exec(() => r.s.saveReallocation('S4aI260128', '2.7', '2.6', 'synthetic'));
    const u = r.update(); const v = r.update(); const kept = sectionOf(r, 'S4aI260128');
    r.exec(() => r.s.applyDocumentReallocations());
    const applied = sectionOf(r, 'S4aI260128');
    const w = r.update();
    check(name + ': an update does not move a TDoc table that is there; Apply Document Reallocations does, and the next update keeps it',
      [u.success, v.success, kept, applied, w.success, sectionOf(r, 'S4aI260128')], [true, true, ['2.7', '2.7'], ['2.6', '2.6'], true, ['2.6', '2.6']]);
  });

  // The notice: a completed update is not an error.
  const part = (name) => { const at = CREATOR.indexOf('function ' + name + '('); return CREATOR.slice(at, CREATOR.indexOf('\n}\n', at) + 2); };
  const press = (result, o) => {
    const seen = { dialogs: [], logs: [], error: '', returned: null };
    const env = { assertNotTemplateMaster_: () => {}, LockService: { getDocumentLock: () => ({ tryLock: () => true, releaseLock: () => { seen.released = true; } }) }, continuousUpdateCore_: () => result, Logger: { log: (l) => seen.logs.push(l) },
      HtmlService: { createHtmlOutput: (h) => { const x = { html: h, setWidth: () => x, setHeight: () => x }; return x; } },
      DocumentApp: { getUi: () => ({ showModelessDialog: (h, title) => { if (o && o.uiFails) throw new Error('synthetic UI failure'); seen.dialogs.push([title, h.html, !!seen.released]); } }) } };
    const run1 = new Function(...Object.keys(env), ['updateReportNow', 'describeUpdateReportNowNotice_', 'showUpdateReportNowNotice_', 'describeUpdateReportNowFailure_'].map(part).join('\n') + '\nreturn updateReportNow;')(...Object.values(env));
    try { seen.returned = run1(); } catch (e) { seen.error = e.message; }
    return seen;
  };
  const real = run(undefined, true, '2026-12-15').update();
  const a = press(real);
  check('METADATA INCOMPLETE after a completed update: no error, a window "Update completed", after the lock is released',
    [real.success, /^METADATA INCOMPLETE/.test(real.tdocListSources[0]), a.error, a.returned === real, a.dialogs.length, a.dialogs[0][0], /The report was updated\..*METADATA INCOMPLETE -- The TDocs of meeting 87018/.test(a.dialogs[0][1]), /error|failed/i.test(a.dialogs[0][1]), a.dialogs[0][2]],
    [true, true, '', true, 1, 'Update completed: note on the TDoc list', true, false, true]);
  const down = press({ success: true, error: null, tdocListSources: ['MEMBERSHIP NOT VERIFIED -- the TDocs <b>x</b>'] });
  check('MEMBERSHIP NOT VERIFIED: the same, never silent; its text is escaped', [down.error, down.dialogs.length, /MEMBERSHIP NOT VERIFIED -- the TDocs &lt;b&gt;/.test(down.dialogs[0][1])], ['', 1, true]);
  const noUi = press(real, { uiFails: true });
  check('the window cannot be shown: the update has still succeeded, and the log says it', [noUi.error, noUi.returned === real, noUi.logs.some((l) => /METADATA INCOMPLETE/.test(l)), noUi.logs.some((l) => /could not be shown/.test(l))], ['', true, true, true]);
  const failed = press({ success: false, error: 'synthetic', notUpdated: true });
  const half = press({ success: true, error: null, collectorFailures: [{ step: 'e-mail discussions', error: 'RSS is down' }], tdocListSources: real.tdocListSources });
  check('a refused update, and one with a failed part, are errors as before; the note on the list is added to the second',
    [failed.error, failed.dialogs.length, /^The report update finished, but one part failed:/.test(half.error), /METADATA INCOMPLETE/.test(half.error), half.dialogs.length], ['The report was not updated: synthetic', 0, true, true, 0]);
  const clean = press({ success: true, error: null });
  check('nothing to say: the update simply ends', [clean.error, clean.dialogs.length], ['', 0]);
}

// Q. Linking 87019 in the disposable copy (2026-12-21): "agenda items 2.4, 2.6 and 2.7 do not exist", with their headings in the document.
console.log('Q. Linked Meetings: the agenda items of a copied and of an existing report');
{
  const FIX2 = path.join(__dirname, 'fixtures', 'portal-lists-20261221');
  const NEW19 = { page: zlib.gunzipSync(fs.readFileSync(path.join(FIX2, 'html-87019.html.gz'))).toString('utf8'), book: JSON.parse(fs.readFileSync(path.join(FIX2, 'xlsx-87019.json'), 'utf8')) };
  // What Configure Meeting stores: a copy made in Drive has only this, not what a build and the updates of the original stored.
  const CONFIGURED = ['MEETING_ID', 'MEETING_TYPE', 'MEETING_NAME', 'MEETING_DATE', 'REPORT_SUFFIX', 'TDOC_LIST_URL', 'FTP_BASE', 'AGENDA_CSV_URL', 'MAILING_LIST', 'EMAIL_START_DATE', 'MEETING_TIME_ZONE'];
  const headings = (r) => r.body._children.filter((c) => c.getType() !== 'TABLE' && c.getHeading && c.getHeading() !== 'NORMAL').map((c) => c.getText());
  const under = (r, tdoc) => { let at = ''; let found = null; r.body._children.forEach((c) => { if (c.getType() !== 'TABLE') { const m = /^(\d+(?:\.\d+)*)(\s|$)/.exec(c.getText()); if (m && c.getHeading() !== 'NORMAL') at = m[1]; } else if (c.getRow(0).getCell(0).getText() === 'TDoc' && c.getRow(0).getCell(1).getText().split(' ')[0].trim() === tdoc) found = at; }); return found; };
  const make = (copied) => { const r = linkedReport(); r.s.setLinkedMeetingsMarker_ = () => true; r.s.refreshLinkedMeetingsMarker_ = () => true; /* the fake has no named ranges */ r.portal.pages['87019'] = NEW19.page; r.portal.books['87019'] = NEW19.book; r.build();
    if (copied) { Object.keys(r.docProps._store).filter((k) => CONFIGURED.indexOf(k) === -1).forEach((k) => r.docProps.deleteProperty(k)); }
    const u = r.update(); if (!u.success) throw new Error(u.error); return r; };
  const preview = (r) => r.exec(() => r.s.previewLinkedMeeting('87019'));
  const accept = (r, p, map) => r.exec(() => r.s.acceptLinkedMeeting('87019', p.token, { duplicates: {}, agendaMap: map || {}, background: 'confirmed' }));
  const FIVE = ['S4aI270001', 'S4aI270002', 'S4aI270003', 'S4aI270004', 'S4aI270005'];
  const items = {}; { const s = report({}).s; s.parsePortalTdocListPage_(NEW19.page).rows.forEach((x) => { items[x.tdoc] = x.agendaItem; }); }
  check('(the evidence: the five TDocs of 87019 are under 2.4, 2.6 and 2.7)', Array.from(new Set(FIVE.map((t) => items[t]))).sort(), ['2.4', '2.6', '2.7']);

  // The defect, with the released rule: only the stored agenda.
  const old = make(true);
  old.s.linkedReportItemsWithHeadings_ = () => old.s.linkedReportAgendaItems_(old.docProps.getProperty('PARSED_AGENDA'), {});
  const pOld = preview(old);
  check('as released, in a copy: the three items "do not exist" and nothing is offered, with their headings in the document; the link is refused',
    [pOld.ok, pOld.unmapped.map((u) => u.item), pOld.reportItems, ['2.4', '2.6', '2.7'].every((n) => headings(old).some((h) => h.indexOf(n + ' ') === 0)), /Map agenda item 2\.4/.test(accept(old, pOld).error)], [true, ['2.4', '2.6', '2.7'], [], true, true]);

  [['a copied report (no stored agenda)', true], ['an existing report', false]].forEach(([name, copied]) => {
    const r = make(copied); const doc = snapshot(r.body); const before = headings(r); const stored = JSON.stringify(r.docProps._store);
    const p = preview(r);
    check(name + ': every item of 87019 is recognized, nothing to map; the preview changes nothing',
      [r.docProps.getProperty('PARSED_AGENDA') === null, p.ok, p.error, p.unmapped, ['2.4', '2.6', '2.7'].every((n) => p.reportItems.indexOf(n) !== -1), p.counts.tdocs, snapshot(r.body) === doc, JSON.stringify(r.docProps._store) === stored], [copied, true, '', [], true, 5, true, true]);
    const ok = accept(r, p);
    const saved = JSON.parse(r.docProps.getProperty('LINKED_MEETINGS')).sources[0];
    check('... linked without a mapping, the document as it was', [ok.ok, saved.meetingId, saved.agendaMap, snapshot(r.body) === doc], [true, '87019', {}, true]);
    const u = r.update(); const after = snapshot(r.body); const u2 = r.update();
    check('... the update places the five TDocs under those headings: 36 in all, no heading added, changed or moved; a second update changes nothing',
      [u.success, u.linkedSkipped || [], r.order().length, FIVE.map((t) => under(r, t)), headings(r), u2.success, snapshot(r.body) === after], [true, [], 36, FIVE.map((t) => items[t]), before, true, true]);
    const data = r.exec(() => r.s.linkedMeetingsData());
    check('... the dialog offers the items of the report', ['2.4', '2.6', '2.7'].every((n) => data.reportItems.indexOf(n) !== -1), true);
  });

  // Only what an update would really find.
  const n = make(true);
  const p24 = n.body._children.filter((c) => c.getType() !== 'TABLE' && /^2\.4 /.test(c.getText()))[0]; const title = p24.getText();
  p24.setText('2.4\t' + title.slice(4));
  check('a heading an update does not find (a tab after the number) is not recognized: no second heading is created for it', [preview(n).unmapped.map((u) => u.item), n.exec(() => n.s.findAgendaSectionEndIndex_(n.body, '2.4'))], [['2.4'], -1]);
  p24.setText(title);
  const p27 = n.body._children.filter((c) => c.getType() !== 'TABLE' && /^2\.7 /.test(c.getText()))[0]; p27.setHeading('NORMAL');
  const pn = preview(n);
  check('normal text "2.7 ..." is no heading: still to be mapped, and the items to map to are offered', [pn.unmapped.map((u) => u.item), pn.reportItems.indexOf('2.6') !== -1], [['2.7'], true]);
  const count = headings(n).length;
  const mapped = accept(n, pn, { '2.7': '2.6' }); const um = n.update();
  check('... mapped by the owner to an item known only by its heading: placed there, no heading created', [mapped.ok, um.success, um.linkedSkipped || [], headings(n).length, under(n, 'S4aI270005') === '2.6' && items.S4aI270005 === '2.7'], [true, true, [], count, true]);

  const e = make(false); const body = e.body;
  check('the stored agenda cannot be read: the headings', (() => { e.docProps.setProperty('PARSED_AGENDA', '{broken'); return preview(e).unmapped; })(), []);
  const items2 = () => Object.keys(e.exec(() => e.s.agendaHeadingItems_(body)));
  e.exec(() => { body.appendParagraph(e.s.ADHOC_ATTENDANCE_HEADING_ || 'Attendance').setHeading('HEADING1'); body.appendParagraph('9.9 Below the attendance').setHeading('HEADING2'); });
  check('a numbered heading below the Attendance section is not an agenda item', items2().indexOf('9.9'), -1);

  // A build clears the document: its old headings do not count, the agenda just read does.
  const b = make(true); accept(b, preview(b));
  const seen = []; const orig = b.s.agendaHeadingItems_; b.s.agendaHeadingItems_ = (x) => { seen.push(1); return orig(x); };
  b.build();
  check('a build does not take the headings it is about to clear; the five TDocs are placed by its agenda', [seen.length, FIVE.every((t) => under(b, t) === items[t])], [0, true]);

  const g = make(true); const was = snapshot(g.body); const props = JSON.stringify(g.docProps._store);
  const text = g.exec(() => g.s.diagnoseLinkedMeetingAgenda());
  check('diagnoseLinkedMeetingAgenda(): says that no agenda is stored and which headings count; writes nothing',
    [/PARSED_AGENDA\): NONE/.test(text), /"2\.4 /.test(text) && /"2\.6 /.test(text) && /"2\.7 /.test(text), /offered by Linked Meetings…: .*2\.4.*2\.6.*2\.7/.test(text), snapshot(g.body) === was, JSON.stringify(g.docProps._store) === props], [true, true, true, true, true]);

  // Read-only means that nothing is even asked to be written (2026-12-21: a check on the copy said the properties had changed; it compared
  // their order). Every write call is counted, also one that writes what is there already.
  const spied = (r, fn) => {
    const calls = []; const stores = [['document', r.docProps], ['script', r.s.PropertiesService.getScriptProperties()]]; const undo = [];
    stores.forEach(([name, st]) => ['setProperty', 'setProperties', 'deleteProperty', 'deleteAllProperties'].forEach((m) => { const f = st[m]; if (typeof f !== 'function') return; st[m] = function (k) { calls.push(name + ' ' + m + ' ' + (typeof k === 'string' ? k : '')); return f.apply(st, arguments); }; undo.push(() => { st[m] = f; }); }));
    try { r.exec(fn); } finally { undo.forEach((u) => u()); }
    return calls;
  };
  [['a copied report', () => make(true)], ['an existing report', () => make(false)], ['a report with 87019 linked', () => { const r = make(false); accept(r, preview(r)); r.update(); return r; }],
    ['a report without an accepted list (no anchor)', () => { const r = make(true); r.docProps.deleteProperty('TDOC_LIST_ANCHOR'); return r; }]].forEach(([name, of]) => {
    const r = of(); const text = snapshot(r.body); const linked = !!r.docProps.getProperty('LINKED_MEETINGS');
    if (linked) r.s.resolveMeetingById_ = () => ({ meeting: { type: 'adhoc', name: 'synthetic', startDate: '2027-02-11 15:30:00', endDate: '2027-02-11 19:30:00' }, documents: {}, sources: { ftpBase: MBS_DOCS } });
    const id = linked ? '86172' : '87019'; r.portal.pages['86172'] = PAGE['86172']; r.portal.books['86172'] = BOOK['86172'];
    let p = null;
    const calls = spied(r, () => { p = r.s.previewLinkedMeeting(id); r.s.linkedMeetingsData(); r.s.diagnoseLinkedMeetingAgenda(); r.s.diagnoseTdocListSources(); if (linked) r.s.checkLinkedMeetings(); });
    check(name + ': the preview, the dialog, the check of the lists and the diagnostics ask for no property write at all', [p.ok, calls, snapshot(r.body) === text], [true, [], true]);
  });
  const w = make(true); check('(the count sees the writes there are: linking and an update)', spied(w, () => { accept(w, preview(w)); }).some((c) => /LINKED_MEETINGS/.test(c)), true);
}

// R. "Revised to S4AI270001" (2026-12-21, the linked validation on the copy): the number in capitals, as every release so far wrote it into an existing table.
console.log('R. "Revised to": the number as the Portal spells it');
{
  const field = (r, n, l) => cellOf(tableOf(r, n), l);
  const cellObj = (r, n, l) => { const t = tableOf(r, n); for (let i = 0; i < t.getNumRows(); i++) if (t.getRow(i).getCell(0).getText().trim() === l) return t.getRow(i).getCell(1); return null; };
  const PRED = { S4aI260127: 'S4aI270003', S4aI260128: 'S4aI270002', S4aI260130: 'S4aI270004', S4aI260131: 'S4aI270001' };
  const names4 = Object.keys(PRED);
  // Tables that were there before their revisions were reserved: an update fills their Disposition (a build writes it itself).
  const make = (texts) => { const r = linkedReport(); r.build(); r.exec(() => names4.forEach((n) => cellObj(r, n, 'Disposition').setText((texts || {})[n] || ''))); return r; };
  const s = report({}).s;
  check('the generated text, in every series and for main meetings; anything that is no TDoc number as before',
    ['s4ai270001', 'S4AI270001', 'S4aA270002', 'S4AP270003', 'a4ar270004', 'S4AR270005', 'S4AV270006', 's4-261234', 'S4-261234', ' s5-12 '].map((x) => s.revisedToMarker_(x)),
    ['S4aI270001', 'S4aI270001', 'S4aA270002', 'S4aP270003', 'A4aR270004', 'S4aR270005', 'S4aV270006', 'S4-261234', 'S4-261234', 'S5-12'].map((x) => 'Revised to ' + x));

  const fresh = make(); const u = fresh.update();
  check('an update writes the Portal\'s spelling into an empty Disposition', [u.success, names4.map((n) => field(fresh, n, 'Disposition'))], [true, names4.map((n) => 'Revised to ' + PRED[n])]);

  const old = make({ S4aI260127: 'Revised to S4AI270003', S4aI260128: 'Discussed on Tuesday — Revised to S4AI270002, see minutes', S4aI260130: 'Will be revised to something', S4aI260131: 'Revised to S4AI2700019' });
  const c = cellObj(old, 'S4aI260128', 'Disposition'); c.editAsText().setLinkUrl(0, 8, 'https://example.org/typed');
  let whole = 0; const set = c.setText; c.setText = (v) => { whole++; return set(v); };
  old.update();
  const once = names4.map((n) => field(old, n, 'Disposition'));
  check('what an earlier release wrote: only the wrong letters are replaced; text typed around it, its link and any other text stay',
    [once, whole, c.editAsText().getLinkUrl(3)],
    [['Revised to S4aI270003', 'Discussed on Tuesday — Revised to S4aI270002, see minutes', 'Will be revised to something', 'Revised to S4AI2700019'], 0, 'https://example.org/typed']);
  const doc = snapshot(old.body); old.update();
  check('a second update changes nothing', snapshot(old.body) === doc, true);
  const other = make({ S4aI260127: 'Revised to S4AI270099' }); other.update();
  check('a Disposition that names another TDoc than the Portal is not touched', field(other, 'S4aI260127', 'Disposition'), 'Revised to S4AI270099');

  // The count of the summary: with five new TDocs, the three lists still have every TDoc once, by its Status; what is typed below stays.
  const g = make(); g.update(); g.exec(() => cellObj(g, 'S4aI260134', 'Status').setText('noted'));
  g.exec(() => { g.s.writeDispositionSummary_(g.body, { scope: g.s.reportTdocScope_(g.body) }); g.body.appendParagraph('Typed below the summary.'); });
  const counts = () => g.body._children.filter((x) => x.getType() !== 'TABLE' && /^(Agreed, Endorsed and Approved|Other Disposed|Documents Not Yet Disposed).* \(\d+\)$/.test(x.getText())).map((x) => Number(/\((\d+)\)$/.exec(x.getText())[1]));
  const byStatus = () => { const n = [0, 0, 0]; g.exec(() => g.s.detectTdocTablesInDocument_(g.body)).forEach((x) => { const v = x.status.toLowerCase(); n[['agreed', 'endorsed', 'approved'].indexOf(v) !== -1 ? 0 : ['noted', 'revised', 'merged', 'withdrawn', 'replied'].indexOf(v) !== -1 ? 1 : 2]++; }); return n; };
  const c0 = counts(); const s0 = byStatus();
  g.docProps.setProperty('LINKED_MEETINGS', JSON.stringify({ v: 1, nextKey: 2, sources: [RECORD], sessionSources: {} }));
  g.update(); const between = counts(); g.update(); const c1 = counts();
  check('(the update that inserts TDocs leaves the summary to the next one: the one-update delay decided on 2026-11-27)', between, c0);
  check('the Disposition Summary after 87019 is linked: "Documents Not Yet Disposed" grows by its five reserved TDocs, the other counts stay, typed text stays',
    [c0, c1, c1[2] - c0[2], c1.reduce((a, b) => a + b, 0), g.body._children.some((x) => x.getType() !== 'TABLE' && x.getText() === 'Typed below the summary.')], [s0, byStatus(), 5, 36, true]);
}

// ---------------------------------------------------------------- J
console.log('J. What changed (ledger)');
{
  check('the take-out finds every change exactly once', BEFORE.problems, []);
  const names = (code) => (code.match(/^function ([A-Za-z0-9_$]+)\(/gm) || []).map((l) => l.slice(9, -1));
  const bodyOf = (code, name) => { const at = code.indexOf('\nfunction ' + name + '('); return code.slice(at, code.indexOf('\n}\n', at)); };
  const before = names(BEFORE.code);
  check('the new functions are those of the section', names(CODE).filter((n) => before.indexOf(n) === -1).sort(), RESILIENT_LIST_SECTION_FUNCTIONS.slice().sort());
  check('the changed functions', before.filter((n) => bodyOf(CODE, n) !== bodyOf(BEFORE.code, n)).sort(), RESILIENT_LIST_CHANGED_FUNCTIONS.slice().sort());
  const creator = creatorWithoutResilientList(CREATOR);
  check('ReportCreator.js: one change, in updateReportNow (with its notice)', [creator.problems, names(CREATOR).filter((n) => bodyOf(CREATOR, n) !== bodyOf(creator.code, n)), names(creator.code).filter((n) => names(CREATOR).indexOf(n) === -1)], [[], RESILIENT_LIST_CREATOR_CHANGED_FUNCTIONS, []]);
  check('untouched: the identity guard, the page parser, the workbook download, the linked identity and merge',
    ['evaluateTdocListIdentity_', 'assertTdocListIdentity_', 'tdocListAnchorFor_', 'chooseTdocListAnchor_', 'parsePortalTdocListPage_', 'portalTdocListPageRows_', 'downloadTdocListXlsx_',
      'assertLinkedSourceIdentity_', 'evaluateLinkedSourceIdentity_', 'mergeLinkedTdocGroups_', 'readPortalTdocListPageScope_'].filter((n) => bodyOf(CODE, n) !== bodyOf(BEFORE.code, n)), []);
  check('linkedMeetingPreview_(): one line, the agenda items of the report', bodyOf(CODE, 'linkedMeetingPreview_').replace('linkedReportItemsWithHeadings_(context, {})', "linkedReportAgendaItems_(store.getProperty('PARSED_AGENDA'), {})") === bodyOf(BEFORE.code, 'linkedMeetingPreview_'), true);
  check('the version: 2.33.0', /\* Version: 2\.33\.0 \(2026-12-20\)/.test(CODE), true);
}

console.log(failures ? `\n${failures} check(s) FAILED` : '\nAll resilient TDoc list checks passed.');
process.exit(failures ? 1 : 0);
