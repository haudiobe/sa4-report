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
    AGENDA_CSV_URL: 'https://ftp.3gpp.org/TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_MBS/Agenda/agenda.csv', MEETING_NAME: 'SA4-e (AH) MBS SWG post 138/1' }, o.props || {}), agenda: o.agenda || MBS_AGENDA, tableSeparators: true, endParagraph: true, code: o.code });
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
  check('... the properties too, but for the snapshot of 86172 (nothing else; no status)', extra, ['TDOC_LIST_SNAPSHOT_86172', 'TDOC_LIST_SNAPSHOT_86172_a1']);
  const snap = now.exec(() => now.s.readTdocListSnapshot_(now.s.getReportStateStore_(null), '86172'));
  const first = snap.tdocs.S4aI260080;
  check('the snapshot: 47 TDocs; S4aI260080 with its contact, upload and reservation time from the workbook', [Object.keys(snap.tdocs).length, !!first.c, first.u, first.r], [47, true, 'T2026-09-28T23:35:31', 'T2026-09-28T16:12:28']);
  check('Update Report Now says nothing more', [u.tdocListSources === undefined, describe(u)], [true, '']);
  check('with TDOC_LIST_SOURCE_MODE=excel: no page read (the T-2026.10.39 path)', (() => {
    const x = control(); x.docProps.setProperty('TDOC_LIST_SOURCE_MODE', 'excel'); x.build(); x.update(); return [x.portal.reads.filter((s) => s.indexOf('page') === 0), snapshot(x.body) === snapshot(before.body)];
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
  check('Update Report Now: "The report was updated, but ..."', /^The report was updated, but the TDocs of meeting 87018 were taken from the Portal's TDoc list page/.test(describe(u)), true);
  const doc = snapshot(r.body);
  const again = r.update();
  check('a second update changes nothing (idempotent)', [again.success, snapshot(r.body) === doc], [true, true]);
  // A wrong page (a page of another meeting) is refused by the same guard.
  const swapped = live(); swapped.build(); swapped.portal.pages['87018'] = PAGE['87019'];
  const d2 = snapshot(swapped.body);
  const s2 = swapped.update();
  check('a page of another meeting (87019\'s for 87018) is refused by the identity guard, nothing changed', [s2.success, s2.notUpdated, /no row for S4aI260127/.test(s2.error), snapshot(swapped.body) === d2], [false, true, true, true]);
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
  // A linked list that is wrong (87018's page for 87019) is refused, and nothing is written.
  const docNow = snapshot(r.body); const propsNow = props(r);
  r.portal.pages['87019'] = PAGE['87018'];
  const bad = r.update();
  check('a wrong linked page is refused by the linked identity (anchor S4aI270001), nothing changed', [bad.success, bad.notUpdated, /S4aI270001/.test(bad.error), snapshot(r.body) === docNow, props(r) === propsNow], [false, true, true, true, true]);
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
  const parsed = { rows: [{ tdoc: 'S4aI260127' }, { tdoc: 'S4aI260128' }] };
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
  const pageRows = parsed.rows.map((x) => [x.tdoc, 't', '1']);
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
  excel.build();
  check('the excel mode: an update or a build removes a status left from the verified mode; no page read', [keys(excel, /^TDOC_LIST_SOURCE_STATUS$/), excel.portal.reads.filter((x) => /^page/.test(x))], [[], []]);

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
  check('ReportCreator.js: one change, in describeUpdateReportNowFailure_', [creator.problems, names(CREATOR).filter((n) => bodyOf(CREATOR, n) !== bodyOf(creator.code, n))], [[], RESILIENT_LIST_CREATOR_CHANGED_FUNCTIONS]);
  check('untouched: the identity guard, the page parser, the workbook download, the linked identity and merge',
    ['evaluateTdocListIdentity_', 'assertTdocListIdentity_', 'tdocListAnchorFor_', 'chooseTdocListAnchor_', 'parsePortalTdocListPage_', 'portalTdocListPageRows_', 'downloadTdocListXlsx_',
      'assertLinkedSourceIdentity_', 'evaluateLinkedSourceIdentity_', 'mergeLinkedTdocGroups_', 'linkedMeetingPreview_', 'readPortalTdocListPageScope_'].filter((n) => bodyOf(CODE, n) !== bodyOf(BEFORE.code, n)), []);
  check('the version: 2.33.0', /\* Version: 2\.33\.0 \(2026-12-20\)/.test(CODE), true);
}

console.log(failures ? `\n${failures} check(s) FAILED` : '\nAll resilient TDoc list checks passed.');
process.exit(failures ? 1 : 0);
