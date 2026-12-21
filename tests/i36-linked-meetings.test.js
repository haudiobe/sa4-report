/**
 * Issue #36 (Code.js 2.32.0, after T-2026.10.36): linked meetings for ad-hoc reports -- docs/ISSUE36_LINKED_MEETINGS.md.
 *
 * One AHG report over two Portal meeting IDs, across the year boundary: the report's own meeting (85916, agenda TDoc
 * S4aA260090, TDocs S4aA2691nn) and a linked one (90123, agenda TDoc S4aA270001, TDocs S4aA2700nn). These tests run the
 * REAL build, update and Close Report of tests/helpers/template-report.js; the fake Portal serves each meeting's list by
 * its meeting ID.
 *
 *   A.  backward compatibility: without LINKED_MEETINGS the run is that of T-2026.10.36, byte for byte
 *   B.  cross-year: the linked meeting's TDocs in the report, under the report's agenda; provenance
 *   C.  identity: a swapped list of either meeting is refused and changes nothing; the primary needs its own evidence
 *   D.  duplicates: a number in both lists stops the run until a source is chosen
 *   E.  agenda: no new heading from a linked list; explicit mapping or exclusion
 *   F.  a malformed configuration and a main meeting fail closed
 *   G.  Close Report: both lists; the Portal page fallback is not used
 *   H.  sessions tied to a meeting; revisions from a linked drafts folder
 *   I.  Linked Meetings…: preview (read only), accept with token and decisions, remove (blocked with TDocs)
 *   J.  pure rules
 *   K.  what changed in Code.js and ReportCreator.js
 *
 * Run: node tests/i36-linked-meetings.test.js
 */

const fs = require('fs');
const path = require('path');
const { loadCode, CODE_JS_PATH } = require('./helpers/load-code.js');
const { templateReport } = require('./helpers/template-report.js');
const { codeWithoutIssue36, creatorWithoutIssue36, I36_SECTION_START, I36_SECTION_FUNCTIONS, I36_CHANGED_FUNCTIONS } = require('./helpers/before-structure-fix.js');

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

const CODE = fs.readFileSync(CODE_JS_PATH, 'utf8').replace(/\r/g, '');
const CREATOR = fs.readFileSync(path.join(__dirname, '..', 'template', 'ReportCreator.js'), 'utf8').replace(/\r/g, '');
const PRIMARY_ID = '85916';
const LINKED_ID = '90123';
const LIST_URL = (mid) => 'https://portal.3gpp.org/ngppapp/GenerateDocumentList.aspx?meetingId=' + mid;
const a = (n) => 'S4aA2691' + String(n).padStart(2, '0');   // the report's own meeting
const b = (n) => 'S4aA2700' + String(n).padStart(2, '0');   // the linked meeting, after the year boundary
const t = (tdoc, agenda, extra) => Object.assign({ id: tdoc, agenda: agenda, status: 'available', uploaded: true }, extra || {});
const cellLink = (cell) => cell.editAsText().getLinkUrl(0) || '';
const snapshot = (body) => JSON.stringify(body._children.map((c) => (c.getType() === 'TABLE'
  ? ['T', Array.from({ length: c.getNumRows() }, (x, r) => Array.from({ length: c.getRow(r).getNumCells() }, (y, k) => [c.getRow(r).getCell(k).getText(), c.getRow(r).getCell(k)._dropdown ? c.getRow(r).getCell(k)._dropdown.optionId : null, cellLink(c.getRow(r).getCell(k))]))]
  : ['P', c.getHeading(), c.getText()])));
const props = (r) => JSON.stringify(Object.keys(r.docProps._store).sort().map((k) => [k, r.docProps._store[k]]));
/** The document properties without their clock values (two runs a moment apart). */
const propsNoClock = (r) => props(r).replace(/\\"ts\\":\d+/g, 'ts').replace(/\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(\.\d+)?Z/g, 'iso');
// The resilient TDoc list (T-2026.10.40): this fake serves no Portal page, so the read is reported as
// MEMBERSHIP NOT VERIFIED and kept in TDOC_LIST_SOURCE_STATUS (owner decisions D2, D3); the code taken out for the comparison has none.
// Only TDOC_LIST_SOURCE_STATUS is left out, and only when it holds nothing but unverified reads (no history, no snapshot is
// written by an unverified read: those keys stay in the comparison).
const propsNoResilientList = (r) => JSON.stringify(JSON.parse(propsNoClock(r)).filter((x) => {
  if (x[0] !== 'TDOC_LIST_SOURCE_STATUS') return true;
  try { const st = JSON.parse(r.docProps._store[x[0]]); return !(st.reads.length && st.reads.every((y) => y.verdict === 'unverified') && !st.notKept.length); } catch (e) { return true; }
}));
const headings = (r) => r.outline().filter((x) => x.indexOf('# ') === 0);
const record = (extra) => Object.assign({ key: 'L1', meetingId: LINKED_ID, name: 'Synthetic AHG call (continued)', startDate: '2027-01-12', endDate: '2027-01-12',
  tdocListUrl: LIST_URL(LINKED_ID), agendaTdoc: 'S4aA270001', anchor: null, ftpBase: '', revisionsUrl: '', agendaMap: {} }, extra || {});
const linkedConfig = (records, sessionSources) => JSON.stringify({ v: 1, sources: records, sessionSources: sessionSources || {} });

function withDialogs(r) {
  r.s.HtmlService = { createHtmlOutput: (html) => { const o = { setWidth: () => o, setHeight: () => o, getContent: () => html }; return o; } };
  r.ui.showModalDialog = (output, title) => { r.ui.alerts.push([title, r.logs[r.logs.length - 1], 'dialog']); };
  return r;
}

/**
 * Named ranges as Google Docs has them: tied to their element, gone when that element is no longer in the body (a cleared
 * body, a deleted paragraph). r.marks(): the names of the ranges that exist.
 */
const withMarks = (r) => {
  const doc = r.s.DocumentApp.getActiveDocument();
  const ranges = [];
  // (A range always holds an element in Google Docs, whose body is never empty; the fake body right after a clear is.)
  const alive = (x) => !!x.el && doc.getBody()._children.indexOf(x.el) !== -1;
  doc.getNamedRanges = (n) => ranges.filter((x) => x.name === n && alive(x));
  doc.addNamedRange = (n, range) => { const x = { name: n, el: range && range.el, remove: () => ranges.splice(ranges.indexOf(x), 1) }; ranges.push(x); return x; };
  doc.newRange = () => { const b = { el: null, addElement(e) { b.el = e; return b; }, build() { return { el: b.el }; } }; return b; };
  r.marks = () => ranges.filter(alive).map((x) => x.name);
  r.doc = doc;
  return r;
};

/**
 * A report of meeting 85916 whose fake Portal serves each meeting's list by its ID: `lists` { meetingId: { tdocs, agenda } }.
 * Built and updated once as a single-meeting report. `code`: another Code.js.
 */
function report(lists, options) {
  const o = options || {};
  const r = withDialogs(templateReport(Object.assign({ tdocs: lists[PRIMARY_ID].tdocs, tableSeparators: true, endParagraph: true }, o)));
  r.lists = lists;
  r.listReads = [];
  const fetch = r.s.UrlFetchApp.fetch;
  r.s.UrlFetchApp.fetch = (url, opt) => {
    const m = /GenerateDocumentList\.aspx\?meetingId=(\d+)/.exec(String(url));
    if (m) {
      r.listReads.push(m[1]);
      const list = r.lists[m[1]] || { tdocs: [], agenda: null };
      r.tdocs = list.tdocs;
      r.listAgenda = list.agenda;
    }
    return fetch(url, opt);
  };
  if (o.noBuild) return r;
  const built = r.build();
  if (!built.ok) throw new Error('build failed: ' + (built.error || built.message));
  const u = r.update();
  if (!u.success) throw new Error('update failed: ' + u.error);
  return r;
}
const PRIMARY = () => ({ tdocs: [t(a(1), '4.3'), t(a(2), '4.4'), t(a(3), '4.5')], agenda: 'S4aA260090' });
const LINKED = () => ({ tdocs: [t(b(2), '4.3'), t(b(3), '4.4'), t(b(4), '7.1'), t(b(5), '4.6')], agenda: 'S4aA270001' });

// ---------------------------------------------------------------- A
console.log('A. Backward compatibility');
{
  const released = codeWithoutIssue36(fs.readFileSync(CODE_JS_PATH, 'utf8'));
  check('the code without this layer is T-2026.10.36 (no problem taking it out)', released.problems, []);
  const now = report({ [PRIMARY_ID]: PRIMARY() });
  const before = report({ [PRIMARY_ID]: PRIMARY() }, { code: released.code });
  check('no LINKED_MEETINGS: build and update give the document of T-2026.10.36, byte for byte', snapshot(now.body) === snapshot(before.body), true);
  check('... and the same document properties (no provenance, no new key; clock values aside)', propsNoResilientList(now) === propsNoResilientList(before), true);
  check('... and the same list reads (one meeting)', [now.listReads, before.listReads], [before.listReads, now.listReads]);
  now.docProps.setProperty('LINKED_MEETINGS', '');
  check('an empty LINKED_MEETINGS is no linked meeting', now.exec(() => now.s.hasLinkedMeetings_()), false);
  const u = now.update();
  check('... the update is the single-meeting one', [u.success, now.docProps.getProperty('LINKED_TDOC_SOURCES')], [true, null]);
}

// ---------------------------------------------------------------- B, E
console.log('B/E. Cross-year TDocs under the report\'s agenda');
{
  const r = report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: LINKED() });
  const headsBefore = headings(r);
  r.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record({ agendaMap: { '4.6': '4.5' } })]));
  r.listReads.length = 0;
  const u = r.update();
  check('the update reads both lists, the linked one first', [u.success, r.listReads], [true, [LINKED_ID, PRIMARY_ID]]);
  check('S4aA26.. and S4aA27.. TDocs in one report', r.order().slice().sort(), [a(1), a(2), a(3), b(2), b(3), b(5)].sort());
  check('the linked TDocs are under the report\'s items (4.6 mapped to 4.5)', [r.field(b(2), 'Agenda Item') || r.outline().indexOf(b(2)) > r.outline().indexOf('# 4.3 Performance requirements')], [r.field(b(2), 'Agenda Item') || true]);
  const outline = r.outline();
  const under = (tdoc) => { const i = outline.indexOf(tdoc); for (let k = i; k >= 0; k--) if (outline[k].indexOf('# ') === 0) return outline[k]; return null; };
  check('... each under its heading', [under(b(2)), under(b(3)), under(b(5))].map((h) => (h || '').split(' ')[1]), ['4.3', '4.4', '4.5']);
  check('no heading created for 7.1 (not in the report) and none reordered', headings(r), headsBefore);
  check('7.1 is skipped and noted, not placed', [r.order().indexOf(b(4)), JSON.parse(r.docProps.getProperty('LINKED_TDOC_SOURCES')).skipped.map((s) => [s.tdoc, s.source, s.item, s.reason])],
    [-1, [[b(4), 'L1', '7.1', 'agenda item not in the report']]]);
  const prov = JSON.parse(r.docProps.getProperty('LINKED_TDOC_SOURCES')).tdocs;
  check('provenance: every placed TDoc of a linked meeting has its source; the report\'s own are not listed (9 KB per property)', [prov[a(1)], prov[b(2)], prov[b(5)], Object.keys(prov).length], [undefined, 'L1', 'L1', 3]);
  check('the primary anchor/agenda logic is unchanged: the primary keeps its agenda TDoc', r.docProps.getProperty('AGENDA_TDOC'), 'S4aA260090');
  // Exclude 4.6 instead: not placed on the next run, the TDoc already written stays (nothing is deleted by an update).
  const again = report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: LINKED() });
  again.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record({ agendaMap: { '4.6': 'exclude' } })]));
  again.update();
  check('an excluded item: its TDocs are not placed, and not stored as missing', [again.order().indexOf(b(5)), JSON.parse(again.docProps.getProperty('LINKED_TDOC_SOURCES')).skipped.filter((s) => s.tdoc === b(5)).length], [-1, 0]);
  // A future year and another family: nothing depends on the year or the prefix.
  const later = report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: { tdocs: [t('S4aA280011', '4.3'), t('S4aB270012', '4.4')], agenda: 'S4aA280001' } });
  later.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record({ agendaTdoc: 'S4aA280001' })]));
  check('another year and another family prefix are linked the same way', [later.update().success, later.order().indexOf('S4aA280011') !== -1, later.order().indexOf('S4aB270012') !== -1], [true, true, true]);
}

// ---------------------------------------------------------------- C
console.log('C. Identity of each list');
{
  const r = report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: LINKED() });
  r.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record()]));
  r.update();
  const doc = snapshot(r.body);
  const store = props(r);
  // The linked meeting's list is swapped for another meeting's (no row for S4aA270001) -- a TDoc of the report in it.
  r.lists[LINKED_ID] = { tdocs: [t(b(2), '4.3'), t('S4aA279999', '4.3')], agenda: null };
  const u = r.update();
  check('a swapped linked list: refused, "not updated", the reason names the linked meeting', [u.success, u.notUpdated, /no row for S4aA270001/.test(u.error), /linked meeting 90123/.test(u.error)], [false, true, true, true]);
  check('... the document and its properties identical', [snapshot(r.body) === doc, props(r) === store], [true, true]);
  r.lists[LINKED_ID] = LINKED();
  // The primary's list is swapped: refused as before.
  r.lists[PRIMARY_ID] = { tdocs: [t(a(1), '4.3'), t('S4aA269999', '4.4')], agenda: null };
  const u2 = r.update();
  check('a swapped primary list: refused, nothing changed', [u2.success, u2.notUpdated, /no row for S4aA260090/.test(u2.error), snapshot(r.body) === doc, props(r) === store], [false, true, true, true, true]);
  r.lists[PRIMARY_ID] = PRIMARY();
  check('both lists right again: the update goes on', r.update().success, true);
  // An anchor instead of an agenda TDoc for the linked meeting: its row must be in the list.
  r.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record({ agendaTdoc: '', anchor: { tdoc: b(3), acceptedAt: '2027-01-12T10:00:00Z' } })]));
  check('a linked meeting identified by its anchor: accepted while the anchor is in its list', r.update().success, true);
  r.lists[LINKED_ID] = { tdocs: [t(b(2), '4.3')], agenda: null };
  const u3 = r.update();
  check('... refused when the anchor is gone', [u3.success, /no row for S4aA270003, a TDoc of the list this meeting had before/.test(u3.error)], [false, true]);
  r.lists[LINKED_ID] = LINKED();
  // Linked mode needs the primary's own evidence: no agenda TDoc and no anchor -> refused (the report's tables are no evidence).
  const n = report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: LINKED() });
  // An agenda document that is not an identity TDoc (the setup accepts it; the identity guard does not).
  n.docProps.setProperty('AGENDA_TDOC', 'S4aA260090-manual');
  n.docProps.deleteProperty('TDOC_LIST_ANCHOR');
  n.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record()]));
  const before = snapshot(n.body);
  const u4 = n.update();
  check('the primary without agenda TDoc and anchor: refused in linked mode, no list read, nothing changed', [u4.success, u4.notUpdated, /neither an agenda TDoc nor an accepted TDoc list/.test(u4.error), snapshot(n.body) === before], [false, true, true, true]);
}

// ---------------------------------------------------------------- D
console.log('D. Duplicate TDoc numbers');
{
  const lists = { [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: { tdocs: [t(a(2), '4.4', { status: 'agreed' }), t(b(3), '4.4')], agenda: 'S4aA270001' } };
  const r = report(lists);
  r.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record()]));
  const doc = snapshot(r.body);
  const u = r.update();
  check('a number in both lists without a decision: refused, nothing changed', [u.success, u.notUpdated, /S4aA269102: primary\/L1/.test(u.error), snapshot(r.body) === doc], [false, true, true, true]);
  r.exec(() => r.s.decideLinkedDuplicates({ [a(2)]: 'primary' }));
  const u2 = r.update();
  const prov = JSON.parse(r.docProps.getProperty('LINKED_TDOC_SOURCES')).tdocs;
  check('decided for the primary: one table, from the primary', [u2.success, r.order().filter((x) => x === a(2)).length, prov[a(2)], prov[b(3)]], [true, 1, undefined, 'L1']);
  check('a decision for an unknown source is refused', (() => { try { r.exec(() => r.s.decideLinkedDuplicates({ [a(2)]: 'L9' })); return 'accepted'; } catch (e) { return /Unknown source L9/.test(e.message); } })(), true);
}

// ---------------------------------------------------------------- F
console.log('F. Fail closed');
{
  const r = report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: LINKED() });
  const doc = snapshot(r.body);
  ['{not json', JSON.stringify({ v: 2, sources: [] }), linkedConfig([record({ key: '2026' })]), linkedConfig([record(), record()]),
    linkedConfig([record({ agendaTdoc: '', anchor: null })]), linkedConfig([record({ tdocListUrl: 'http://example.invalid/x' })]), linkedConfig([record()], { s1: 'L7' })]
    .forEach((bad, i) => {
      r.docProps.setProperty('LINKED_MEETINGS', bad);
      r.listReads.length = 0;
      const u = r.update();
      check('malformed configuration ' + (i + 1) + ': refused before any list is read, nothing changed', [u.success, u.notUpdated, /^.*Linked meetings: LINKED_MEETINGS/.test(u.error), r.listReads.length, snapshot(r.body) === doc], [false, true, true, 0, true]);
    });
  r.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record()]));
  r.docProps.setProperty('MEETING_TYPE', 'main');
  const m = r.exec(() => { try { r.s.downloadAndGroupTdocs_(r.s.getReportConfig_(), undefined, {}, 'read'); return 'read'; } catch (e) { return e.message; } });
  check('a main-meeting report with LINKED_MEETINGS: refused (main meetings are a future extension)', /only ad-hoc reports can link meetings/.test(m), true);
}

// ---------------------------------------------------------------- G
console.log('G. Close Report');
{
  const r = report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: LINKED() });
  r.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record({ agendaMap: { '4.6': '4.5' } })]));
  r.update();
  r.user(() => [a(1), a(2), a(3), b(2), b(3), b(5)].forEach((x) => r.api.pick(x, 'noted')));
  const store = props(r);
  r.listReads.length = 0;
  const c = r.exec(() => r.s.closeReportCore_());
  check('Close Report checks against both lists (linked first)', [c.externalVerified, r.listReads], [true, [LINKED_ID, PRIMARY_ID]]);
  check('... and stores no provenance (a reader)', JSON.parse(props(r)).filter(([k]) => k === 'LINKED_TDOC_SOURCES')[0][1] === JSON.parse(store).filter(([k]) => k === 'LINKED_TDOC_SOURCES')[0][1], true);
  r.lists[LINKED_ID] = { tdocs: [t(b(2), '4.3')], agenda: null };
  const f = r.fetches.length;
  const c2 = r.exec(() => r.s.closeReportCore_());
  // 2.33.0 (resilient TDoc list): each meeting's own page is read with its list (the linked meeting's, by its own ID);
  // the Close Report fallback to the primary meeting's page (one meeting only) is still not tried.
  check('a linked list refused: not verified, and the Portal page (one meeting only) is not tried', [c2.externalVerified, r.fetches.slice(f).filter((x) => /TdocList\.aspx/.test(x) && x.indexOf('meetingId=' + LINKED_ID) === -1).length, /not used for a report with linked meetings/.test(c2.problems.join(' '))], [false, 0, true]);
}

// ---------------------------------------------------------------- H
console.log('H. Sessions and revisions');
{
  const loaded = loadCode({ documentProperties: { MEETING_TYPE: 'adhoc', LINKED_MEETINGS: linkedConfig([record()], { s1: 'primary', s2: 'L1' }) } });
  const s = loaded.sandbox;
  const sessions = [{ id: 's1', label: 'A01', date: '2026-12-15', start: '14:00', end: '16:00' }, { id: 's2', label: 'A02', date: '2027-01-12', start: '14:00', end: '16:00' }];
  const resolver = { sessions: sessions, clock: 'utc', uploaded: (td) => td.uploaded };
  const base = (td) => s.assignAdhocSession_(td.uploaded, sessions);
  const auto = s.linkedMeetingSessionAutomatic_(base, 'upload', resolver, null, undefined);
  const dec = { at: '2026-12-10T09:00:00' };
  check('a TDoc of the linked meeting uploaded in December: its automatic session is the linked meeting\'s (A02), not A01', [auto({ uploaded: dec, linkedSource: 'L1' }).sessionId, auto({ uploaded: dec }).sessionId, base({ uploaded: dec }).sessionId], ['s2', 's1', 's1']);
  check('a primary TDoc after its last session: none (the linked session is not its)', auto({ uploaded: { at: '2026-12-20T09:00:00' } }).reason, 'after-last');
  const plain = loadCode({ documentProperties: { MEETING_TYPE: 'adhoc' } }).sandbox;
  check('without linked meetings (or without tied sessions) the rule is the released one itself', [plain.linkedMeetingSessionAutomatic_(base, 'upload', resolver, null, undefined) === base,
    loadCode({ documentProperties: { MEETING_TYPE: 'adhoc', LINKED_MEETINGS: linkedConfig([record()]) } }).sandbox.linkedMeetingSessionAutomatic_(base, 'upload', resolver, null, undefined) === base], [true, true]);
  check('the reservation rule is filtered the same way', s.linkedMeetingSessionAutomatic_(base, 'reservation-6h', resolver, (w) => Date.parse(w + 'Z'), undefined)({ reserved: { at: '2026-12-10T09:00:00' }, linkedSource: 'L1' }).sessionId, 's2');

  // Revisions: the linked folder is read for the linked meeting's TDocs only.
  const rv = loadCode({ documentProperties: { MEETING_TYPE: 'adhoc', LINKED_MEETINGS: linkedConfig([record({ revisionsUrl: 'https://example.invalid/linked/Drafts/' })]),
    LINKED_TDOC_SOURCES: JSON.stringify({ v: 1, tdocs: { [a(1)]: 'primary', [b(2)]: 'L1' } }) } }).sandbox;
  const asked = [];
  rv.safeFetch_ = (cfg, url) => { asked.push(url); return { ok: true, code: 200, text: '<a href="' + b(2) + '_r01.zip">' + b(2) + '_r01.zip</a> <a href="' + a(1) + '_r01.zip">' + a(1) + '_r01.zip</a>' }; };
  const index = new Map();
  const added = rv.mergeLinkedRevisionAnchors_(index, 'https://example.invalid/primary/Drafts/', {}, undefined);
  check('a linked drafts folder: read once, its draft added for its own TDoc only (not for a primary TDoc)', [asked, added, index.has(b(2)), index.has(a(1)), (index.get(b(2)) || [])[0] && /linked\/Drafts\/S4aA270002_r01\.zip$/.test(index.get(b(2))[0].url)],
    [['https://example.invalid/linked/Drafts/'], 1, true, false, true]);
  asked.length = 0;
  check('the same folder as the primary\'s (an AHG series): not read twice', [rv.mergeLinkedRevisionAnchors_(new Map(), 'https://example.invalid/linked/Drafts', {}, undefined), asked.length], [0, 0]);
  rv.safeFetch_ = () => ({ ok: false, code: 403, text: '' });
  const logs = [];
  rv.Logger = { log: (m) => logs.push(String(m)) };
  check('a folder that cannot be read: logged, no failure', [rv.mergeLinkedRevisionAnchors_(new Map(), 'https://example.invalid/primary/', {}, undefined), logs.some((l) => /not readable \(HTTP 403\)/.test(l))], [0, true]);
}

// ---------------------------------------------------------------- I
console.log('I. Linked Meetings…: preview, accept, remove');
{
  const r = withMarks(report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: { tdocs: [t(a(2), '4.4'), t(b(3), '4.4'), t(b(4), '7.1')], agenda: 'S4aA270001' } }));
  r.s.LockService = { getDocumentLock: () => ({ tryLock: () => true, releaseLock: () => {} }) };
  const portal = { [LINKED_ID]: { meeting: { name: 'Synthetic AHG call (continued)', type: 'adhoc', startDate: '2027-01-12', endDate: '2027-01-12' }, sources: { ftpBase: 'https://example.invalid/Docs/', revisionsUrlCandidate: 'https://example.invalid/Inbox/Drafts/' }, documents: { agendaTdoc: 'S4aA270001', agendaAmbiguous: false } },
    '60780': { meeting: { name: 'SA4#138', type: 'main' }, sources: {}, documents: {} } };
  r.s.resolveMeetingById_ = (mid) => portal[mid] || { meeting: null, warnings: ['not found'] };
  r.s.validateRevisionsUrlCandidate_ = (u) => ({ ok: true, revisionsUrl: u });
  const doc = snapshot(r.body);
  const store = props(r);
  const p = r.exec(() => r.s.previewLinkedMeeting(LINKED_ID));
  check('preview: ok, the record it would add, counts and the number profile (year 27 and 26)', [p.ok, p.record.key, p.record.tdocListUrl, p.record.agendaTdoc, p.counts.tdocs, p.profile.years],
    [true, 'L1', LIST_URL(LINKED_ID), 'S4aA270001', 3, { 26: 1, 27: 2 }]);
  check('... the TDoc already in the report and the item the report does not have', [p.duplicates, p.unmapped], [[{ tdoc: a(2), now: 'primary' }], [{ item: '7.1', tdocs: 1 }]]);
  check('... read only: the document and its properties unchanged', [snapshot(r.body) === doc, props(r) === store], [true, true]);
  check('preview refuses the report\'s own meeting, a main meeting and a bad ID', [r.exec(() => r.s.previewLinkedMeeting(PRIMARY_ID)).error, r.exec(() => r.s.previewLinkedMeeting('60780')).error, r.exec(() => r.s.previewLinkedMeeting('x')).ok],
    ['Meeting 85916 is the report\'s own meeting.', 'Meeting 60780 (SA4#138) is not an ad-hoc meeting on the Portal.', false]);
  check('accept: a stale token is refused', r.exec(() => r.s.acceptLinkedMeeting(LINKED_ID, 'deadbeef', {})).error, 'The list or the report changed since the preview: preview again.');
  check('accept: the duplicate must be decided', /Choose the meeting of S4aA269102/.test(r.exec(() => r.s.acceptLinkedMeeting(LINKED_ID, p.token, {})).error), true);
  check('accept: the missing item must be mapped or excluded', /Map agenda item 7.1/.test(r.exec(() => r.s.acceptLinkedMeeting(LINKED_ID, p.token, { duplicates: { [a(2)]: 'primary' }, agendaMap: { '7.1': '9.9' } })).error), true);
  check('... nothing stored by the refusals', props(r) === store, true);
  check('accept: the background (CENTRAL) confirmation is required', /CENTRAL add-on/.test(r.exec(() => r.s.acceptLinkedMeeting(LINKED_ID, p.token, { duplicates: { [a(2)]: 'primary' }, agendaMap: { '7.1': 'exclude' } })).error), true);
  const ok = r.exec(() => r.s.acceptLinkedMeeting(LINKED_ID, p.token, { duplicates: { [a(2)]: 'primary' }, agendaMap: { '7.1': 'exclude' }, background: 'confirmed' }));
  const cfg = JSON.parse(r.docProps.getProperty('LINKED_MEETINGS'));
  check('accept: linked as L1 with its record, the decisions stored, the document untouched', [ok.ok, cfg.sources.map((x) => [x.key, x.meetingId, x.agendaTdoc, x.agendaMap, x.revisionsUrl]), JSON.parse(r.docProps.getProperty('LINKED_DUPLICATES')), snapshot(r.body) === doc],
    [true, [['L1', LINKED_ID, 'S4aA270001', { '7.1': 'exclude' }, 'https://example.invalid/Inbox/Drafts/']], { [a(2)]: 'primary' }, true]);
  check('accept marks the document for background runs', r.marks(), ['SA4_LINKED_MEETINGS']);
  check('preview again: already linked', r.exec(() => r.s.previewLinkedMeeting(LINKED_ID)).error, 'Meeting 90123 is already linked.');
  check('the next update adds its TDocs', [r.update().success, r.order().indexOf(b(3)) !== -1, r.order().filter((x) => x === a(2)).length], [true, true, 1]);
  const blocked = r.exec(() => r.s.removeLinkedMeeting('L1'));
  check('remove: refused while the meeting has TDocs in the report', [blocked.ok, /has 1 TDoc\(s\) in the report \(S4aA270003\)/.test(blocked.error), !!r.docProps.getProperty('LINKED_MEETINGS')], [false, true, true]);
  const data = r.exec(() => r.s.linkedMeetingsData());
  check('the dialog data: primary and L1 with their TDoc counts', [data.adhoc, data.primary.agendaTdoc, data.sources.map((x) => [x.key, x.tdocs])], [true, 'S4aA260090', [['L1', 1]]]);
  // A linked meeting with no TDoc in the report can be removed; its decisions go with it.
  const fresh = report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: LINKED() });
  fresh.s.LockService = r.s.LockService;
  fresh.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record()], {}));
  fresh.docProps.setProperty('LINKED_DUPLICATES', JSON.stringify({ [a(2)]: 'L1' }));
  const removed = fresh.exec(() => fresh.s.removeLinkedMeeting('L1'));
  check('remove without TDocs in the report: done, no source left (single-meeting again), its decisions gone, its key not reused', [removed.ok, JSON.parse(fresh.docProps.getProperty('LINKED_MEETINGS')).sources, fresh.exec(() => fresh.s.hasLinkedMeetings_()), fresh.docProps.getProperty('LINKED_DUPLICATES'), JSON.parse(fresh.docProps.getProperty('LINKED_MEETINGS')).nextKey], [true, [], false, '{}', 2]);
  const html = r.s.linkedMeetingsHtml_();
  check('the page escapes what it shows and calls only its seven functions (with the check and the duplicates choice)', [/function esc\(/.test(html), (html.match(/\.(linkedMeetingsData|previewLinkedMeeting|acceptLinkedMeeting|removeLinkedMeeting|setLinkedMeetingSessions|checkLinkedMeetings|decideLinkedDuplicates)\(/g) || []).length], [true, 7]);
  // An anchor taken on first use when the Portal names no agenda TDoc.
  portal[LINKED_ID].documents = { agendaTdoc: null };
  const fresh2 = report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: { tdocs: [t(b(9), '4.3', { uploaded: false }), t(b(7), '4.3')], agenda: null } });
  fresh2.s.resolveMeetingById_ = r.s.resolveMeetingById_;
  fresh2.s.validateRevisionsUrlCandidate_ = () => ({ ok: false, reason: 'HTTP 404' });
  const p2 = fresh2.exec(() => fresh2.s.previewLinkedMeeting(LINKED_ID));
  check('no agenda TDoc on the Portal: an anchor taken from the list (uploaded first), with a warning; the drafts folder not confirmed is a warning only',
    [p2.ok, p2.record.agendaTdoc, p2.record.anchor && p2.record.anchor.tdoc, p2.warnings.length, p2.record.revisionsUrl], [true, '', b(7), 2, '']);
}

// ---------------------------------------------------------------- L
console.log('L. Review findings (issue #36 review)');
{
  const lock = { getDocumentLock: () => ({ tryLock: () => true, releaseLock: () => {} }) };
  // 1. A number in two lists that appears after linking: the dialog's check names it, the choice settles it.
  const r = report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: LINKED() });
  r.s.LockService = lock;
  r.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record({ agendaMap: { '4.6': '4.5' } })]));
  check('linked and updated', r.update().success, true);
  r.lists[LINKED_ID].tdocs.push(t(a(3), '4.5'));
  const c = r.exec(() => r.s.checkLinkedMeetings());
  check('a number in both lists after linking: the check names it and its two meetings', [c.ok, c.undecided], [false, [{ tdoc: a(3), sources: ['primary', 'L1'] }]]);
  check('... the choice in the dialog settles it; the update goes on', [r.exec(() => r.s.decideLinkedDuplicates({ [a(3)]: 'primary' })).ok, r.exec(() => r.s.checkLinkedMeetings()).ok, r.update().success], [true, true, true]);
  // 2. A linked TDoc its list later moves to an item the report does not have: its table stays, so its meeting cannot be removed.
  r.lists[LINKED_ID].tdocs = r.lists[LINKED_ID].tdocs.map((x) => (x.id === b(2) ? Object.assign({}, x, { agenda: '9' }) : x));
  r.lists[LINKED_ID].tdocs = r.lists[LINKED_ID].tdocs.filter((x) => x.id !== b(3) && x.id !== b(5));
  check('the update skips it (no heading 9)', [r.update().success, r.order().indexOf(b(2)) !== -1, JSON.parse(r.docProps.getProperty('LINKED_TDOC_SOURCES')).tdocs[b(2)]], [true, true, 'L1']);
  const rm = r.exec(() => r.s.removeLinkedMeeting('L1'));
  check('... remove is still refused (provenance is cumulative)', [rm.ok, /S4aA270002/.test(rm.error || '')], [false, true]);
  // 3. A linked build whose primary has no agenda TDoc and no anchor: refused, and no anchor written.
  const n = report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: LINKED() });
  n.docProps.setProperty('AGENDA_TDOC', 'S4aA260090-manual');
  n.docProps.deleteProperty('TDOC_LIST_ANCHOR');
  n.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record()]));
  const doc = snapshot(n.body);
  const bld = n.build();
  check('a linked build without the primary\'s own evidence: refused, nothing changed, no anchor written', [bld.ok, snapshot(n.body) === doc, n.docProps.getProperty('TDOC_LIST_ANCHOR')], [false, true, null]);
  // 1 and 6: linking a second meeting compares with the first one's live list; a first-use anchor must tell the lists apart.
  const L2 = '90456';
  const m = report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: LINKED(), [L2]: { tdocs: [t(b(3), '4.4'), t('S4aA270050', '4.3')], agenda: 'S4aA270049' } });
  m.s.LockService = lock;
  m.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record({ agendaMap: { '4.6': '4.5' } })]));
  const portal = (mid, agendaTdoc) => ({ meeting: { name: 'Synthetic ' + mid, type: 'adhoc' }, sources: {}, documents: { agendaTdoc: agendaTdoc } });
  m.s.resolveMeetingById_ = (mid) => portal(mid, mid === L2 ? 'S4aA270049' : null);
  const p = m.exec(() => m.s.previewLinkedMeeting(L2));
  check('before any update: a number of the other linked meeting\'s live list is found (no provenance yet), and the key is L2', [p.ok, p.duplicates, p.record.key], [true, [{ tdoc: b(3), now: 'L1' }], 'L2']);
  // The Portal serves the primary's list under a new meeting ID without an agenda TDoc: refused, no anchor taken.
  m.lists['90789'] = { tdocs: PRIMARY().tdocs.concat([t('S4aA279001', '4.3')]), agenda: null };
  const q = m.exec(() => m.s.previewLinkedMeeting('90789'));
  check('first use on a list that is mostly the report\'s own: refused (it may be another meeting\'s list)', [q.ok, /cannot be told apart/.test(q.error)], [false, true]);
  m.lists['90789'] = { tdocs: [t(a(1), '4.3'), t('S4aA279001', '4.3'), t('S4aA279002', '4.3')], agenda: null };
  const q2 = m.exec(() => m.s.previewLinkedMeeting('90789'));
  check('first use: the anchor is a TDoc only this list has (not the lower S4aA269101 of the report)', [q2.ok, q2.record.anchor.tdoc], [true, 'S4aA279001']);
  // A list that cannot be read for the comparison: preview says so, accept refuses.
  m.lists[LINKED_ID] = { tdocs: [t(b(2), '4.3')], agenda: null };
  const p3 = m.exec(() => m.s.previewLinkedMeeting(L2));
  check('a linked list that cannot be compared: the preview is incomplete and the link refused', [p3.incomplete, m.exec(() => m.s.acceptLinkedMeeting(L2, p3.token, { duplicates: {}, agendaMap: {} })).ok], [true, false]);
  // 10. The older web import refuses a report with linked meetings.
  check('Import TDoc tables from the web (one list) refuses a linked report', /use Update Report Now/.test(m.exec(() => { try { m.s.downloadAndProcessFromWeb(); return ''; } catch (e) { return e.message; } })), true);
}
{
  // 4. Tying sessions keeps the session each TDoc has now.
  const session = (id, date) => ({ id: id, label: '', date: date, start: '14:00', end: '16:00' });
  const sessions = JSON.stringify({ v: 1, nextId: 3, sessions: [session('s1', '2026-12-15'), session('s2', '2027-01-12')] });
  const up = (x, at) => Object.assign(x, { uploadedAt: at });
  const lists = { [PRIMARY_ID]: { tdocs: [up(t(a(1), '4.3'), '2026-12-10 09:00:00')], agenda: 'S4aA260090' }, [LINKED_ID]: { tdocs: [up(t(b(2), '4.3'), '2026-12-11 09:00:00'), up(t(b(3), '4.4'), '2027-01-05 09:00:00')], agenda: 'S4aA270001' } };
  // The upload times on the sessions' clock (no meeting zone in this synthetic report).
  const r = report(lists, { props: { ADHOC_SESSIONS: sessions, ADHOC_TDOC_SESSIONS: JSON.stringify({ v: 1, clock: 'session', add: {}, set: {} }) } });
  r.s.LockService = { getDocumentLock: () => ({ tryLock: () => true, releaseLock: () => {} }) };
  r.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record()]));
  r.update();
  const res = () => r.exec(() => { const v = r.s.makeAdhocTdocSessionResolver_(null); const all = r.s.flattenTdocGroups_(r.s.downloadAndGroupTdocs_(r.s.getReportConfig_(), null)); const o = {}; all.forEach((td) => { o[r.s.tdocNumberOf_(td)] = v.registered(td); }); return o; });
  check('before the ties: the December upload of the linked meeting is in A01', res(), { [a(1)]: ['s1'], [b(2)]: ['s1'], [b(3)]: ['s2'] });
  const saved = r.exec(() => r.s.setLinkedMeetingSessions({ s1: 'primary', s2: 'L1' }));
  check('tying the sessions: the TDoc that would move keeps A01, as a manual assignment; nothing else changes', [saved.ok, saved.kept, res()], [true, [b(2)], { [a(1)]: ['s1'], [b(2)]: ['s1'], [b(3)]: ['s2'] }]);
  lists[LINKED_ID].tdocs.push(up(t(b(4), '4.3'), '2026-12-12 09:00:00'));
  check('... a TDoc of the linked meeting added later gets the linked meeting\'s session', res()[b(4)], ['s2']);
}

// ---------------------------------------------------------------- M
console.log('M. Owner review: CENTRAL fails closed; skipped TDocs visible and actionable; an unreachable list');
const describeUpdate = (() => {
  const f = CREATOR.match(/function describeUpdateReportNowFailure_\(result\) \{[\s\S]*?\n\}\n/)[0];
  return new Function(f + '\nreturn describeUpdateReportNowFailure_;')();
})();
{
  const lock = { getDocumentLock: () => ({ tryLock: () => true, releaseLock: () => {} }) };
  const r = withMarks(report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: LINKED() }));
  r.s.LockService = lock;
  r.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record()]));
  const u = r.update();
  check('an update of a linked report marks the document (for background runs)', [u.success, r.marks()], [true, ['SA4_LINKED_MEETINGS']]);
  // CENTRAL: the background run of this document.
  const ctx = () => ({ documentId: 'REPORTdoc000000000000000000000000000000000', mode: 'addon-background', document: r.doc });
  const calls = [];
  r.s.getRegisteredReportDocument_ = () => ({ enabled: true });
  r.s.updateRegisteredReportDocument_ = () => { calls.push('lastRunAt'); return {}; };
  const realCore = r.s.continuousUpdateCore_;
  r.s.continuousUpdateCore_ = (c) => { calls.push('core'); return { success: true }; };
  const doc = snapshot(r.body);
  const store = props(r);
  const bg = (() => { try { r.s.continuousUpdateForDocument_('REPORTdoc000000000000000000000000000000000'); return 'ran'; } catch (e) { return e.message; } })();
  check('CENTRAL background update of a linked report: refused with the reason and what to do, before the update starts, nothing written, lastRunAt not advanced',
    [/A background update by the CENTRAL add-on would read only one of their TDoc lists, so it is refused and nothing was changed/.test(bg), /Automatic Updates/.test(bg), calls, snapshot(r.body) === doc, props(r) === store], [true, true, [], true, true]);
  r.s.continuousUpdateCore_ = realCore;
  const f = r.fetches.length;
  check('... and any list read of a background run is refused too (no download)', [(() => { try { r.s.downloadAndGroupTdocs_(r.s.getReportConfig_(), ctx()); return 'read'; } catch (e) { return e.linkedMeetings === true; } })(), r.fetches.length - f], [true, 0]);
  // Without the mark (a single-meeting report) the background run goes on as before.
  const single = withMarks(report({ [PRIMARY_ID]: PRIMARY() }));
  const ran = [];
  single.s.getRegisteredReportDocument_ = () => ({ enabled: true });
  single.s.updateRegisteredReportDocument_ = () => ({});
  single.s.continuousUpdateCore_ = () => { ran.push('core'); return { success: true }; };
  single.s.continuousUpdateForDocument_('REPORTdoc000000000000000000000000000000000');
  check('a single-meeting report: the background run is unchanged', ran, ['core']);
  check('a linked configuration in the central state is refused as well (not an adoption key today: a second line only)', (() => { single.s.getReportStateStore_(ctx()).setProperty('LINKED_MEETINGS', linkedConfig([record()])); try { single.s.assertLinkedMeetingsNotInBackground_({ documentId: 'REPORTdoc000000000000000000000000000000000', mode: 'addon-background', document: single.doc }); return 'passed'; } catch (e) { return e.linkedMeetings; } })(), true);
  check('interactive and bound runs are not refused', [(() => { r.s.assertLinkedMeetingsNotInBackground_(undefined); r.s.assertLinkedMeetingsNotInBackground_({ mode: 'addon-interactive' }); return 'ok'; })()], ['ok']);
  // Skipped TDocs: the update is not complete, and says which; the status shows them first; the dialog places them.
  const k = withMarks(report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: LINKED() }));
  k.s.LockService = lock;
  k.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record({ agendaMap: { '4.6': 'exclude' } })]));
  const ku = k.update();
  check('an update that skipped TDocs returns them (not those excluded on purpose)', [ku.success, ku.linkedSkipped], [true, [{ tdoc: b(4), source: 'L1', item: '7.1', reason: 'agenda item not in the report' }]]);
  const message = describeUpdate(ku);
  check('Update Report Now does not call it complete: count, identifiers, where to act', [/^The report was updated, but 1 TDoc of linked meetings was NOT placed/.test(message), /S4aA270004 \(L1, agenda item 7\.1\)/.test(message), /Linked Meetings…/.test(message)], [true, true, true]);
  check('Update Report Now without skipped TDocs: unchanged (complete)', describeUpdate({ success: true }), '');
  const lines = k.exec(() => k.s.linkedSkippedStatusLines_(null)).join('\n');
  check('Report Status Summary: the warning first, with the TDocs and Linked Meetings…', [/LINKED MEETINGS: 1 TDoc\(s\) NOT in the report/.test(lines), /S4aA270004 \(L1, agenda item 7\.1\)/.test(lines), /not complete/.test(lines)], [true, true, true]);
  const status = (() => { let shown = ''; k.ui.alert = (...x) => { shown += x.join(' '); return 'OK'; }; k.s.HtmlService = { createHtmlOutput: (h) => { shown += h; const o = { setWidth: () => o, setHeight: () => o }; return o; } }; k.ui.showModalDialog = () => {}; k.exec(() => k.s.analyzeReportStatus()); return shown; })();
  check('... in the summary itself', /LINKED MEETINGS: 1 TDoc\(s\) NOT in the report/.test(status), true);
  const data = k.exec(() => k.s.linkedMeetingsData());
  check('the dialog has them, with the report\'s items to choose from', [data.skipped.map((x) => x.tdoc), data.reportItems.indexOf('4.3') !== -1], [[b(4)], true]);
  check('placing them: an item the report does not have is refused', /not in the report/.test(k.exec(() => k.s.mapLinkedAgendaItems({ L1: { '7.1': '9.9' } })).error), true);
  const before = headings(k);
  check('placing them under 4.3: the next update writes them there, no heading created, the warning gone', [k.exec(() => k.s.mapLinkedAgendaItems({ L1: { '7.1': '4.3' } })).ok, k.update().linkedSkipped, k.order().indexOf(b(4)) !== -1, headings(k), k.exec(() => k.s.linkedSkippedStatusLines_(null))], [true, undefined, true, before, []]);
  // A linked list that cannot be reached: named, nothing changed; Close Report NOT VERIFIED.
  const fetch = k.s.UrlFetchApp.fetch;
  k.s.UrlFetchApp.fetch = (url, o) => { if (/meetingId=90123/.test(String(url))) throw new Error('Address unavailable'); return fetch(url, o); };
  const d2 = snapshot(k.body);
  const p2 = props(k);
  const uu = k.update();
  check('a linked list unreachable: the update is refused, names the meeting, writes nothing', [uu.success, uu.notUpdated, /TDoc list of linked meeting 90123 \(L1\) could not be read/.test(uu.error), snapshot(k.body) === d2, props(k) === p2], [false, true, true, true, true]);
  const cr = k.exec(() => k.s.closeReportCore_());
  check('... Close Report: NOT VERIFIED, with the meeting named', [cr.ready, cr.externalVerified, /linked meeting 90123/.test(cr.problems.join(' '))], [false, false, true]);
  k.s.UrlFetchApp.fetch = fetch;
  // The mark goes with the last linked meeting.
  const m = withMarks(report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: LINKED() }));
  m.s.LockService = lock;
  m.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record()]));
  m.exec(() => m.s.setLinkedMeetingsMarker_(true, null));
  check('removing the last linked meeting removes the mark', [m.exec(() => m.s.removeLinkedMeeting('L1')).ok, m.marks()], [true, []]);
}

// ---------------------------------------------------------------- N
console.log('N. Second review: the mark survives a build, fails closed, follows the configuration; messages; the banner');
{
  const lock = { getDocumentLock: () => ({ tryLock: () => true, releaseLock: () => {} }) };
  const background = (r) => {
    const calls = [];
    r.s.getRegisteredReportDocument_ = () => ({ enabled: true });
    r.s.updateRegisteredReportDocument_ = () => { calls.push('lastRunAt'); return {}; };
    r.s.continuousUpdateCore_ = () => { calls.push('core'); return { success: true }; };
    let outcome;
    try { r.s.continuousUpdateForDocument_('REPORTdoc000000000000000000000000000000000'); outcome = 'ran'; } catch (e) { outcome = e.linkedMeetings ? 'refused' : 'error: ' + e.message; }
    return [outcome, calls];
  };
  // Build from Scratch clears the body, and with it the mark: it is set again once the body is written.
  const r = withMarks(report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: LINKED() }));
  r.s.LockService = lock;
  r.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record()]));
  r.update();
  check('the update marked the document', r.marks(), ['SA4_LINKED_MEETINGS']);
  const built = r.build();
  check('Build from Scratch of a linked report: the mark is there afterwards (the cleared body took the old one)', [built.ok, r.marks()], [true, ['SA4_LINKED_MEETINGS']]);
  check('... and the build result names the TDocs not placed', /2 TDoc\(s\) of linked meetings were NOT placed .*S4aA270004 \(L1, 7\.1\).*Linked Meetings…/.test(built.phases[0].detail), true);
  // The title paragraph deleted by hand: the mark is gone until the report's own next update sets it again.
  r.body._children.splice(0, 1);
  check('the paragraph of the mark deleted: no mark', r.marks(), []);
  check('... Report Status Summary says so', /LINKED MEETINGS: the document mark is missing \(a safeguard/.test(r.exec(() => r.s.linkedSkippedStatusLines_(null)).join('\n')), true);
  check('... the next own update sets it again', [r.update().success, r.marks()], [true, ['SA4_LINKED_MEETINGS']]);
  // A mark that cannot be read: the background run is refused (fail closed), the core never starts.
  const unreadable = withMarks(report({ [PRIMARY_ID]: PRIMARY() }));
  unreadable.doc.getNamedRanges = () => { throw new Error('Service unavailable: Docs'); };
  check('background run, the mark cannot be read: refused, the update never starts, lastRunAt not advanced', background(unreadable), ['refused', []]);
  check('... and its message says why', (() => { try { unreadable.s.assertLinkedMeetingsNotInBackground_({ documentId: 'x', mode: 'addon-background', document: unreadable.doc }); return ''; } catch (e) { return /could not be read \(Service unavailable: Docs\)/.test(e.message); } })(), true);
  // Accept: refused when the mark cannot be set; nothing stored.
  const a2 = withMarks(report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: LINKED() }));
  a2.s.LockService = lock;
  a2.s.resolveMeetingById_ = () => ({ meeting: { name: 'Synthetic AHG call (continued)', type: 'adhoc', startDate: '2027-01-12', endDate: '2027-01-12' }, sources: { ftpBase: 'https://example.invalid/Docs/' }, documents: { agendaTdoc: 'S4aA270001', agendaAmbiguous: false } });
  a2.s.validateRevisionsUrlCandidate_ = (u) => ({ ok: true, revisionsUrl: u });
  const pv = a2.exec(() => a2.s.previewLinkedMeeting(LINKED_ID));
  a2.doc.addNamedRange = () => { throw new Error('Too many named ranges'); };
  const store = props(a2);
  const refused = a2.exec(() => a2.s.acceptLinkedMeeting(LINKED_ID, pv.token, { agendaMap: { '7.1': 'exclude', '4.6': 'exclude' }, background: 'confirmed' }));
  check('accept: the mark cannot be set, so the meeting is not linked and nothing is stored', [pv.ok, refused.ok, /could not be set, so the meeting was not linked/.test(refused.error), props(a2) === store], [true, false, true, true]);
  // A copy of a linked report keeps the named range but not the properties: its own update removes the stale mark.
  const copy = withMarks(report({ [PRIMARY_ID]: PRIMARY() }));
  copy.exec(() => copy.s.setLinkedMeetingsMarker_(true, null));
  check('a copy: the stale mark would refuse CENTRAL', background(copy)[0], 'refused');
  const copy2 = withMarks(report({ [PRIMARY_ID]: PRIMARY() }));
  copy2.exec(() => copy2.s.setLinkedMeetingsMarker_(true, null));
  check('... its own update removes it (no linked meetings), and CENTRAL runs again', [copy2.update().success, copy2.marks(), background(copy2)], [true, [], ['ran', ['core', 'lastRunAt']]]);
  // "Enable Automatic Updates" of the add-on on a linked report: refused, nothing adopted or registered.
  const en = withMarks(report({ [PRIMARY_ID]: PRIMARY() }));
  en.exec(() => en.s.setLinkedMeetingsMarker_(true, null));
  const steps = [];
  en.s.withAddonScriptLock_ = (f) => f();
  en.s.adoptReportDocumentForAddon_ = () => { steps.push('adopt'); return { verified: true, mismatches: [] }; };
  en.s.registerReportDocument_ = () => { steps.push('register'); return {}; };
  en.s.ensureAddonSchedulerTrigger_ = () => { steps.push('trigger'); return {}; };
  const shown = [];
  en.ui.alert = (...x) => { shown.push(x[0] + ': ' + x[1]); return 'OK'; };
  en.exec(() => en.s.enableAutomaticUpdatesForAddon());
  check('Enable Automatic Updates (add-on) on a linked report: refused with the reason, nothing adopted or registered', [steps, shown.length === 1 && /linked meetings .*not registered/.test(shown[0])], [[], true]);
  check('... a single-meeting report: no refusal text', withMarks(report({ [PRIMARY_ID]: PRIMARY() })).s.linkedMeetingsAddonRefusal_(undefined), '');
  // Update Report Now: the TDocs not placed are also named when other parts failed or were left to the next update.
  const sk = [{ tdoc: b(4), source: 'L1', item: '7.1', reason: 'agenda item not in the report' }];
  const inc = describeUpdate({ success: true, incomplete: ['Revisions'], linkedSkipped: sk });
  const fail = describeUpdate({ success: true, collectorFailures: [{ step: 'abstracts', error: 'x' }], linkedSkipped: sk });
  check('Update Report Now: left to the next update AND not placed -- both said', [/updated only in part/.test(inc), /S4aA270004 \(L1, agenda item 7\.1\)/.test(inc), /S4aA270004/.test(fail)], [true, true, true]);
  check('... the total, not the stored ones, is counted', /^The report was updated, but 45 TDocs of linked meetings were NOT placed/.test(describeUpdate({ success: true, linkedSkipped: sk, linkedSkippedTotal: 45 })), true);
  check('... a mark that could not be set is said', /could not be set/.test(describeUpdate({ success: true, linkedMarkMissing: true })), true);
  check('... a refused update is unchanged', describeUpdate({ success: false, notUpdated: true, error: 'x' }), 'The report was not updated: x');
  // The banner after Save: an item mapped or excluded is no longer listed, before the next update.
  const k = withMarks(report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: LINKED() }));
  k.s.LockService = lock;
  k.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record({ agendaMap: { '4.6': 'exclude' } })]));
  k.update();
  check('before Save: 7.1 is in the banner', k.exec(() => k.s.linkedMeetingsData()).skipped.map((x) => x.item), ['7.1']);
  k.exec(() => k.s.mapLinkedAgendaItems({ L1: { '7.1': 'exclude' } }));
  check('after Save (no update yet): the banner and the status no longer list it', [k.exec(() => k.s.linkedMeetingsData()).skipped, k.exec(() => k.s.linkedSkippedStatusLines_(null))], [[], []]);
  check('a target named like an object property is refused', [/not in the report/.test(k.exec(() => k.s.mapLinkedAgendaItems({ L1: { '7.1': 'toString' } })).error), /not in the report/.test(k.exec(() => k.s.mapLinkedAgendaItems({ L1: { '7.1': 'constructor' } })).error)], [true, true]);
  // Many TDocs not placed: at most 40 stored, the total kept; the property stays far below 9 KB.
  const many = Array.from({ length: 45 }, (x, i) => t('S4aA27' + String(100 + i).padStart(4, '0'), '7.1'));
  const big = withMarks(report({ [PRIMARY_ID]: PRIMARY(), [LINKED_ID]: { tdocs: [t(b(2), '4.3')].concat(many), agenda: 'S4aA270001' } }));
  big.s.LockService = lock;
  big.docProps.setProperty('LINKED_MEETINGS', linkedConfig([record()]));
  const bu = big.update();
  const stored = JSON.parse(big.docProps.getProperty('LINKED_TDOC_SOURCES'));
  check('45 TDocs not placed: 40 stored, the total 45 returned and shown', [bu.linkedSkipped.length, bu.linkedSkippedTotal, stored.skipped.length, stored.skippedTotal, /45 TDoc\(s\) NOT in the report/.test(big.exec(() => big.s.linkedSkippedStatusLines_(null)).join(''))], [40, 45, 40, 45, true]);
}

// ---------------------------------------------------------------- J
console.log('J. Pure rules');
{
  const s = loadCode({}).sandbox;
  const e = (tdoc, extra) => Object.assign({ row: [tdoc], tdocCol: 0 }, extra || {});
  const m = s.mergeLinkedTdocGroups_({ '4.3': { tdocs: [e(a(1))] } }, [{ key: 'L1', groups: { '4.3': { tdocs: [e(b(1))] }, '9': { tdocs: [e(b(2))] } }, agendaMap: {} }], { '4.3': true }, {});
  check('merge: placed, tagged, skipped', [m.ok, m.groups['4.3'].tdocs.map((x) => [s.tdocNumberOf_(x), x.linkedSource || '']), m.skipped.map((x) => x.tdoc)], [true, [[a(1), ''], [b(1), 'L1']], [b(2)]]);
  const d = s.mergeLinkedTdocGroups_({ '4.3': { tdocs: [e(a(1))] } }, [{ key: 'L1', groups: { '4.3': { tdocs: [e(a(1))] } }, agendaMap: {} }], { '4.3': true }, {});
  check('merge: an undecided duplicate is not ok', [d.ok, d.undecided], [false, [{ tdoc: a(1), sources: ['primary', 'L1'] }]]);
  check('parse: absent is ok and empty; keys never from a year', [s.parseLinkedMeetings_(null).ok, s.parseLinkedMeetings_(linkedConfig([record({ key: 'L26' })])).ok, s.parseLinkedMeetings_(linkedConfig([record({ key: '27' })])).ok], [true, true, false]);
  check('identity of a linked list: agenda TDoc, else anchor; never the report', [
    s.evaluateLinkedSourceIdentity_([['TDoc'], ['S4aA270001']], record(), false).via,
    s.evaluateLinkedSourceIdentity_([['TDoc'], [b(3)]], record({ agendaTdoc: '', anchor: { tdoc: b(3) } }), false).via,
    s.evaluateLinkedSourceIdentity_([['TDoc'], [b(3)]], record({ agendaTdoc: '', anchor: null }), false).ok], ['agenda', 'anchor', false]);
}

// ---------------------------------------------------------------- K
console.log('K. What changed');
{
  // 2.33.0: the RESILIENT TDOC LIST section follows this one; the section ends at its own END line.
  const section = CODE.slice(CODE.indexOf(I36_SECTION_START), CODE.indexOf('// END OF ISSUE 36', CODE.indexOf(I36_SECTION_START)));
  const declared = [...section.matchAll(/^function ([A-Za-z0-9_$]+)\(/gm)].map((x) => x[1]);
  check('the section: these functions, nothing else', declared, I36_SECTION_FUNCTIONS);
  check('the section has no year or TDoc prefix in its code (nothing inferred from them)', section.split('\n').filter((l) => !/^\s*(\/\/|\*)/.test(l)).filter((l) => /\b20(2|3)\d\b|S4a[A-Z]2\d/.test(l)), []);
  check('the hooks are in these released functions only', I36_CHANGED_FUNCTIONS, ['downloadAndGroupTdocs_', 'issue28SessionResolver_', 'updateRevisions_', 'updateRevisionsFast_', 'readPortalTdocListPageScope_', 'downloadAndProcessFromWeb', 'previewAdhocSessionRule', 'continuousUpdateForDocument_', 'continuousUpdateCore_', 'analyzeReportStatus', 'buildSkeletonWithTdocTables', 'enableAutomaticUpdatesForAddon']);
  check('ReportCreator.js: one menu item in the ad-hoc submenu, nothing else', [creatorWithoutIssue36(CREATOR).problems, (CREATOR.match(/openLinkedMeetings/g) || []).length], [[], 1]);
  check('the identity of the report\'s own list is still assertTdocListIdentity_() (unchanged)', /else assertTdocListIdentity_\(data, cfg, context, book\.unverified && use === 'update' \? 'read' : use\);/.test(CODE), true);
}

console.log(failures ? '\n' + failures + ' check(s) FAILED' : '\nall checks passed');
process.exit(failures ? 1 : 0);
