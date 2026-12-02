/**
 * Issue #28 phase A (PR #29, release candidate 2.28.0): focused tests on the REAL TDoc list of SA4#138 (meeting 60780),
 * frozen in tests/fixtures/tdoc-list-60780/ (see its README). Instead of another full run on a real document, the REAL
 * Build Report from Scratch and the REAL update (tests/helpers/template-report.js) run against a fake document and a
 * fake Docs API, given the whole real list as Sheet.getDataRange().getValues() gives it: 616 TDocs, all 36 columns, the
 * real titles and statuses, "Revised to" with two numbers, revisions of TDocs of an ad-hoc meeting, reservation dates
 * as text, Uploaded as a date, the TDoc number linked when uploaded. The report is the MBS report of SA4#138: it places
 * the 70 TDocs of agenda items 8.4-8.9 (45 revised, 12 agreed, 6 noted, 5 merged, 2 withdrawn).
 *
 *   0. the fixture is the frozen one (SHA-256), else nothing runs.
 *   1. the TDoc-list identity guards on the whole real list: the anchor S4-261871 (meeting 60780, the list URL) accepted;
 *      an anchor of another meeting ID or list URL not used; the list without the anchor's row refused; a report whose
 *      TDoc tables are not in the list refused -- pure, and through a real update (nothing changed when refused).
 *   2. build, update, update: the second update changes nothing (document, Docs API document, state).
 *   3. a title changed in the list after the reservation: written once, link kept, typed Minutes/Disposition untouched,
 *      the next update changes nothing.
 *   4. Heading 2 opt-in: only the class lines of the Disposition Summary change; off again: the default document exactly.
 *   5. code rollback to T-2026.10.33 (b7299c1) over the updated document, Heading 2 off and on.
 *   6. an update that runs out of time defers work; the next ones converge to the uninterrupted document.
 *
 * Offline: no Google, no network. Run: node tests/i28a-focused-60780.test.js
 */
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const vm = require('vm');
const crypto = require('crypto');
const { execFileSync } = require('child_process');
const { loadCode } = require('./helpers/load-code.js');
const { templateReport } = require('./helpers/template-report.js');

let failures = 0;
function check(name, actual, expected) {
  const a = JSON.stringify(actual);
  const e = JSON.stringify(expected);
  if (a === e) console.log(`  ok   ${name}`);
  else { failures++; console.log(`  FAIL ${name}\n         expected ${e}\n         actual   ${a}`); }
}
const started = Date.now();
const ROOT = path.join(__dirname, '..');

// ====================================================================== 0
console.log('0. the fixture');
const FIXTURE = path.join(__dirname, 'fixtures', 'tdoc-list-60780', 'TDoc_List_Meeting_SA4#138-2026-12-01.xlsx');
const SHA = '1f578eec96a8e82775d2cf37ea4ddee292cd80cef731eedfe6abb3471e29c0ff';
const fixtureSha = fs.existsSync(FIXTURE) ? crypto.createHash('sha256').update(fs.readFileSync(FIXTURE)).digest('hex') : null;
check('the TDoc list of SA4#138 of 2026-12-01, unchanged (SHA-256)', fixtureSha, SHA);
if (fixtureSha !== SHA) { console.log('\nThe fixture is not the frozen one: nothing else is run.\n1 check(s) FAILED'); process.exit(1); }

/** One file of a zip, from its central directory. */
function zipFile(buf, name) {
  let end = buf.length - 22;
  while (end >= 0 && buf.readUInt32LE(end) !== 0x06054b50) end--;
  let at = buf.readUInt32LE(end + 16);
  for (let n = buf.readUInt16LE(end + 10); n > 0; n--) {
    const method = buf.readUInt16LE(at + 10), size = buf.readUInt32LE(at + 20), nameLen = buf.readUInt16LE(at + 28), extra = buf.readUInt16LE(at + 30), comment = buf.readUInt16LE(at + 32), local = buf.readUInt32LE(at + 42);
    if (buf.slice(at + 46, at + 46 + nameLen).toString() === name) {
      const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
      const data = buf.slice(start, start + size);
      return (method === 8 ? zlib.inflateRawSync(data) : data).toString('utf8');
    }
    at += 46 + nameLen + extra + comment;
  }
  return null;
}
const unxml = (s) => s.replace(/<[^>]+>/g, '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
/** The first sheet of an xlsx as rows of cell values (strings and numbers). */
function xlsxRows(file) {
  const buf = fs.readFileSync(file);
  const shared = (zipFile(buf, 'xl/sharedStrings.xml').match(/<si>[\s\S]*?<\/si>/g) || []).map(unxml);
  const sheet = zipFile(buf, 'xl/worksheets/sheet1.xml');
  const col = (ref) => ref.replace(/\d+/g, '').split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  const rows = (sheet.match(/<row[^>]*>[\s\S]*?<\/row>/g) || []).map((row) => {
    const out = [];
    (row.match(/<c [^>]*?(?:\/>|>[\s\S]*?<\/c>)/g) || []).forEach((c) => {
      const ref = /r="([A-Z]+\d+)"/.exec(c)[1];
      const type = (/ t="(\w+)"/.exec(c) || [])[1];
      const v = (/<v>([\s\S]*?)<\/v>/.exec(c) || [])[1];
      out[col(ref)] = v === undefined ? '' : type === 's' ? shared[Number(v)] : type === 'str' || type === 'inlineStr' ? unxml(v) : Number(v);
    });
    for (let i = 0; i < out.length; i++) if (out[i] === undefined) out[i] = '';
    return out;
  });
  const width = Math.max.apply(null, rows.map((r) => r.length));
  return rows.map((r) => r.concat(new Array(width - r.length).fill('')));
}

const LIST = xlsxRows(FIXTURE);
const H = LIST[0];
const C = (name) => H.indexOf(name);
const ROWS = LIST.slice(1).filter((r) => r[C('TDoc')] !== '');
const rowOf = (id) => ROWS.filter((r) => r[C('TDoc')] === id)[0];
check('616 TDocs, the 36 columns of the Portal list, S4-261871 at 5.2 ("replied to"), reservation dates as text',
  [ROWS.length, H.length, rowOf('S4-261871')[C('Agenda item')], rowOf('S4-261871')[C('TDoc Status')], rowOf('S4-261857')[C('Reservation date')]],
  [616, 36, '5.2', 'replied to', '13/10/2026 12:34:06']);

// ---------------------------------------------------------------------- the report
const LIST_URL = 'https://ftp.3gpp.org/tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Docs/TDoc_List_Meeting_SA4%23138.xlsx';
const FTP = 'https://www.3gpp.org/ftp/tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Docs/';
const ANCHOR = JSON.stringify({ tdoc: 'S4-261871', meetingId: '60780', tdocListUrl: LIST_URL, acceptedAt: '2026-11-30T09:00:00.000Z' });
// The MBS report of SA4#138 (main meeting): built with the meeting agenda S4-261857 (its skeleton -- 8.1.2 Registration
// of Documents -- needs it), and holding the anchor S4-261871 the real report copy recorded. Part 1 takes the agenda
// TDoc away, so that the list is the meeting's by the anchor alone.
const MBS = { SA4_BOOTSTRAP_STATE: 'done', MEETING_TYPE: 'main', MEETING_NAME: 'SA4#138', MEETING_ID: '60780', REPORT_SUFFIX: 'MBS', MEETING_DATE: 'November 16, 2026',
  FTP_BASE: FTP, TDOC_LIST_URL: LIST_URL, AGENDA_TDOC: 'S4-261857', TDOC_LIST_ANCHOR: ANCHOR };
const AGENDA_138 = JSON.parse(fs.readFileSync(path.join(ROOT, 'tests', 'fixtures', 'agenda-S4-261857.google-items.json'), 'utf8')).items
  .map((i) => ({ number: i.number, title: i.title, level: i.level, heading: 'NORMAL', text: '' }));
// The MBS report places the TDocs of agenda item 8 (MBS SWG) of the whole list it is given: 8.4 to 8.9, 70 TDocs --
// 8.4 Rel-19 CRs nearly all revised (to plenary items), 8.5 merged ones, 8.7 a TDoc revised to two and revisions of
// TDocs of an earlier (ad-hoc) meeting, withdrawn ones. The anchor S4-261871 (5.2) is in the list, not in the report.
const ITEMS = ['8.4', '8.5', '8.6', '8.7', '8.8', '8.9'];
const SLICE = ROWS.filter((r) => ITEMS.indexOf(String(r[C('Agenda item')])) !== -1);
const isTable = (c) => c.getType() === 'TABLE';
const rowsOf = (t) => Array.from({ length: t.getNumRows() }, (_, i) => Array.from({ length: t.getRow(i).getNumCells() }, (_, k) => t.getRow(i).getCell(k).getText()));
const SUMMARY = 'Disposition Summary';

/**
 * The report's TDoc list: the real rows (a copy, which a test may change), as a converted Sheet gives them -- Uploaded
 * a Date of the sandbox, the TDoc number linked when the TDoc is uploaded.
 */
function installList(r, list) {
  const s = r.s;
  const asDate = (serial) => vm.runInContext('new Date(' + Math.round((serial - 25569) * 86400000) + ')', s);
  s.SpreadsheetApp = { open: () => {
    const values = [list.header.slice()].concat(list.rows.map((row) => row.map((v, k) => (k === C('Uploaded') && typeof v === 'number' ? asDate(v) : v))));
    const noLink = { getLinkUrl: () => null };
    const rich = values.map((row, i) => row.map((v, k) => (i > 0 && k === 0 && row[C('Uploaded')] !== '' ? { getLinkUrl: () => FTP + row[0] + '.zip' } : noLink)));
    const shown = values.map((row, i) => [i === 0 ? 'Uploaded' : (row[C('Uploaded')] === '' ? '' : String(row[C('Uploaded')]))]);
    const sheet = { getDataRange: () => ({ getValues: () => values, getRichTextValues: () => rich }),
      getRange: (row, col, n) => ({ getDisplayValues: () => shown.slice(row - 1, row - 1 + n) }) };
    return { getSheets: () => [sheet], getSpreadsheetTimeZone: () => 'UTC' };
  } };
  r.list = list;
  return r;
}
const newList = (rows) => ({ header: H.slice(), rows: rows.map((x) => x.slice()) });

/** One report of this helper with the real list; `o.list` shares one list between reports (sameDocumentAs). */
function report(o) {
  const opt = o || {};
  const r = templateReport(Object.assign({ props: MBS, agenda: AGENDA_138, tdocs: [], tableSeparators: true, endParagraph: true }, opt));
  r.s.HtmlService = { createHtmlOutput: (html) => { const out = { setWidth: () => out, setHeight: () => out, getContent: () => html }; return out; } };
  r.ui.dialogs = [];
  r.ui.showModalDialog = (output, title) => { r.ui.dialogs.push([title, output.getContent()]); };
  installList(r, opt.list || (opt.sameDocumentAs && opt.sameDocumentAs.list) || newList(ROWS));
  const up = r.update;
  r.update = function () { const out = up.apply(this, arguments); r.body._state.dirty = false; r.body._state.closed = false; return out; };
  r.save = () => { r.body._state.dirty = false; r.body._state.closed = false; };
  r.cell = (id, label) => { const t = r.table(id); if (!t) return null; for (let i = 0; i < t.getNumRows(); i++) if (t.getRow(i).getCell(0).getText() === label) return t.getRow(i).getCell(1); return null; };
  r.registration = (id) => { const t = r.body._children.filter((c) => isTable(c) && c.getNumRows() && c.getRow(0).getNumCells() >= 4 && c.getRow(0).getCell(1).getText() === 'Title' && c.getRow(0).getCell(3).getText() === 'Agenda Item')[0];
    const row = t ? rowsOf(t).filter((x) => x[0] === id)[0] : null; return row ? row[1] : null; };
  r.listRow = (id) => r.list.rows.filter((x) => x[0] === id)[0];
  r.summaryLines = () => {
    const kids = r.body._children;
    const at = kids.findIndex((c) => !isTable(c) && c.getText() === SUMMARY && c.getHeading() !== 'NORMAL');
    return at === -1 ? null : kids.slice(at + 1).filter((c) => !isTable(c) && / \(\d+\)$/.test(c.getText())).map((c) => [c.getText(), c.getHeading(), !!c._bold]);
  };
  r.propsText = (skip) => JSON.stringify(Object.keys(r.docProps._store).sort().filter((k) => !(skip || /^$/).test(k)).map((k) => [k, r.docProps._store[k]]));
  return r;
}

/**
 * The whole document, deterministic: every paragraph (heading, text, bold, the link at its first and last character)
 * and every table cell (text, bold, background, the link at its first and last character, the selected dropdown option;
 * with `ids` also the dropdown's id, which a rewritten or copied table changes).
 */
function dump(r, ids, noLinks) {
  const linkEnds = (te, len) => (noLinks ? null : len ? [te.getLinkUrl(0), te.getLinkUrl(len - 1)] : [null, null]);
  return JSON.stringify(r.body._children.map((c) => {
    if (isTable(c)) {
      return ['T', Array.from({ length: c.getNumRows() }, (_, i) => Array.from({ length: c.getRow(i).getNumCells() }, (_, k) => {
        const cell = c.getRow(i).getCell(k);
        const d = cell._dropdown;
        return [cell.getText(), !!cell._bold, cell._background || null, linkEnds(cell.editAsText(), cell.getText().length), d ? d.optionId : null].concat(ids ? [d ? d.dropdownId : null] : []);
      }))];
    }
    return ['P', c.getHeading(), c.getText(), !!c._bold, linkEnds(c.editAsText(), c.getText().length)];
  }));
}
const apiDoc = (r) => JSON.stringify(r.api.Docs.Documents.get(r.api.reportId || 'REPORTdoc000000000000000000000000000000000'));

/** Built, the first update (records the titles), the summary written, one more update: the settled report. */
function settled(o) {
  const r = report(o);
  r.build(); r.save();
  r.update();
  r.exec(() => r.s.updateDispositionSummary()); r.save();
  r.update();
  return r;
}

// ====================================================================== 1
console.log('1. the TDoc-list identity guards on the whole real list');
{
  const { sandbox: S } = loadCode({ documentProperties: {} });
  const cfg = { MEETING_ID: '60780', TDOC_LIST_URL: LIST_URL, AGENDA_TDOC: '' };
  const E = (data, c, saved, reportTdocs, use) => JSON.parse(JSON.stringify(S.evaluateTdocListIdentity_(data, c, saved, reportTdocs || [], use || 'update')));
  check('the anchor S4-261871 of meeting 60780 and this list URL is the anchor', (S.tdocListAnchorFor_(ANCHOR, cfg) || {}).tdoc, 'S4-261871');
  check('the real list with the anchor: accepted by the anchor, nothing new to write', (({ ok, via, anchor }) => [ok, via, anchor])(E(LIST, cfg, ANCHOR)), [true, 'anchor', null]);
  check('an anchor of another meeting ID (60779) or another list URL (the www twin) is not used',
    [S.tdocListAnchorFor_(ANCHOR, Object.assign({}, cfg, { MEETING_ID: '60779' })), S.tdocListAnchorFor_(ANCHOR, Object.assign({}, cfg, { TDOC_LIST_URL: FTP + 'TDoc_List_Meeting_SA4%23138.xlsx' }))], [null, null]);
  const otherMeeting = Object.assign({}, cfg, { MEETING_ID: '60779' });
  check('... so with another meeting ID the report is the evidence again: its TDocs all in the list -> accepted, a new anchor (an uploaded one, the lowest)',
    (({ ok, via, anchor }) => [ok, via, anchor && anchor.tdoc, anchor && anchor.meetingId])(E(LIST, otherMeeting, ANCHOR, ['S4-262469', 'S4-261871', 'S4-262471'])), [true, 'report', 'S4-261871', '60779']);
  const without = [H].concat(ROWS.filter((r) => r[0] !== 'S4-261871'));
  const refused = E(without, cfg, ANCHOR);
  check('the real list without the anchor\'s row (615 TDocs): refused, named', [refused.ok, refused.error],
    [false, 'The TDoc list was not used: it could not be shown to be the list of this meeting (it has no row for S4-261871, a TDoc of the list this meeting had before -- it may be the list of another meeting)']);
  const foreign = E(LIST, otherMeeting, ANCHOR, ['S4-261871', 'S4aP260067', 'S4-269999']);
  check('no usable anchor, a report whose TDoc tables are not in the list: refused, the missing ones named',
    [foreign.ok, /2 of the 3 TDocs of the report's TDoc tables are not in it \(S4aP260067, S4-269999\)/.test(foreign.error)], [false, true]);
  check('the agenda TDoc S4-261857 (main report) has its row in the real list: accepted by it', E(LIST, Object.assign({}, cfg, { AGENDA_TDOC: 'S4-261857' }), null).via, 'agenda');

  // Through the REAL update: the slice report, then the list loses the anchor's row / the meeting ID changes.
  const r = settled();
  check('the MBS report of the whole real list: every TDoc of 8.4-8.9 has its table, nothing else', r.order().slice().sort(), SLICE.map((x) => x[0]).sort());
  r.docProps.deleteProperty('AGENDA_TDOC');
  const before = dump(r, true);
  r.mark();
  const u0 = r.update();
  check('without the agenda TDoc: the real list is the meeting\'s by the anchor S4-261871 (not rewritten); the update changes nothing',
    [u0.success, r.logs.indexOf('TDoc list identity: the list of this meeting (anchor)') !== -1, r.docProps.getProperty('TDOC_LIST_ANCHOR'), dump(r, true) === before], [true, true, ANCHOR, true]);
  const doc = dump(r, true);
  const state = r.propsText();
  r.list.rows = r.list.rows.filter((x) => x[0] !== 'S4-261871');
  const u = r.update();
  check('an update given the list without the anchor\'s row: refused, nothing changed (document, state)', [u.success, /it has no row for S4-261871/.test(u.error), dump(r, true) === doc, r.propsText() === state], [false, true, true, true]);
  r.list = newList(ROWS); installList(r, r.list);
  r.docProps.setProperty('MEETING_ID', '60779');
  // The report holds 8.4-8.9; the real list without them does not account for it.
  r.list.rows = ROWS.filter((x) => ITEMS.indexOf(String(x[C('Agenda item')])) === -1).map((x) => x.slice());
  const state2 = r.propsText();
  const u2 = r.update();
  check('another meeting ID (anchor not used) and a list that does not hold the report\'s TDoc tables: refused, nothing changed',
    [u2.success, new RegExp(SLICE.length + ' of the ' + SLICE.length + " TDocs of the report's TDoc tables are not in it").test(u2.error), dump(r, true) === doc, r.propsText() === state2], [false, true, true, true]);
  r.list.rows = ROWS.map((x) => x.slice());
  const u3 = r.update();
  check('... the list of the report again: accepted by the report, a new anchor for meeting 60779 recorded', [u3.success, JSON.parse(r.docProps.getProperty('TDOC_LIST_ANCHOR')).meetingId], [true, '60779']);
}

// ====================================================================== 2
console.log('2. build, update, update: the second update changes nothing');
{
  const r = report();
  r.build(); r.save();
  const u1 = r.update();
  r.exec(() => r.s.updateDispositionSummary()); r.save();
  const u2 = r.update();
  const doc = dump(r, true); const api = apiDoc(r); const state = r.propsText();
  const u3 = r.update();
  check('the updates succeed', [u1.success, u2.success, u3.success], [true, true, true]);
  check('the update after a settled one: the same document (DocumentApp view, dropdown ids included), the same Docs API document, the same state',
    [dump(r, true) === doc, apiDoc(r) === api, r.propsText() === state], [true, true, true]);
  console.log('  (' + r.order().length + ' TDoc tables, statuses: ' + JSON.stringify(SLICE.reduce((m, x) => { m[x[C('TDoc Status')]] = (m[x[C('TDoc Status')]] || 0) + 1; return m; }, {})) + ')');
}

/** What differs between two dumps: a TDoc table by its number and row label, another table by its header row and the TDoc of the row, a paragraph by its text. */
function changes(before, after) {
  const a = JSON.parse(before), b = JSON.parse(after);
  const tdocTable = (el) => el[1][0].length === 2 && el[1][0][0][0] === 'TDoc';
  const name = (el) => (el[0] === 'T' ? 'T:' + (tdocTable(el) ? el[1][0][1][0] : '[' + el[1][0].map((c) => c[0]).join(',') + ']') : 'P:' + el[2]);
  if (a.length !== b.length) return ['length ' + a.length + ' -> ' + b.length];
  const out = [];
  a.forEach((el, i) => {
    if (JSON.stringify(el) === JSON.stringify(b[i])) return;
    if (el[0] === 'T' && b[i][0] === 'T' && el[1].length === b[i][1].length) {
      el[1].forEach((row, k) => { if (JSON.stringify(row) !== JSON.stringify(b[i][1][k])) out.push(name(el) + ' / ' + (row[0][0] || ('row ' + k))); });
    } else out.push(name(el) + (el[0] === 'P' ? ' ' + JSON.stringify(el.slice(1, 4)) + ' -> ' + JSON.stringify(b[i].slice(1, 4)) : ''));
  });
  return out;
}
const setTitle = (r, id, title) => { r.listRow(id)[C('Title')] = title; };
const setStatus = (r, id, status) => { r.listRow(id)[C('TDoc Status')] = status; };
const typeInto = (r, id, label, text) => r.user(() => r.cell(id, label).setText(text));

// ====================================================================== 3
console.log('3. a title changed in the list after the reservation: written once, link kept, typed rows untouched');
{
  const r = settled();
  const ID = 'S4-262163'; // 8.7, agreed
  const OLD = r.listRow(ID)[C('Title')];
  const NEW = OLD.replace('restructuring and editorial fixes', 'restructuring, editorial fixes and alignment with TR 26.934');
  check('the reserved title is in the TDoc table and the Registration of Documents', [r.cell(ID, 'Title').getText(), r.registration(ID)], [OLD, OLD]);
  r.user(() => {
    const c = r.cell(ID, 'Title'); c.editAsText().setLinkUrl(0, c.getText().length - 1, 'https://example.org/S4-262163');
    r.cell(ID, 'Minutes').setText('Presented by InterDigital. Agreed with changes.');
    r.cell(ID, 'Disposition').setText('Agreed.');
    r.cell('S4-262397', 'Minutes').setText('Revision of S4-262302, agreed.');
  });
  const typed = () => [r.field(ID, 'Minutes'), r.field(ID, 'Disposition'), r.field('S4-262397', 'Minutes')];
  const typedBefore = typed();
  r.update();
  const before = dump(r);
  setTitle(r, ID, NEW);
  const u1 = r.update();
  const after1 = dump(r);
  check('the update writes the new title into the TDoc table and the Registration of Documents, nothing else in the body',
    [r.cell(ID, 'Title').getText(), r.registration(ID), u1.titles, changes(before, after1)],
    [NEW, NEW, '1 written, 0 to review, 0 changed in the report, 0 from an older list', ['T:[TDoc,Title,Source,Agenda Item] / ' + ID, 'T:' + ID + ' / Title']]);
  check('the link over the whole title is over the whole new title', [r.cell(ID, 'Title').editAsText().getLinkUrl(0), r.cell(ID, 'Title').editAsText().getLinkUrl(NEW.length - 1)],
    ['https://example.org/S4-262163', 'https://example.org/S4-262163']);
  check('Minutes and Disposition typed by hand are as they were', typed(), typedBefore);
  const u2 = r.update();
  const after2 = dump(r);
  check('the next update writes no title again; only the Disposition Summary row of the TDoc follows (it copies the TDoc table)',
    [u2.titles, changes(after1, after2)], [undefined, ['T:[TDoc,Title,Source,Status] / ' + ID]]);
  const state = r.propsText();
  const withIds = dump(r, true);
  const u3 = r.update();
  check('the update after it changes nothing: document (dropdown ids included), state; the title written once in the audit log',
    [u3.titles, dump(r, true) === withIds && dump(r) === after2, r.propsText() === state, JSON.parse(r.docProps.getProperty('TITLE_SYNC_LOG') || '[]').filter((e) => e.t === ID && e.a === 'applied').length], [undefined, true, true, 1]);
}

// ====================================================================== 4
console.log('4. Heading 2 opt-in: only the class lines change; off again: the default document exactly');
{
  const r = settled();
  const lines = r.summaryLines();
  check('the default: a Disposition Summary with three bold Normal class lines', lines && lines.map((l) => [l[1], l[2]]), [['NORMAL', true], ['NORMAL', true], ['NORMAL', true]]);
  const base = dump(r, true); const baseApi = apiDoc(r);
  r.docProps.setProperty('DISPOSITION_CLASS_HEADINGS', 'heading2');
  const on = r.update();
  const h2 = dump(r, true);
  check('switched on: one update makes the three class lines Heading 2 (not bold); nothing else changes (dropdown ids included)',
    [on.success, r.summaryLines().map((l) => [l[1], l[2]]), changes(base, h2).length, changes(base, h2).every((x) => /^P:(Agreed, Endorsed and Approved Documents|Other Disposed Documents|Documents Not Yet Disposed) \(\d+\) /.test(x))],
    [true, [['H2', false], ['H2', false], ['H2', false]], 3, true]);
  r.update();
  check('... the next update changes nothing', dump(r, true), h2);
  r.docProps.deleteProperty('DISPOSITION_CLASS_HEADINGS');
  r.update();
  check('switched off: one update gives back the default document exactly (DocumentApp view and Docs API document)', [dump(r, true) === base, apiDoc(r) === baseApi, changes(base, dump(r, true))], [true, true, []]);
  r.update();
  check('... and the next update changes nothing', dump(r, true) === base, true);
}

// ====================================================================== 5
console.log('5. code rollback to T-2026.10.33 (b7299c1) over the document of this release');
{
  let T33 = null;
  try { T33 = execFileSync('git', ['-C', ROOT, 'show', 'b7299c12d12befe089070379ba5f50541d5dd929:Code.js'], { encoding: 'utf8', maxBuffer: 1 << 28, stdio: ['ignore', 'pipe', 'ignore'] }).split('\r\n').join('\n'); } catch (e) { T33 = null; }
  if (!T33) { failures++; console.log('  FAIL commit b7299c1 (T-2026.10.33) is not available: the rollback is not tested'); }
  else {
    const classLines = (x) => x.body._children.filter((c) => !isTable(c) && /^(Agreed, Endorsed and Approved Documents|Other Disposed Documents|Documents Not Yet Disposed) \(\d+\)$/.test(c.getText())).map((c) => c.getText().replace(/ \(\d+\)$/, '') + '|' + c.getHeading() + '|' + (c._bold ? 'bold' : ''));
    const counts = (x) => x.body._children.filter((c) => !isTable(c) && /^(Agreed, Endorsed and Approved Documents|Other Disposed Documents|Documents Not Yet Disposed) \(\d+\)$/.test(c.getText())).map((c) => c.getText());
    const summaryHeadings = (x) => x.body._children.filter((c) => !isTable(c) && c.getText() === SUMMARY).length;
    const summaryTables = (x) => x.body._children.filter((c) => isTable(c) && c.getNumRows() && c.getRow(0).getCell(0).getText() === 'TDoc' && c.getRow(0).getNumCells() >= 4 && c.getRow(0).getCell(1).getText() === 'Title' && c.getRow(0).getCell(3).getText() === 'Status').length;
    const prepare = (props) => {
      const x = settled(props ? { props: Object.assign({}, MBS, props) } : undefined);
      typeInto(x, 'S4-262163', 'Minutes', 'Presented. Agreed.');
      typeInto(x, 'S4-261930', 'Disposition', 'Revised to S4-262296; see the minutes.');
      x.update();
      return x;
    };
    const typedRows = (x) => [x.field('S4-262163', 'Minutes'), x.field('S4-261930', 'Disposition')];
    const TYPED = ['Presented. Agreed.', 'Revised to S4-262296; see the minutes.'];

    // Heading 2 off (the default).
    const x = prepare();
    const before = dump(x);
    const tablesBefore = summaryTables(x);
    const old = report({ code: T33, sameDocumentAs: x });
    const o1 = old.update();
    const after1 = dump(x);
    const o2 = old.update();
    check('default: the first T-2026.10.33 update succeeds; one summary, three bold Normal class lines, its tables once; typed rows kept',
      [o1.success, summaryHeadings(x), classLines(x).map((l) => l.split('|').slice(1).join('|')), summaryTables(x), typedRows(x)], [true, 1, ['NORMAL|bold', 'NORMAL|bold', 'NORMAL|bold'], tablesBefore, TYPED]);
    console.log('  (the first T-2026.10.33 update over the 2.28.0 document changed: ' + JSON.stringify(changes(before, after1)) + ')');
    check('... a second T-2026.10.33 update changes nothing', [o2.success, dump(x) === after1], [true, true]);
    setStatus(x, 'S4-262163', 'revised'); // a decision is never replaced by the Portal, but "revised" always applies
    const countsBefore = counts(x);
    old.update(); old.update();
    check('... a status change (agreed -> revised) under T-2026.10.33: the summary rewritten in place -- one, three class lines, S4-262163 moved; typed rows kept',
      [summaryHeadings(x), classLines(x).length, counts(x), typedRows(x), x.shown('S4-262163')],
      [1, 3, [countsBefore[0].replace(/\((\d+)\)/, (m, n) => '(' + (Number(n) - 1) + ')'), countsBefore[1].replace(/\((\d+)\)/, (m, n) => '(' + (Number(n) + 1) + ')'), countsBefore[2]], TYPED, 'dropdown:revised']);
    const back = report({ sameDocumentAs: x });
    const b1 = back.update();
    const up = dump(x); back.update();
    check('... and upgraded again to 2.28.0: one summary, three class lines, the next update changes nothing', [b1.success, summaryHeadings(x), classLines(x).length, dump(x) === up], [true, 1, 3, true]);

    // Heading 2 on, no preparation (the open decision). What happens, step by step.
    const h = prepare({ DISPOSITION_CLASS_HEADINGS: 'heading2' });
    const hTables = summaryTables(h);
    check('Heading 2 on: three Heading 2 class lines before the rollback', classLines(h).map((l) => l.split('|').slice(1).join('|')), ['H2|', 'H2|', 'H2|']);
    const hOld = report({ code: T33, sameDocumentAs: h });
    const h1 = hOld.update();
    const hAfter1 = dump(h);
    check('HAZARD: the FIRST T-2026.10.33 update, without any list change, writes a second summary body ("replaced"): three bold Normal class lines and their tables above the three Heading 2 ones, which stay',
      [h1.success, h1.dispositionSummary, summaryHeadings(h), classLines(h).map((l) => l.split('|').slice(1).join('|')), summaryTables(h)],
      [true, 'replaced', 1, ['NORMAL|bold', 'NORMAL|bold', 'NORMAL|bold', 'H2|', 'H2|', 'H2|'], hTables * 2]);
    const h2 = hOld.update();
    check('... the next T-2026.10.33 update changes nothing more; typed rows kept', [h2.success, dump(h) === hAfter1, typedRows(h)], [true, true, TYPED]);
    setStatus(h, 'S4-262163', 'revised');
    hOld.update(); hOld.update();
    const stale = counts(h);
    check('... a status change under T-2026.10.33: the upper (bold Normal) copy follows it, the Heading 2 copy below stays as it was (stale)',
      [stale.slice(0, 3).join() === counts(x).join(), stale.slice(3).join() === countsBefore.join()], [true, true]);
    const hBack = report({ sameDocumentAs: h });
    const hb = hBack.update();
    const hbDoc = dump(h); hBack.update();
    hBack.exec(() => hBack.s.updateDispositionSummary()); hBack.save();
    check('... upgraded again to 2.28.0 with Heading 2 still on: it takes the upper copy as its summary (restyled to Heading 2), the stale copy below stays -- six class lines, no repair; "already up to date"',
      [hb.success, classLines(h).map((l) => l.split('|').slice(1).join('|')), dump(h) === hbDoc, /already up to date/.test(String((hBack.ui.alerts[hBack.ui.alerts.length - 1] || [])[1]))],
      [true, ['H2|', 'H2|', 'H2|', 'H2|', 'H2|', 'H2|'], true, true]);
  }
}

// ====================================================================== 6
console.log('6. an update that runs out of time defers work; the next updates converge to the uninterrupted document');
{
  // Built on the list without 8.5 and 8.7 (34 TDocs); then the list has them all: 34 TDoc tables to insert, with
  // revisions to place below their originals.
  const LATE = ['8.5', '8.7'];
  const early = () => newList(ROWS.filter((x) => LATE.indexOf(String(x[C('Agenda item')])) === -1));
  const start = () => { const x = report({ list: early() }); x.build(); x.save(); x.update(); x.exec(() => x.s.updateDispositionSummary()); x.save(); x.update(); x.list.rows = ROWS.map((y) => y.slice()); return x; };
  const untilStable = (x) => { let d = dump(x); for (let k = 0; k < 4; k++) { x.update(); const n = dump(x); if (n === d) return k; d = n; } return -1; };
  const control = start();
  const cu = control.update();
  check('the control: one update without a budget inserts every new TDoc', [cu.success, (cu.incomplete || []).length, control.order().length], [true, 0, 70]);
  check('... and it settles (a further update changes nothing at most one update later)', untilStable(control) >= 0, true);

  const r = start();
  let clock = 0;
  r.s.updateBudgetNow_ = () => clock;
  const realInsert = r.s.insertNewTdoc_;
  r.s.insertNewTdoc_ = function () { clock += 30000; return realInsert.apply(this, arguments); };
  const runs = [];
  for (let k = 0; k < 30; k++) {
    clock = 0;
    const res = r.update();
    const partial = (res.incomplete || []).length > 0;
    runs.push(partial ? 'part' : 'whole');
    if (!res.success) { runs.push('error: ' + res.error); break; }
    if (!partial) break;
  }
  r.s.updateBudgetNow_ = () => Date.now();
  r.s.insertNewTdoc_ = realInsert;
  console.log('  (updates under the budget: ' + runs.join(', ') + ')');
  check('under the budget (a new TDoc table "takes" 30 s): the first update stops part-way, later ones go on until one is whole',
    [runs[0], runs[runs.length - 1], runs.length > 2], ['part', 'whole', true]);
  check('... no update cursor or journal left', [r.docProps.getProperty('UPDATE_TDOC_CURSOR'), r.docProps.getProperty('UPDATE_RUN')], [null, null]);
  const settles = untilStable(r);
  // Compared without links: the uninterrupted update MOVES revision tables (Table.copy(), then remove), and the fake
  // Table.copy() of tests/helpers/fake-document.js keeps texts and dropdowns but not links (Google Docs keeps them),
  // while the updates under the budget insert most revisions below an original already there. The links are checked
  // on their own below.
  check('... it settles, and the report is the uninterrupted one: every element, text, look and status the same (links apart)',
    [settles >= 0, changes(dump(control, false, true), dump(r, false, true)), r.order()], [true, [], control.order()]);
  const linked = (x) => x.order().filter((id) => x.linkOf(id) === FTP + id + '.zip').length;
  const notUploaded = SLICE.filter((x) => x[C('Uploaded')] === '').map((x) => x[0]);
  check('... and in the report of the budgeted updates every uploaded TDoc number is linked to its document (69; S4-261975, withdrawn, was never uploaded)',
    [linked(r), notUploaded, r.linkOf('S4-261975')], [69, ['S4-261975'], null]);
  console.log('  (fake-copy artifact: uploaded TDoc numbers linked in the uninterrupted control: ' + linked(control) + ' of 69)');
}

if (failures) { console.log(`\n${failures} check(s) FAILED`); process.exit(1); }
console.log('\nAll checks passed. (' + Math.round((Date.now() - started) / 1000) + ' s)');
