/**
 * Issue #28, phase C (release candidate 2.30.0): focused candidate tests on REAL data, offline and deterministic --
 * instead of more full real-document runs. What tests/i28c-sessions-agenda.test.js covers (synthetic) is not repeated.
 *
 * Real data (frozen; each refused unless its SHA-256 is the pinned one):
 *   - tests/fixtures/tdoc-list-60780/TDoc_List_Meeting_SA4#138-2026-12-01.xlsx  SA4#138 main meeting, 616 TDocs
 *   - tests/fixtures/tdoc-list-86178/portal-1355utc-118rows.xlsx                 the AHG 86178 list, 116 TDocs
 *   - tests/fixtures/tdoc-list-86178/portal-1515utc-38rows-other-meeting.xlsx    another meeting's list (same address)
 *   - tests/fixtures/sa4-138-plenary/                                            the SA4#138 plenary Agenda/Schedule folders
 *   - the two real sessions of the AHG (AHG_SESSIONS of tools/integration-test/issue28-jobs.js)
 *
 *   A. Every reservation date of both real lists is read; the clock check passes on both; the cut-off end + 6 h on
 *      real reservation instants: exactly at it, one second before, one after -- across the European DST change
 *      (between the two real AHG sessions) and across the Alberta rule change (America/Edmonton, ABT from 2026-11-01).
 *   B. The real AHG list in a whole report (REAL build and update): every TDoc a session or a stated reason; the rule
 *      switch upload <-> reservation-6h with its preview; switching back restores the document; typed Minutes kept.
 *   C. Carry-forward on/off with the real rows: preview, apply, a second update stable, off again restores.
 *   D. Meeting Control: a main report of SA4#138 (70 real TDocs, the real plenary folders) and the AHG report (no
 *      plenary folder read); both read-only. The other meeting's list refused by the identity check, nothing written.
 *   E. Code rollback: phase B (6e77a47) and T-2026.10.33 (b7299c1) over the C-updated document; and C again.
 *
 * Only the ftp/Portal/Drive/Docs services are fakes (tests/helpers/template-report.js); Code.js runs unchanged.
 * Assumption of the fakes: the "Uploaded" cells (Excel serial numbers, UTC) are shown as "yyyy-MM-dd HH:mm:ss".
 */
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const crypto = require('crypto');
const { execFileSync } = require('child_process');
const { loadCode } = require('./helpers/load-code.js');
const { templateReport } = require('./helpers/template-report.js');
const { makeBlob, unzip } = require('./helpers/fake-zip.js');

const T0 = Date.now();
// Pinned from the frozen lists (what the code gives on them; each was checked for plausibility against the rows).
// Upload rule -> reservation rule on the AHG list: the 24 TDocs uploaded after Call 2 ended (or never: the withdrawn
// S4aP260099/172/174) but reserved before its cut-off move from "–" to A02; nothing else moves.
const MOVES_EXPECTED = ['S4aP260099', 'S4aP260150', 'S4aP260152', 'S4aP260154', 'S4aP260155', 'S4aP260157', 'S4aP260160', 'S4aP260161', 'S4aP260162', 'S4aP260163', 'S4aP260164',
  'S4aP260165', 'S4aP260166', 'S4aP260167', 'S4aP260168', 'S4aP260169', 'S4aP260170', 'S4aP260171', 'S4aP260172', 'S4aP260173', 'S4aP260174', 'S4aP260175', 'S4aP260176', 'S4aP260177']
  .map((n) => [n, '–', 'A02', 'reserved before the cut-off']);
// The TDocs of Call 1 (upload rule) whose final status is noted or agreed.
const PENDING_COUNT = 19;
// rev9 of 2026-11-23 against the list of 2026-12-01: the list already has every allocation of rev9 for the MBS TDocs.
const PROPOSALS_EXPECTED = [];
let failures = 0;
let checks = 0;
function check(name, actual, expected) {
  checks++;
  const a = JSON.stringify(actual);
  const e = JSON.stringify(expected);
  if (a === e) console.log(`  ok   ${name}`);
  else { failures++; console.log(`  FAIL ${name}\n         expected ${e}\n         actual   ${a}`); }
}

const ROOT = path.join(__dirname, '..');
const FIX = path.join(__dirname, 'fixtures');
const F60780 = path.join(FIX, 'tdoc-list-60780', 'TDoc_List_Meeting_SA4#138-2026-12-01.xlsx');
const F86178 = path.join(FIX, 'tdoc-list-86178', 'portal-1355utc-118rows.xlsx');
const FOTHER = path.join(FIX, 'tdoc-list-86178', 'portal-1515utc-38rows-other-meeting.xlsx');
const FREV9 = path.join(FIX, 'sa4-138-plenary', 'SA4#138 Tdoc allocation rev9.docx');

// ====================================================================== 0
console.log('0. the fixtures are the frozen ones');
{
  const sha = (f) => crypto.createHash('sha256').update(fs.readFileSync(f)).digest('hex');
  const pinned = [[F60780, '1f578eec96a8e82775d2cf37ea4ddee292cd80cef731eedfe6abb3471e29c0ff'], [F86178, '5a075df31eac77f3edd7321c3352ad80368e5554a3a279ffa0a5cd931e8b01f6'],
    [FOTHER, '2d1abc4cee69e079e50ef1806f32c271aff32acbb1926668f91ae5446c043e7f'], [FREV9, 'a51cce52a482e8980d8a732d860f98bc86884cce6f5bb64c90758802a8a5e69a']];
  const wrong = pinned.filter(([f, d]) => sha(f) !== d).map(([f]) => path.basename(f));
  check('SHA-256 of the SA4#138 list (1f578eec...), the two 86178 lists and the rev9 allocation: the pinned ones', wrong, []);
  if (wrong.length) { console.log('\nA fixture changed: the tests do not run on another list.\n1 check(s) FAILED'); process.exit(1); }
}

// ---------------------------------------------------------------------- the xlsx reader (as tests/issue28-portal-identity.test.js)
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
/** An Excel serial (days since 1899-12-30, UTC) as "yyyy-MM-dd HH:mm:ss"; text as it is. */
const serialText = (v) => (typeof v === 'number' ? new Date(Math.round((v - 25569) * 86400) * 1000).toISOString().slice(0, 19).replace('T', ' ') : String(v || ''));
/** The real rows as TDocs of the report helper (its list has the real TDoc, title, type, agenda, status, reservation, upload, revision columns). */
function listOf(rows) {
  const h = rows[0];
  const c = (n) => h.indexOf(n);
  return rows.slice(1).filter((r) => r[c('TDoc')]).map((r) => ({ id: r[c('TDoc')], title: r[c('Title')], type: r[c('Type')], agenda: r[c('Agenda item')], status: r[c('TDoc Status')],
    reservedAt: r[c('Reservation date')], uploadedAt: serialText(r[c('Uploaded')]), uploaded: r[c('Uploaded')] !== '', isRevisionOf: r[c('Is revision of')], revisedTo: r[c('Revised to')] }));
}
const rows60780 = xlsxRows(F60780);
const rows86178 = xlsxRows(F86178);
const rowsOther = xlsxRows(FOTHER);
const list60780 = listOf(rows60780);
const list86178 = listOf(rows86178);
const listOther = listOf(rowsOther);

function formatInZone(date, zone) {
  const parts = {};
  new Intl.DateTimeFormat('en-GB', { timeZone: zone, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23' })
    .formatToParts(date).forEach((p) => { parts[p.type] = p.value; });
  return parts.year + '-' + parts.month + '-' + parts.day + 'T' + parts.hour + ':' + parts.minute + ':' + parts.second;
}
function sandbox(props) {
  const { sandbox: S } = loadCode({ documentProperties: props || {} });
  S.Utilities.formatDate = (d, zone) => formatInZone(d, zone);
  S.Logger = { log: () => {} };
  return S;
}

// The AHG of 86178 as configured on the copies (AHG_CONFIG, AHG_SESSIONS of tools/integration-test/issue28-jobs.js); the meeting
// zone Europe/Berlin (the agendas give "CET/CEST").
const AHG_SESSIONS = { v: 1, nextId: 3, sessions: [{ id: 's1', label: 'Call 1', date: '2026-09-22', start: '15:00', end: '18:00' }, { id: 's2', label: 'Call 2', date: '2026-10-26', endDate: '2026-10-28', start: '15:00', end: '18:00' }] };
const AHG = { MEETING_TYPE: 'adhoc', MEETING_ID: '86178', MEETING_NAME: 'SA4-e (AH) on FS_6G_MED', MEETING_DATE: 'September 22, 2026', REPORT_SUFFIX: '6G',
  FTP_BASE: 'https://ftp.3gpp.org/tsg_sa/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_Plenary/Docs/', TDOC_LIST_URL: 'https://portal.3gpp.org/ngppapp/GenerateDocumentList.aspx?meetingId=86178', AGENDA_TDOC: 'S4aP260149',
  ADHOC_SESSIONS: JSON.stringify(AHG_SESSIONS), MEETING_TIME_ZONE: 'Europe/Berlin', MEETING_TIME_ZONE_MODE: 'explicit', MEETING_START_BASIS: '86178|September 22, 2026' };
// The agenda of the AHG report: its items as the real list names them (5.x), around the frame of an ad-hoc agenda.
const AHG_AGENDA = (() => {
  const h = rows86178[0];
  const items = {};
  rows86178.slice(1).forEach((r) => { if (r[h.indexOf('Agenda item')]) items[r[h.indexOf('Agenda item')]] = r[h.indexOf('Agenda item description')]; });
  const frame = { 1: 'Opening of the meeting', 2: 'Approval of the agenda', 3: 'IPR', 4: 'Reports', 5: 'FS_6G_MED', 6: 'Close of the meeting' };
  const numbers = ['1', '2', '3', '4', '5'].concat(Object.keys(items).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))).concat(['6']);
  return numbers.map((n) => ({ number: n, title: items[n] || frame[n], level: n.split('.').length, heading: 'NORMAL', text: '' }));
})();

/** The whole document as a reader sees it: every paragraph (heading, text), every table cell, and each TDoc's Status. */
function dump(r) {
  const parts = r.body._children.map((c) => {
    if (c.getType() === 'TABLE') return Array.from({ length: c.getNumRows() }, (x, i) => Array.from({ length: c.getRow(i).getNumCells() }, (y, k) => c.getRow(i).getCell(k).getText()).join(' | ')).join('\n');
    return (c.getHeading ? c.getHeading() : '') + ': ' + c.getText();
  });
  return parts.join('\n') + '\n--\n' + r.order().map((n) => n + ' ' + r.shown(n)).join('\n');
}
/** The Session column of the registration table: { tdoc: cell }. */
function sessionColumn(r) {
  const found = r.s.findRegistrationTable_(r.body);
  const out = {};
  if (!found) return out;
  for (let i = 1; i < found.table.getNumRows(); i++) { const row = found.table.getRow(i); out[row.getCell(0).getText()] = row.getNumCells() > 4 ? row.getCell(4).getText() : '(4 columns)'; }
  return out;
}
const minutesCell = (r, id) => { const t = r.table(id); for (let i = 0; i < t.getNumRows(); i++) if (t.getRow(i).getCell(0).getText() === 'Minutes') return t.getRow(i).getCell(1); return null; };
const typeMinutes = (r, id, text) => r.user(() => minutesCell(r, id).setText(text));
const minutesOf = (r, ids) => ids.map((id) => r.field(id, 'Minutes'));
/** The TDocs of the list as the report reads them (reservation times included), through its own reader. */
const listTdocs = (r) => r.exec(() => { r.s.ISSUE28_FORCE_RESERVATION_READ_ = true; try { return r.s.flattenTdocGroups_(r.s.downloadAndGroupTdocs_(r.s.getReportConfig_(), null)); } finally { r.s.ISSUE28_FORCE_RESERVATION_READ_ = false; } });
const ahgReport = (o) => templateReport(Object.assign({ props: AHG, tdocs: list86178, agenda: AHG_AGENDA, tableSeparators: true, endParagraph: true }, o || {}));
const props = (r) => r.docProps.getProperties();
const without = (o, keys) => { const x = Object.assign({}, o); keys.forEach((k) => delete x[k]); return x; };

// ====================================================================== A
console.log('A. the reservation dates of the real lists; end + 6 h on real instants');
{
  const S = sandbox();
  const read = (rows) => {
    const h = rows[0];
    const body = rows.slice(1).filter((r) => r[h.indexOf('TDoc')]);
    const texts = body.map((r) => r[h.indexOf('Reservation date')]);
    const order = S.tdocListDateOrder_(texts);
    const tds = body.map((r) => ({ row: [r[h.indexOf('TDoc')]], tdocCol: 0, reserved: S.parseTdocListDateTime_(texts[body.indexOf(r)], '', () => '', order),
      uploaded: S.normalizeTdocUploadValue_(serialText(r[h.indexOf('Uploaded')]), '', null) }));
    return { order, tds, unread: tds.filter((t) => !t.reserved.at).length, clock: S.reservationClockCheck_(tds) };
  };
  const a = read(rows60780);
  const b = read(rows86178);
  check('SA4#138 of 2026-12-01: 616 TDocs, the column day/month ("13/10/2026 12:34:06"), every reservation read, the first and the last',
    [a.tds.length, a.order, a.unread, a.tds[0].reserved.at, a.tds.map((t) => t.reserved.at).sort().slice(-1)[0]], [616, 'dmy', 0, '2026-10-13T12:34:06', '2026-11-26T14:35:03']);
  check('the AHG 86178 list: 116 TDocs, the column month/day with AM/PM ("9/16/2026 8:32:07 AM"), every reservation read', [b.tds.length, b.order, b.unread, b.tds[0].reserved.at], [116, 'mdy', 0, '2026-09-16T08:32:07']);
  check('the clock check on the real lists: both agree (no upload before its reservation; shortest gap 0.8 and 1 min); no problem said',
    [a.clock, S.reservationClockProblem_(a.clock), b.clock, S.reservationClockProblem_(b.clock)],
    [{ checked: 600, inversions: [], minGapMinutes: 0.8 }, '', { checked: 113, inversions: [], minGapMinutes: 1 }, '']);
  // The report's own column reader (display values as the sheet shows them), with the rule on: all 616 read.
  const R = sandbox(Object.assign({}, AHG, { ADHOC_SESSION_RULE: 'reservation-6h' }));
  const h = rows60780[0];
  const col = h.indexOf('Reservation date');
  const data = rows60780.filter((r, i) => i === 0 || r[0]);
  const sheet = { getRange: (row, c, n) => ({ getDisplayValues: () => data.slice(row - 1, row - 1 + n).map((r) => [String(r[c - 1])]) }) };
  const viaReader = R.readTdocReservationTimesForSessions_({ getSpreadsheetTimeZone: () => 'UTC' }, sheet, h, data, null);
  check('... the report\'s reader of the column gives the same 616 instants', [viaReader.slice(1).filter((x) => x.at).length, JSON.stringify(viaReader.slice(1).map((x) => x.at)) === JSON.stringify(a.tds.map((t) => t.reserved.at))], [616, true]);

  // The real AHG sessions, through the resolver of a report with the zone Europe/Berlin: Call 1 ends 18:00 CEST (16:00Z),
  // Call 2 on 28 Oct 18:00 CET (17:00Z) -- after the change of 25 Oct. Cut-offs 22:00Z and 23:00Z.
  const res = R.makeAdhocTdocSessionResolver_(null);
  const one = (text) => { const x = res.automatic({ row: ['S4aP269999'], tdocCol: 0, reserved: R.parseTdocListDateTime_(text, '', () => '', 'mdy') }); return [x.sessionId, x.reason]; };
  check('the resolver of the AHG report: rule reservation-6h, zone Europe/Berlin; the cut-offs end + 6 h as instants, one hour apart in wall time (CEST, then CET)',
    [res.rule, res.zone, R.sortAdhocSessions_(res.sessions).map((s) => new Date(R.adhocReservationCutoff_(s, res.toInstant)).toISOString())], ['reservation-6h', 'Europe/Berlin', ['2026-09-22T22:00:00.000Z', '2026-10-28T23:00:00.000Z']]);
  check('Call 1 (CEST): in the Portal\'s form, one second before the cut-off, at it, one second after',
    [one('9/22/2026 9:59:59 PM'), one('9/22/2026 10:00:00 PM'), one('9/22/2026 10:00:01 PM')], [['s1', 'assigned'], ['s1', 'assigned'], ['s2', 'assigned']]);
  check('Call 2 (CET, after the DST change): 22:59:59Z and 23:00:00Z in; 23:00:01Z after the last (never the last session); an hour earlier would be the CEST error',
    [one('10/28/2026 10:59:59 PM'), one('10/28/2026 11:00:00 PM'), one('10/28/2026 11:00:01 PM')], [['s2', 'assigned'], ['s2', 'assigned'], [null, 'after-last']]);
  // Calgary (SA4#138): America/Edmonton stays at UTC-6 (ABT) from 2026-11-01 (MEETING_TIME_ZONE_RULE_CHANGES_). The real
  // reservation of S4-262265, '17/11/2026 19:56:00' (UTC); a session ending 07:56 ABT (13:56Z) that day has its cut-off at it.
  const real = list60780.filter((t) => t.id === 'S4-262265')[0].reservedAt;
  const at = (iso) => ({ at: iso, dateOnly: null, unreadable: false, ambiguous: false });
  const edm = (w) => R.sessionZoneInstantOfWall_('America/Edmonton', w);
  const calgary = [{ id: 'c1', label: 'Before', date: '2026-10-31', start: '16:00', end: '18:00' }, { id: 'c2', label: 'Tue', date: '2026-11-17', start: '07:00', end: '07:56' }, { id: 'c3', label: 'Wed', date: '2026-11-18', start: '08:00', end: '10:00' }];
  const instant = Date.parse(R.parseTdocListDateTime_(real, '', () => '', 'dmy').at + 'Z');
  const iso = (ms) => new Date(ms).toISOString().slice(0, 19);
  const c = (ms) => { const x = R.assignAdhocSessionByReservation_(at(iso(ms)), calgary, edm, 'utc'); return [x.sessionId, x.reason]; };
  check('S4-262265 (real, 17 Nov 19:56:00Z): the cut-off of "Tue" ends 07:56 ABT = 13:56Z, + 6 h = exactly it', [real, iso(R.adhocReservationCutoff_(calgary[1], edm))], ['17/11/2026 19:56:00', '2026-11-17T19:56:00']);
  check('... reserved at it: Tue; one second before: Tue; one second after: Wed (with MST, UTC-7, the cut-off would be an hour later)', [c(instant), c(instant - 1000), c(instant + 1000)], [['c2', 'assigned'], ['c2', 'assigned'], ['c3', 'assigned']]);
  check('... the session of 31 Oct (MDT, before the former change of 1 Nov): cut-off 18:00 MDT + 6 h = 06:00Z on 1 Nov', [c(Date.UTC(2026, 10, 1, 6, 0, 0)), c(Date.UTC(2026, 10, 1, 6, 0, 1))], [['c1', 'assigned'], ['c2', 'assigned']]);
  check('... the offsets the code uses for Calgary: -360 in summer, -360 after 2026-11-01 (ABT), whatever the runtime\'s tz data',
    [R.meetingTimeZoneOffsetMinutes_('America/Edmonton', Date.UTC(2026, 9, 31, 12)), R.meetingTimeZoneOffsetMinutes_('America/Edmonton', Date.UTC(2026, 10, 17, 12))], [-360, -360]);
}

// ====================================================================== B
console.log('B. the real AHG list in a whole report: sessions, the rule switch, typed rows');
const r = ahgReport();
r.build();
r.update();
const TYPED = { S4aP260067: 'Minutes typed by hand: noted after discussion (real row, Call 1).', S4aP260150: 'Minutes typed by hand: agreed with changes (Call 2).', S4aP260182: 'Minutes typed by hand: a late document.' };
Object.keys(TYPED).forEach((id) => typeMinutes(r, id, TYPED[id]));
const typedKept = (x) => JSON.stringify(minutesOf(x, Object.keys(TYPED))) === JSON.stringify(Object.keys(TYPED).map((id) => TYPED[id]));
const D0 = dump(r);
const P0 = props(r);
const upload0 = sessionColumn(r);
let moves = null;
{
  const tds = listTdocs(r);
  const res = r.exec(() => r.s.makeAdhocTdocSessionResolver_(null));
  const reasons = {};
  const resv = {};
  tds.forEach((td) => {
    const u = res.automatic(td);
    reasons[u.sessionId || u.reason] = (reasons[u.sessionId || u.reason] || 0) + 1;
    const x = r.s.assignAdhocSessionByReservation_(td.reserved, res.sessions, res.toInstant, 'utc');
    resv[x.sessionId || x.reason] = (resv[x.sessionId || x.reason] || 0) + 1;
  });
  check('the report: 116 TDoc tables and 116 registration rows of the real list (the agenda S4aP260149 among them)', [r.order().length, Object.keys(upload0).length, Object.keys(upload0).indexOf('S4aP260149') !== -1], [116, 116, true]);
  check('upload rule (the default): every TDoc a session or a reason -- not uploaded (the 3 withdrawn) or uploaded after the last call',
    [res.rule, tds.length, reasons], ['upload', 116, { s1: 32, 'not-uploaded': 3, s2: 55, 'after-last': 26 }]);
  check('reservation rule on the same rows: every TDoc a session or a reason (reserved after the last cut-off); none unreadable or ambiguous', resv, { s1: 32, s2: 79, 'after-last': 5 });
  check('the Session column is what the resolver says for every row ("–" for none)', tds.every((td) => upload0[r.s.tdocNumberOf_(td)] === res.cell(td)), true);
  check('switching without a preview: refused, nothing set', [(() => { try { r.exec(() => r.s.setAdhocSessionRule('reservation-6h')); return 'set'; } catch (e) { return /Preview/.test(e.message); } })(), r.docProps.getProperty('ADHOC_SESSION_RULE')], [true, null]);
  const p = r.exec(() => r.s.previewAdhocSessionRule());
  moves = p.moves;
  check('the preview on the real list: the clock check passes (113 TDocs with both times), every TDoc counted, read-only (document unchanged)',
    [p.ok, p.clock, p.count, p.same + p.moves.length, dump(r) === D0, r.docProps.getProperty('ADHOC_SESSION_RULE')], [true, { checked: 113, inversions: [], minGapMinutes: 1 }, 116, 116, true, null]);
  check('... the moves it lists, each with its reason', p.moves.map((m) => [m.tdoc, m.upload, m.reservation, m.why]), MOVES_EXPECTED);
  r.exec(() => r.s.setAdhocSessionRule('reservation-6h'));
  r.update();
  const col1 = sessionColumn(r);
  const expected = Object.assign({}, upload0);
  p.moves.forEach((m) => { expected[m.tdoc] = m.reservation; });
  check('switched, one update: the Session column changed exactly as previewed, nothing else in the document', [JSON.stringify(col1) === JSON.stringify(expected),
    dump(r).split('\n').filter((l, i) => l !== D0.split('\n')[i]).length === new Set(p.moves.map((m) => m.tdoc)).size], [true, true]);
  check('typed Minutes kept', typedKept(r), true);
  const D1 = dump(r);
  r.update();
  check('a second update: the document identical, nothing written through DocumentApp', [dump(r) === D1, r.lastExecDirty], [true, false]);
  r.exec(() => r.s.setAdhocSessionRule('upload'));
  r.update();
  check('back to the upload rule (no preview needed): the document is again what it was before the switch, Minutes included', [dump(r) === D0, typedKept(r)], [true, true]);
  check('... the report state: only the rule setting remains ("upload")', without(props(r), ['ADHOC_SESSION_RULE']), without(P0, ['ADHOC_SESSION_RULE']));
}

// ====================================================================== C
console.log('C. carry-forward with the real rows');
// The final list has every TDoc disposed: carry-forward has nothing to do on it. As the list stood before Call 2, the TDocs of
// Call 1 that were later noted or agreed are given "available" (their only change; all else as the real rows).
{
  const plain = ahgReport();
  plain.build(); plain.update();
  const before = dump(plain);
  plain.docProps.setProperty('ADHOC_CARRY_FORWARD_MODE_PREVIEW', new Date().toISOString());
  plain.exec(() => plain.s.setAdhocCarryForward(true));
  plain.update();
  check('on the final real list (all disposed): carry-forward on records nothing, the document unchanged', [plain.docProps.getProperty('ADHOC_CARRY_FORWARD'), dump(plain) === before], [null, true]);
}
const q = (() => {
  const S = sandbox(AHG);
  const res = S.makeAdhocTdocSessionResolver_(null);
  const pending = list86178.filter((t) => ['noted', 'agreed'].indexOf(t.status) !== -1 && res.automatic({ row: [t.id], tdocCol: 0, uploaded: S.normalizeTdocUploadValue_(t.uploadedAt, '', null) }).sessionId === 's1').map((t) => t.id);
  const x = ahgReport({ tdocs: list86178.map((t) => (pending.indexOf(t.id) !== -1 ? Object.assign({}, t, { status: 'available' }) : t)) });
  x.pending = pending;
  return x;
})();
q.build(); q.update();
const QTYPED = { [q.pending[0]]: 'Minutes typed by hand: to be continued in Call 2.', S4aP260150: 'Minutes typed by hand: agreed (Call 2).' };
Object.keys(QTYPED).forEach((id) => typeMinutes(q, id, QTYPED[id]));
const qTypedKept = (x) => JSON.stringify(minutesOf(x, Object.keys(QTYPED))) === JSON.stringify(Object.keys(QTYPED).map((id) => QTYPED[id]));
const Q0 = dump(q);
const QP0 = props(q);
const qUpload = sessionColumn(q);
let QC = null;
{
  check('the TDocs of Call 1 still open before Call 2', [q.pending.length, q.pending.every((n) => qUpload[n] === 'A01')], [PENDING_COUNT, true]);
  check('switching on without a preview: refused', (() => { try { q.exec(() => q.s.setAdhocCarryForward(true)); return 'set'; } catch (e) { return /Preview/.test(e.message); } })(), true);
  const p = q.exec(() => q.s.previewAdhocCarryForward());
  check('the preview: exactly those TDocs into A02, nothing recorded before; read-only (document and carries unchanged)',
    [p.ok, p.changes.map((c) => c.tdoc).sort(), p.changes.every((c) => c.into === 'A02'), p.kept, dump(q) === Q0, q.docProps.getProperty('ADHOC_CARRY_FORWARD'), q.docProps.getProperty('ADHOC_CARRY_FORWARD_MODE')],
    [true, q.pending.slice().sort(), true, [], true, null, null]);
  q.exec(() => q.s.setAdhocCarryForward(true));
  q.update();
  const col = sessionColumn(q);
  const expected = Object.assign({}, qUpload);
  q.pending.forEach((n) => { expected[n] = 'A01 → A02'; });
  const carry = q.exec(() => q.s.readAdhocCarry_(q.docProps));
  check('applied: those TDocs "A01 → A02" in the Session column, the others unchanged; recorded once each, into s2', [JSON.stringify(col) === JSON.stringify(expected),
    Object.keys(carry).sort(), Object.keys(carry).every((n) => carry[n].length === 1 && carry[n][0].s === 's2')], [true, q.pending.slice().sort(), true]);
  check('... nothing else in the document changed; typed Minutes kept', [dump(q).split('\n').filter((l, i) => l !== Q0.split('\n')[i]).length, qTypedKept(q)], [q.pending.length, true]);
  QC = dump(q);
  const stored = q.docProps.getProperty('ADHOC_CARRY_FORWARD');
  q.update();
  check('a second update: stable (document, carries), nothing written through DocumentApp', [dump(q) === QC, q.docProps.getProperty('ADHOC_CARRY_FORWARD') === stored, q.lastExecDirty], [true, true, false]);
  const mc = q.exec(() => q.s.meetingControlData());
  check('Meeting Control lists them as carried ("Carried into A02"), no error', [mc.errors, mc.rows.filter((x) => x.tags.indexOf('carried') !== -1).map((x) => x.tdoc).sort(), mc.sessions], [[], q.pending.slice().sort(), { rule: 'upload', carryOn: true, count: 2, codes: { s1: 'A01', s2: 'A02' } }]);
  q.exec(() => q.s.setAdhocCarryForward(false));
  q.update();
  check('off again: the document as before carry-forward, Minutes included; the carries kept (not shown)', [dump(q) === Q0, qTypedKept(q), q.docProps.getProperty('ADHOC_CARRY_FORWARD') === stored], [true, true, true]);
  // On again for E: the carries recorded are shown again (preview lists them as kept); and the reservation rule as well.
  const again = q.exec(() => q.s.previewAdhocCarryForward());
  check('on again: the preview lists the kept carries, no new ones', [again.changes.length, again.kept.length], [0, q.pending.length]);
  q.exec(() => q.s.setAdhocCarryForward(true));
  q.exec(() => q.s.previewAdhocSessionRule());
  q.exec(() => q.s.setAdhocSessionRule('reservation-6h'));
  q.update();
  QC = dump(q);
  check('carry-forward and the reservation rule together: Minutes kept; a second update stable', [qTypedKept(q), (q.update(), dump(q) === QC)], [true, true]);
}

// ====================================================================== D
console.log('D. Meeting Control: the SA4#138 main report with the real plenary folders; the AHG report; the other meeting\'s list');
const AGENDA_DIR = 'https://www.3gpp.org/ftp/tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Inbox/Drafts/Plenary/Agenda/';
const SCHEDULE_DIR = 'https://www.3gpp.org/ftp/tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Inbox/Drafts/Plenary/Schedule/';
const REV9 = AGENDA_DIR + 'SA4%23138%20Tdoc%20allocation%20rev9.docx';
{
  const PL = path.join(FIX, 'sa4-138-plenary');
  const agendaHtml = fs.readFileSync(path.join(PL, 'agenda-folder-2026-11-23.html.txt'), 'utf8');
  const scheduleHtml = fs.readFileSync(path.join(PL, 'schedule-folder-2026-11-23.html.txt'), 'utf8');
  const rev9 = fs.readFileSync(FREV9);
  const MAIN = { SA4_BOOTSTRAP_STATE: 'done', MEETING_TYPE: 'main', MEETING_NAME: 'SA4#138', MEETING_ID: '60780', REPORT_SUFFIX: 'MBS', MEETING_DATE: 'November 16, 2026',
    FTP_BASE: 'https://www.3gpp.org/ftp/tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Docs/', TDOC_LIST_URL: 'https://www.3gpp.org/ftp/tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Docs/TDoc_List_Meeting_SA4%23138.xlsx', AGENDA_TDOC: 'S4-261857' };
  const AGENDA_138 = JSON.parse(fs.readFileSync(path.join(FIX, 'agenda-S4-261857.google-items.json'), 'utf8')).items.map((i) => ({ number: i.number, title: i.title, level: i.level, heading: 'NORMAL', text: '' }));
  const m = templateReport({ props: MAIN, agenda: AGENDA_138, tdocs: list60780, tableSeparators: true, endParagraph: true });
  const cache = {};
  m.s.CacheService = { getDocumentCache: () => ({ get: (k) => cache[k] || null, put: (k, v) => { cache[k] = v; } }) };
  m.s.Utilities.unzip = unzip;
  m.s.Utilities.base64EncodeWebSafe = (s) => Buffer.from(String(s)).toString('base64').replace(/\+/g, '-').replace(/\//g, '_');
  m.build(); m.update();
  const fetched = [];
  const realFetch = m.s.UrlFetchApp.fetch;
  m.s.UrlFetchApp = { fetch: (url, o) => {
    fetched.push(url);
    if (url === AGENDA_DIR) return { getResponseCode: () => 200, getContentText: () => agendaHtml };
    if (url === SCHEDULE_DIR) return { getResponseCode: () => 200, getContentText: () => scheduleHtml };
    if (url === REV9) return { getResponseCode: () => 200, getBlob: () => makeBlob(rev9) };
    return realFetch(url, o);
  } };
  const M0 = dump(m);
  const MP0 = props(m);
  const d = m.exec(() => m.s.meetingControlData());
  const reportAgenda = {};
  m.order().forEach((n) => { reportAgenda[n] = m.tdoc(n).agenda; });
  check('the MBS report of SA4#138: the 70 real TDocs of 8.4-8.9', [m.order().length, Array.from(new Set(m.order().map((n) => m.tdoc(n).agenda))).sort()], [70, ['8.4', '8.5', '8.6', '8.7', '8.8', '8.9']]);
  check('Meeting Control: no error; one Docs API read; rev9 of the real Agenda folder, the four schedule files; AHG candidates',
    [d.errors, d.timing.via, d.sources.agenda.file, d.sources.agenda.rev, d.sources.schedule.files.length, d.sources.candidates.length > 5, d.isAdhoc], [[], 'docs-api', 'SA4#138 Tdoc allocation rev9.docx', 9, 4, true, false]);
  check('the proposals: each a TDoc of the report, "from" its agenda item in the list, never ambiguous-as-proposed', d.proposals.every((p) => reportAgenda[p.tdoc] === p.from && (p.kind !== 'proposed' || p.to.indexOf(',') === -1)), true);
  check('... the proposals of rev9 against the list of 2026-12-01', d.proposals.map((p) => [p.tdoc, p.from, p.to, p.kind]), PROPOSALS_EXPECTED);
  check('... the rows: every tagged TDoc is one of the report\'s, no duplicate', [d.rows.every((x) => reportAgenda[x.tdoc] !== undefined), new Set(d.rows.map((x) => x.tdoc)).size === d.rows.length], [true, true]);
  check('read-only: the document and the report state unchanged; the plenary folders were read', [dump(m) === M0, JSON.stringify(props(m)) === JSON.stringify(MP0), fetched.some((u) => u === AGENDA_DIR), fetched.some((u) => u === SCHEDULE_DIR)], [true, true, true, true]);
}
{
  // The AHG report of B (upload rule again): no plenary folder fetched, no error, its sessions.
  const fetched = [];
  const realFetch = r.s.UrlFetchApp.fetch;
  r.s.UrlFetchApp = { fetch: (url, o) => { fetched.push(url); return realFetch(url, o); } };
  const before = dump(r);
  const P = props(r);
  const d = r.exec(() => r.s.meetingControlData());
  check('Meeting Control on the AHG report: ad-hoc, no plenary folder fetched (nothing fetched at all), no error, its two sessions',
    [d.isAdhoc, fetched, d.errors, !!d.sources.skipped, d.sessions, d.timing.via], [true, [], [], true, { rule: 'upload', carryOn: false, count: 2, codes: { s1: 'A01', s2: 'A02' } }, 'docs-api']);
  check('... read-only', [dump(r) === before, JSON.stringify(props(r)) === JSON.stringify(P)], [true, true]);
  r.s.UrlFetchApp = { fetch: realFetch };

  // The Portal serves the other meeting's list (2026-11-25): the identity check refuses it; nothing is written.
  const own = r.tdocs.slice();
  r.tdocs.length = 0; listOther.forEach((t) => r.tdocs.push(t));
  r.listAgenda = null;
  const errorOf = (fn) => { try { fn(); return 'no error'; } catch (e) { return e.message; } };
  const REFUSED = 'The TDoc list was not used: it could not be shown to be the list of this meeting (it has no row for S4aP260149, the agenda TDoc of this meeting -- it may be the list of another meeting)';
  r.mark();
  const refused = r.update();
  check('the other meeting\'s list (36 TDocs, none of this meeting): the update refused with the words of the live run, said "not updated"',
    [r.tdocs.length, r.tdocs.some((t) => list86178.some((u) => u.id === t.id)), refused.success, refused.notUpdated, r.logs.some((l) => l === 'TDoc list identity: REFUSED -- ' + REFUSED)], [36, false, false, true, true]);
  check('... the preview of the rule and of carry-forward refused too, nothing stamped', [errorOf(() => r.exec(() => r.s.previewAdhocSessionRule())), errorOf(() => r.exec(() => r.s.previewAdhocCarryForward()))], [REFUSED, REFUSED]);
  check('... nothing written: the document and the report state unchanged', [dump(r) === before, JSON.stringify(props(r)) === JSON.stringify(P)], [true, true]);
  r.tdocs.length = 0; own.forEach((t) => r.tdocs.push(t));
  r.listAgenda = 'S4aP260149';
  r.update();
  check('the meeting\'s own list again: the update runs, the document as before', dump(r) === before, true);
}

// ====================================================================== E
console.log('E. code rollback over the C-updated document (q: carry-forward on, reservation rule, typed Minutes)');
{
  const git = (spec) => { try { return execFileSync('git', ['show', spec], { cwd: ROOT, maxBuffer: 1 << 28, stdio: ['ignore', 'pipe', 'ignore'] }).toString('utf8'); } catch (e) { return null; } };
  const B = git('e12c7f7a8d59766b232458d448675696279876d1:Code.js');
  const PROD = git('b7299c12d12befe089070379ba5f50541d5dd929:Code.js');
  if (!B || !PROD) { failures++; console.log('  FAIL the older code (e12c7f7, b7299c1) is not in this repository: the rollback (E) is not tested'); }
  else {
    const PC = props(q);
    // What the C document is without the C settings: the upload rule, no carry shown -- Q0 (before carry-forward).
    const run = (code) => templateReport({ sameDocumentAs: q, code: code, props: AHG, agenda: AHG_AGENDA, tableSeparators: true, endParagraph: true });
    const b = run(B);
    b.update();
    const DB = dump(b);
    check('phase B over it: the Session column by upload, the carries not shown (the settings unused) -- the document of before carry-forward; Minutes kept',
      [DB === Q0, JSON.stringify(sessionColumn(b)) === JSON.stringify(qUpload), qTypedKept(b)], [true, true, true]);
    check('... the C settings left as they were (unused, not removed)', ['ADHOC_SESSION_RULE', 'ADHOC_CARRY_FORWARD_MODE', 'ADHOC_CARRY_FORWARD'].map((k) => b.docProps.getProperty(k) === PC[k]), [true, true, true]);
    b.update();
    check('... a second phase B update: stable', [dump(b) === DB, b.lastExecDirty], [true, false]);
    const t = run(PROD);
    t.update();
    const DT = dump(t);
    check('T-2026.10.33 over it: the same document (Session by upload), Minutes kept', [DT === Q0, qTypedKept(t)], [true, true]);
    t.update();
    check('... a second T-2026.10.33 update: stable', [dump(t) === DT, t.lastExecDirty], [true, false]);
    const c = run(undefined);
    c.update();
    check('2.30.0 again: the C document comes back (carries and reservation rule shown), Minutes kept', [dump(c) === QC, qTypedKept(c)], [true, true]);
  }
}

const secs = ((Date.now() - T0) / 1000).toFixed(1);
console.log(`\n${checks} checks, ${secs} s`);
if (failures) { console.log(`\n${failures} check(s) FAILED`); process.exit(1); }
console.log('\nAll checks passed.');
