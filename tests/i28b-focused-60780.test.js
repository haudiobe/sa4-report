/**
 * Issue #28, phase B (2.29.0 candidate, PR #30): focused tests of the provisional revision records on the REAL TDoc
 * list of SA4#138 (meeting 60780, 616 TDocs, tests/fixtures/tdoc-list-60780/, refused unless its SHA-256 is the frozen
 * one). Real pairs of that list; "before 3GU registers the revision" is that list without the successor's row and
 * without the original's "Revised to" (the original then "available"); "registered" is the successor's real row with
 * the Status 3GU gives a new TDoc ("reserved"); then the list as it is. The REAL Build Report from Scratch and the REAL
 * update run over a fake document and Docs API (tests/helpers/template-report.js). Nothing of Google, no network.
 *
 *   0. the fixture: hash, rows, the pairs it has.
 *   1. a record waits while the revision is not in the list: nothing written to any TDoc table; the update converges.
 *   2. the revision registered: the decision written into its table exactly once; typed Minutes / E-mail Discussion
 *      kept in both tables; the list of 2026-12-01 afterwards changes nothing.
 *   3. conflicts: the revision decided by hand already; a real original with two revisions (S4-262144, MBS) -- nothing written.
 *   4. cancel before the transfer; undo after it.
 *   5. several real pairs in one update, with Goes to Plenary: a chain A -> B -> C (to C), the revision outside the
 *      report's agenda (waits), a chain ending in a withdrawn revision (S4-261941, Liaison: conflict, nothing written).
 *   6. never registered: closed with an outcome and a reason -> information in Close Report, not blocking.
 *   7. code rollback: phase A (416875b) and T-2026.10.33 (b7299c1) over the updated document: the records ignored and
 *      kept, the tables and typed text unchanged; the candidate again afterwards: converged.
 */
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const crypto = require('crypto');
const { execFileSync } = require('child_process');
const { templateReport } = require('./helpers/template-report.js');

let failures = 0;
function check(name, actual, expected) {
  const a = JSON.stringify(actual);
  const e = JSON.stringify(expected);
  if (a === e) console.log(`  ok   ${name}`);
  else { failures++; console.log(`  FAIL ${name}\n         expected ${e}\n         actual   ${a}`); }
}

const ROOT = path.join(__dirname, '..');
const FIXTURE = path.join(__dirname, 'fixtures', 'tdoc-list-60780', 'TDoc_List_Meeting_SA4#138-2026-12-01.xlsx');
const FIXTURE_SHA256 = '1f578eec96a8e82775d2cf37ea4ddee292cd80cef731eedfe6abb3471e29c0ff';
const started = Date.now();

// ====================================================================== the list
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
/** The first sheet of an xlsx as rows of cell values (as Sheet.getDataRange().getValues() gives them: strings and numbers). */
function xlsxRows(buf) {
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

console.log('0. the fixture: the TDoc list of SA4#138 of 2026-12-01');
const BYTES = fs.readFileSync(FIXTURE);
const sha = crypto.createHash('sha256').update(BYTES).digest('hex');
check('its SHA-256 is the frozen one', sha, FIXTURE_SHA256);
if (sha !== FIXTURE_SHA256) { console.log('\nThe fixture is not the frozen list; nothing else is tested.\n1 check(s) FAILED'); process.exit(1); }
const ROWS = xlsxRows(BYTES);
const HEAD = ROWS[0];
const col = (name) => HEAD.indexOf(name);
const ids = (text) => String(text || '').split(/[,;\s]+/).filter(Boolean);
/** The real list as TDocs of the helper (its columns: TDoc, Title, Type, Agenda item, TDoc Status, Is revision of, Revised to, Release, Related WIs). */
const REAL = ROWS.slice(1).filter((r) => String(r[0]).trim()).map((r) => ({ id: String(r[0]), title: String(r[col('Title')]), type: String(r[col('Type')]), agenda: String(r[col('Agenda item')]), status: String(r[col('TDoc Status')]),
  isRevisionOf: String(r[col('Is revision of')]), revisedTo: String(r[col('Revised to')]), uploaded: r[col('Uploaded')] !== '', Release: String(r[col('Release')]), 'Related WIs': String(r[col('Related WIs')]) }));
const BY = {};
REAL.forEach((t) => { BY[t.id] = t; });
{
  const revised = REAL.filter((t) => t.revisedTo);
  check('the sheet: a header, 616 TDocs and one empty last row (skipped, as the report skips it)', [ROWS.length, ROWS[ROWS.length - 1].every((v) => v === '')], [618, true]);
  check('616 TDocs; 188 with "Revised to", 186 of them name one TDoc of the list', [REAL.length, revised.length, revised.filter((t) => BY[t.revisedTo]).length], [616, 188, 186]);
  const pair = (a, b) => [BY[a].revisedTo, BY[b].isRevisionOf, BY[b].status];
  check('the pairs used: both directions in the list, the revision\'s Status of 2026-12-01',
    [pair('S4-261887', 'S4-262313'), pair('S4-261923', 'S4-262406'), pair('S4-262001', 'S4-262009'), pair('S4-262009', 'S4-262402'), pair('S4-261990', 'S4-262424'), pair('S4-262469', 'S4-262471'), BY['S4-262144'].revisedTo, [BY['S4-262301'].status, BY['S4-262302'].status]],
    [['S4-262313', 'S4-261887', 'agreed'], ['S4-262406', 'S4-261923', 'agreed'], ['S4-262009', 'S4-262001', 'revised'], ['S4-262402', 'S4-262009', 'agreed'], ['S4-262424', 'S4-261990', 'agreed'], ['S4-262471', 'S4-262469', 'withdrawn'], 'S4-262301, S4-262302', ['withdrawn', 'revised']]);
}

/**
 * A version of the real list: `hidden` TDocs not registered yet (no row; not named in any "Revised to"; an original
 * left without a revision is "available"), `reserved` TDocs just registered (Status "reserved", no "Revised to" of
 * their own unless it names a registered TDoc).
 */
function listAt(hidden, reserved) {
  const h = new Set(hidden || []);
  const res = new Set(reserved || []);
  return REAL.filter((t) => !h.has(t.id)).map((t) => {
    const x = Object.assign({}, t);
    const named = ids(x.revisedTo);
    const kept = named.filter((id) => !h.has(id));
    if (kept.length !== named.length) { x.revisedTo = kept.join(', '); if (!kept.length && x.status === 'revised') x.status = 'available'; }
    if (res.has(x.id)) x.status = 'reserved';
    return x;
  });
}

// ====================================================================== the report
const AGENDA_138 = JSON.parse(fs.readFileSync(path.join(ROOT, 'tests', 'fixtures', 'agenda-S4-261857.google-items.json'), 'utf8')).items
  .map((i) => ({ number: i.number, title: i.title, level: i.level, heading: 'NORMAL', text: '' }));
const MAIN = { SA4_BOOTSTRAP_STATE: 'done', MEETING_TYPE: 'main', MEETING_NAME: 'SA4#138', MEETING_ID: '60780', MEETING_DATE: 'November 16, 2026',
  FTP_BASE: 'https://www.3gpp.org/ftp/tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Docs/', TDOC_LIST_URL: 'https://www.3gpp.org/ftp/tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Docs/TDoc_List_Meeting_SA4%23138.xlsx',
  AGENDA_TDOC: 'S4-261857' };
const YES = '☑ Yes';
const PROVISIONAL = /revision is expected|could not be transferred|set it by hand|undoing|by the last update|revision expected/;

/** One report of SA4#138 (`suffix`: 6G = agenda 11.x, MBS = 8.x, Liaison = 5.x) over a version of the real list. */
function report(suffix, list, more) {
  const r = templateReport(Object.assign({ props: Object.assign({}, MAIN, { REPORT_SUFFIX: suffix }), agenda: AGENDA_138, tdocs: list, columns: ['Release', 'Related WIs'], tableSeparators: true, endParagraph: true }, more || {}));
  r.s.HtmlService = { createHtmlOutput: (html) => { const out = { setWidth: () => out, setHeight: () => out, getContent: () => html }; return out; } };
  r.ui.showModalDialog = () => {};
  r.s.Session.getActiveUser = () => ({ getEmail: () => 'rapporteur@example.org' });
  r.record = (input) => r.exec(() => r.s.saveExpectedRevision(Object.assign({ plenary: '', agenda: '', successor: '' }, input)));
  r.change = (action, original, details) => r.exec(() => r.s.changeExpectedRevision(action, original, details));
  r.rec = (id) => JSON.parse(r.docProps.getProperty('PROVREV_' + id) || 'null');
  r.log = () => JSON.parse(r.docProps.getProperty('PROVREV_LOG') || '[]');
  r.close = () => r.exec(() => r.s.closeReportCore_());
  r.closeProblems = () => r.close().problems.filter((p) => PROVISIONAL.test(p));
  /** The TDoc list of the next update. */
  r.list = (l) => { r.tdocs.splice(0, r.tdocs.length); l.forEach((t) => r.tdocs.push(Object.assign({}, t))); };
  r.type = (id, label, text) => r.user(() => r.api.cellOf(id, label).setText(text));
  return r;
}

/** Every TDoc table as its texts, and every Status as shown (dropdowns included): what the rapporteur sees. */
function tables(r) {
  const out = {};
  r.tdocTables().forEach((t) => {
    const id = t.getRow(0).getCell(1).getText().replace(/\s*\(revision of [^)]*\)\s*$/, '');
    const rows = [];
    for (let i = 0; i < t.getNumRows(); i++) { const row = t.getRow(i); const cells = []; for (let c = 0; c < row.getNumCells(); c++) cells.push(row.getCell(c).getText()); rows.push(cells.join(' | ')); }
    out[id] = rows.join(' / ') + ' # ' + r.shown(id);
  });
  return out;
}
/** The TDocs whose tables differ between two snapshots (at most 6 named). */
function changed(a, b) {
  return Object.keys(Object.assign({}, a, b)).filter((k) => a[k] !== b[k]).slice(0, 6);
}
const provState = (r) => { const all = r.docProps.getProperties(); const out = {}; Object.keys(all).filter((k) => /^PROVREV_|^PLENARY_/.test(k)).sort().forEach((k) => { out[k] = all[k]; }); return out; };
const written = (r, id) => r.log().filter((e) => e.t === id && e.a === 'written').length;

// ====================================================================== 1 + 2 + 3 + 4 + 6 (one 6G report: agenda 11.x)
// Before 3GU registers them: the revisions of S4-261887, S4-261923, S4-262079, S4-262208, S4-262218.
const P = { a: ['S4-261887', 'S4-262313'], c: ['S4-261923', 'S4-262406'], x: ['S4-262079', 'S4-262315'], u: ['S4-262208', 'S4-262404'], n: ['S4-262218', 'S4-262407'] };
const HIDDEN = Object.keys(P).map((k) => P[k][1]);
const r = report('6G', listAt(HIDDEN));
r.build(); r.update();
const CHECKPOINTS = {};

console.log('1. a record while the revision is not in the list: nothing written, the update converges');
{
  check('before: S4-261887 in the report, "available", no revision; S4-262313 neither in the list nor in the report',
    [!!r.table('S4-261887'), r.shown('S4-261887'), !!r.tdoc('S4-262313'), !!r.table('S4-262313'), r.field('S4-261887', 'Disposition')], [true, 'dropdown:available', false, false, '']);
  r.type('S4-261887', 'Minutes', 'Presented by the source. Agreed with the changes discussed; a revision is to be provided.');
  r.type('S4-261887', 'E-mail Discussion', 'Thread on the reflector, 2026-11-17 (typed).');
  const t0 = tables(r);
  const said = r.record({ original: 'S4-261887', decision: 'agreed' });
  check('recorded: said, pending; no TDoc table changed by recording (the original keeps "available")',
    [/Recorded: the revision of S4-261887 is to be "agreed"/.test(said), r.rec('S4-261887').state, changed(t0, tables(r)), r.shown('S4-261887')], [true, 'pending', [], 'dropdown:available']);
  r.update();
  const t1 = tables(r); const p1 = provState(r);
  check('the update: waits, says why; still nothing written in any of the ' + Object.keys(t1).length + ' TDoc tables',
    [r.rec('S4-261887').state, r.rec('S4-261887').reason, changed(t0, t1), written(r, 'S4-261887')], ['pending', 'no revision is registered in 3GU yet', [], 0]);
  check('Close Report blocks on it (as of the last update)', r.closeProblems().filter((p) => /^S4-261887: a revision is expected \("agreed"\)/.test(p)).length, 1);
  r.update();
  check('a second update changes nothing: the tables, the records and the log as after the first', [changed(t1, tables(r)), JSON.stringify(provState(r)) === JSON.stringify(p1)], [[], true]);
}

console.log('2. the revision registered: written into its table exactly once; typed text kept');
{
  r.list(listAt(HIDDEN.filter((id) => id !== 'S4-262313'), ['S4-262313']));
  const before = tables(r);
  const u = r.update();
  check('3GU registers S4-262313 ("Is revision of S4-261887"): its table made, "agreed" written into it, the original "revised"',
    [!!r.table('S4-262313'), r.shown('S4-262313'), r.shown('S4-261887'), r.rec('S4-261887').state, r.rec('S4-261887').to, /^1 written/.test(u.revisionsExpected)], [true, 'dropdown:agreed', 'dropdown:revised', 'transferring', 'S4-262313', true]);
  check('the original\'s typed Minutes and E-mail Discussion kept', [r.field('S4-261887', 'Minutes'), r.field('S4-261887', 'E-mail Discussion')],
    ['Presented by the source. Agreed with the changes discussed; a revision is to be provided.', 'Thread on the reflector, 2026-11-17 (typed).']);
  check('no other TDoc table changed by it', changed(before, tables(r)).filter((id) => id !== 'S4-262313' && id !== 'S4-261887'), []);
  r.type('S4-262313', 'Minutes', 'Revision of S4-261887; agreed (typed in the revision).');
  r.type('S4-262313', 'E-mail Discussion', 'Revision thread (typed).');
  r.update();
  check('the next update confirms it: transferred; written once', [r.rec('S4-261887').state, written(r, 'S4-261887'), r.closeProblems().filter((p) => /S4-261887/.test(p))], ['transferred', 1, []]);
  // The list as it is on 2026-12-01: S4-262313 "agreed" by MCC as well.
  r.list(listAt(HIDDEN.filter((id) => id !== 'S4-262313')));
  r.update();
  const t2 = tables(r); const p2 = provState(r);
  r.update(); r.update();
  check('with the list of 2026-12-01, two more updates: nothing changes (tables, records, log); still written once',
    [changed(t2, tables(r)), JSON.stringify(provState(r)) === JSON.stringify(p2), written(r, 'S4-261887'), r.shown('S4-262313'), r.shown('S4-261887')], [[], true, 1, 'dropdown:agreed', 'dropdown:revised']);
  check('typed Minutes / E-mail Discussion of both tables kept',
    [r.field('S4-261887', 'Minutes'), r.field('S4-261887', 'E-mail Discussion'), r.field('S4-262313', 'Minutes'), r.field('S4-262313', 'E-mail Discussion')],
    ['Presented by the source. Agreed with the changes discussed; a revision is to be provided.', 'Thread on the reflector, 2026-11-17 (typed).', 'Revision of S4-261887; agreed (typed in the revision).', 'Revision thread (typed).']);
  r.user(() => r.api.pick('S4-262313', 'noted'));
  r.update();
  check('exactly once: a later hand change of S4-262313 stays', [r.shown('S4-262313'), r.rec('S4-261887').state, written(r, 'S4-261887')], ['dropdown:noted', 'transferred', 1]);
  r.user(() => r.api.pick('S4-262313', 'agreed'));
  r.update();
}

console.log('3. conflicts: nothing written');
{
  // S4-262406 registered and decided by hand ("noted") before the rapporteur records "agreed" for S4-261923.
  r.list(listAt(HIDDEN.filter((id) => ['S4-262313', 'S4-262406'].indexOf(id) === -1), ['S4-262406']));
  r.update();
  r.user(() => r.api.pick('S4-262406', 'noted'));
  r.type('S4-262406', 'Minutes', 'Noted (typed before the record).');
  r.update();
  const t0 = tables(r);
  r.record({ original: 'S4-261923', decision: 'agreed' });
  r.update();
  check('the revision already "noted" by hand: conflict, said; S4-262406 kept "noted"; no table changed',
    [r.rec('S4-261923').state, /S4-262406 is already "noted" in the report \(decided before the transfer\); the recorded "agreed" was not written/.test(r.rec('S4-261923').reason), r.shown('S4-262406'), changed(t0, tables(r)), written(r, 'S4-261923')],
    ['conflict', true, 'dropdown:noted', [], 0]);
  check('Close Report blocks on the conflict', r.closeProblems().some((p) => /^S4-261923: /.test(p)), true);
  r.update();
  check('the next update: the same conflict, nothing written, the log not repeated', [changed(t0, tables(r)), r.log().filter((e) => e.t === 'S4-261923' && e.a === 'conflict').length], [[], 1]);
  r.change('cancel', 'S4-261923', { reason: 'Decided as noted in the session; record not needed.' });
  CHECKPOINTS.conflictTables = tables(r);
}
{
  // A real original with two revisions in the list: S4-262144 (8.7) -> S4-262301 (withdrawn), S4-262302 (revised to S4-262397).
  const hide = ['S4-262301', 'S4-262302', 'S4-262397'];
  const m = report('MBS', listAt(hide));
  m.build(); m.update();
  m.record({ original: 'S4-262144', decision: 'agreed' });
  m.update();
  const t0 = tables(m);
  check('MBS: S4-262144 before its revisions: waits', [m.rec('S4-262144').state, m.shown('S4-262144')], ['pending', 'dropdown:available']);
  m.list(REAL);
  m.update(); m.update();
  const t1 = tables(m);
  check('the list of 2026-12-01 names two revisions: conflict ("2 successors"), never a guess',
    [m.rec('S4-262144').state, /S4-262144 has 2 successors in the TDoc list \(S4-262301, S4-262302\): choose one/.test(m.rec('S4-262144').reason), written(m, 'S4-262144')], ['conflict', true, 0]);
  check('neither revision written: they show the list\'s Status; Close Report blocks',
    [m.shown('S4-262301'), m.shown('S4-262302'), m.closeProblems().some((p) => /^S4-262144: /.test(p))], ['dropdown:withdrawn', 'dropdown:revised', true]);
  // Control: the same report and list without the record give the same tables.
  const c = report('MBS', listAt(hide));
  c.build(); c.update(); c.list(REAL); c.update(); c.update();
  check('the tables are those of the same report without the record (only the list wrote them)', changed(tables(c), t1), []);
  check('... and the record changed nothing while waiting', changed(t0, tables((() => { const z = report('MBS', listAt(hide)); z.build(); z.update(); z.update(); return z; })())), []);
}

console.log('4. cancel before the transfer, undo after it');
{
  r.record({ original: 'S4-262079', decision: 'agreed' });
  r.record({ original: 'S4-262208', decision: 'agreed' });
  r.update();
  const said = r.change('cancel', 'S4-262079', { reason: 'Recorded for the wrong contribution.' });
  check('cancelled while waiting: said, the reason kept', [/Cancelled: nothing will be transferred for S4-262079/.test(said), r.rec('S4-262079').state, r.rec('S4-262079').resolution.reason], [true, 'cancelled', 'Recorded for the wrong contribution.']);
  r.list(listAt(['S4-262407'], ['S4-262315', 'S4-262404']));
  r.update();
  check('both revisions registered: the cancelled one not written (S4-262315 "reserved"), the other written',
    [r.shown('S4-262315'), r.rec('S4-262079').state, written(r, 'S4-262079'), r.shown('S4-262404'), r.rec('S4-262208').state], ['dropdown:reserved', 'cancelled', 0, 'dropdown:agreed', 'transferring']);
  r.type('S4-262404', 'Minutes', 'Typed in the revision before the undo.');
  r.update();
  check('confirmed', r.rec('S4-262208').state, 'transferred');
  const undo = r.change('undo', 'S4-262208');
  check('undo asked: done by the next update', [/The next update sets S4-262404 back to "reserved"/.test(undo), r.rec('S4-262208').state], [true, 'undo']);
  r.update();
  check('the next update sets S4-262404 back to "reserved"', [r.shown('S4-262404'), r.rec('S4-262208').state], ['dropdown:reserved', 'undoing']);
  r.update();
  const t0 = tables(r);
  check('the one after confirms it: undone; typed Minutes kept; the original stays "revised" (as the list says)',
    [r.rec('S4-262208').state, r.field('S4-262404', 'Minutes'), r.shown('S4-262208')], ['undone', 'Typed in the revision before the undo.', 'dropdown:revised']);
  r.update();
  check('further updates: nothing (written once, undone once)', [changed(t0, tables(r)), written(r, 'S4-262208'), r.log().filter((e) => e.t === 'S4-262208' && e.a === 'undone').length], [[], 1, 1]);
  const refuse = (fn) => { try { fn(); return 'done'; } catch (e) { return e.message; } };
  check('undo of a cancelled record, cancel of an undone one: refused', [/only a transfer can be undone/.test(refuse(() => r.change('undo', 'S4-262079'))), /only a record that waits/.test(refuse(() => r.change('cancel', 'S4-262208', { reason: 'second thoughts, too late' })))], [true, true]);
}

console.log('6. never registered: closed with an outcome and a reason, information in Close Report');
{
  r.record({ original: 'S4-262218', decision: 'agreed', successor: 'S4-262407' });
  r.update();
  const t0 = tables(r);
  check('waiting for S4-262407: Close Report blocks', [r.rec('S4-262218').state, r.closeProblems().filter((p) => /^S4-262218: a revision is expected/.test(p)).length], ['pending', 1]);
  const said = r.change('resolve', 'S4-262218', { outcome: 'not-submitted', reason: 'The source did not provide the revision before the end of the meeting.' });
  const rec = r.rec('S4-262218');
  check('resolved: outcome, reason, who and the state before are kept; nothing written into the document',
    [/Resolved without a revision/.test(said), rec.state, rec.resolution.outcome, rec.resolution.by, /^pending/.test(rec.resolution.before), r.log()[0].a, changed(t0, tables(r))],
    [true, 'resolved', 'not-submitted', 'rapporteur@example.org', true, 'resolved', []]);
  const res = r.close();
  check('Close Report: not blocking; under Information with the outcome and the reason',
    [r.closeProblems().filter((p) => /S4-262218/.test(p)), res.informationNotes.filter((n) => /^S4-262218: the revision expected \("agreed"\) was closed without a transfer -- the revision was never submitted or registered: "The source did not provide the revision before the end of the meeting\." \(rapporteur@example\.org, /.test(n)).length],
    [[], 1]);
  check('the other closed records are information too (S4-261923 cancelled from a conflict, S4-262079 cancelled)',
    ['S4-261923', 'S4-262079'].map((id) => res.informationNotes.some((n) => n.indexOf(id + ': ') === 0 && /cancelled/.test(n))), [true, true]);
  check('no provisional record blocks Close Report now', r.closeProblems(), []);
  // The list of 2026-12-01 after all: S4-262407 there (MCC "agreed"); the resolved record is never transferred.
  r.list(REAL);
  r.update(); r.update();
  check('S4-262407 registered afterwards: nothing transferred, the record stays resolved', [r.rec('S4-262218').state, written(r, 'S4-262218'), r.shown('S4-262407')], ['resolved', 0, 'dropdown:agreed']);
}

console.log('5. several real pairs in one update, with Goes to Plenary');
{
  // S4-261888 -> S4-262332 (agreed), S4-261956 -> S4-262160 (noted), S4-262005 -> S4-262409 (approved),
  // S4-262001 -> S4-262009 -> S4-262402 (a chain), S4-261990 -> S4-262424 (registered under 16.7: no table in a 6G report).
  const hide = ['S4-262332', 'S4-262160', 'S4-262409', 'S4-262009', 'S4-262402', 'S4-262424'];
  const g = report('6G', listAt(hide));
  g.build(); g.update();
  g.exec(() => g.s.setUpGoesToPlenary()); g.update();
  g.type('S4-262001', 'Minutes', 'Agreed with changes; r1 and r2 expected (typed).');
  g.record({ original: 'S4-261888', decision: 'agreed', plenary: 'yes', agenda: '15.4' });
  g.record({ original: 'S4-261956', decision: 'noted' });
  g.record({ original: 'S4-262005', decision: 'approved', plenary: 'no' });
  g.record({ original: 'S4-262001', decision: 'agreed', plenary: 'yes', agenda: '15.4', successor: 'S4-262009' });
  g.record({ original: 'S4-261990', decision: 'agreed' });
  g.update();
  check('five records, all waiting; nothing written', [['S4-261888', 'S4-261956', 'S4-262005', 'S4-262001', 'S4-261990'].map((id) => g.rec(id).state), g.log().filter((e) => e.a === 'written').length], [['pending', 'pending', 'pending', 'pending', 'pending'], 0]);
  // All registered at once; the chain with both generations (S4-262009 already revised to S4-262402).
  const reg = listAt([], ['S4-262332', 'S4-262160', 'S4-262409', 'S4-262402', 'S4-262424']);
  g.list(reg);
  const u = g.update();
  check('one update: four written, the chain to its newest revision S4-262402 (not the middle one), one waiting',
    [u.revisionsExpected, ['S4-261888', 'S4-261956', 'S4-262005', 'S4-262001'].map((id) => g.rec(id).to), g.shown('S4-262009'), g.rec('S4-261990').state],
    ['4 written, 0 transferred, 1 waiting for 3GU, 0 conflict(s)', ['S4-262332', 'S4-262160', 'S4-262409', 'S4-262402'], 'dropdown:revised', 'pending']);
  check('each revision shows its decision', ['S4-262332', 'S4-262160', 'S4-262409', 'S4-262402'].map((id) => g.shown(id)), ['dropdown:agreed', 'dropdown:noted', 'dropdown:approved', 'dropdown:agreed']);
  check('the Plenary choice and agenda item travel with the decision (new compact rows)',
    [g.api.compactOf('S4-262332').plenary, g.api.compactOf('S4-262332').ai, g.api.compactOf('S4-262402').plenary, g.api.compactOf('S4-262402').ai, g.api.compactOf('S4-262409').plenary === YES],
    [YES, 'A.I.: 15.4', YES, 'A.I.: 15.4', false]);
  // S4-262424 IS registered (at 16.7), but the update's list facts are the TDocs of the report's own agenda (11.x), so
  // the reason says "not registered yet" (since 2026-12-02 the reason names both possibilities and the way out; the outcome -- wait, nothing written -- is safe).
  check('the revision outside the report\'s agenda (S4-262424 at 16.7): waits, nothing written; Close Report blocks until it is closed',
    [g.rec('S4-261990').state, g.rec('S4-261990').reason, !!g.table('S4-262424'), written(g, 'S4-261990'), g.closeProblems().some((p) => /^S4-261990: a revision is expected/.test(p))],
    ['pending', 'the TDoc list names S4-262424 as the revision; it is not among the TDocs of the agenda items of this report (not registered yet, or registered under another agenda item: then close the record)', false, 0, true]);
  check('the typed Minutes of the chain\'s original kept', g.field('S4-262001', 'Minutes'), 'Agreed with changes; r1 and r2 expected (typed).');
  g.update();
  g.list(REAL);
  g.update();
  const t1 = tables(g); const p1 = provState(g);
  g.update();
  check('confirmed; then the list of 2026-12-01: written once each, nothing changes any more',
    [['S4-261888', 'S4-261956', 'S4-262005', 'S4-262001'].map((id) => [g.rec(id).state, written(g, id)]), changed(t1, tables(g)), JSON.stringify(provState(g)) === JSON.stringify(p1)],
    [[['transferred', 1], ['transferred', 1], ['transferred', 1], ['transferred', 1]], [], true]);
}
{
  // Liaison (5.x): S4-261941 -> S4-262429 -> S4-262469 -> S4-262471, the newest revision withdrawn.
  const hide = ['S4-262429', 'S4-262469', 'S4-262471'];
  const l = report('Liaison', listAt(hide));
  l.build(); l.update();
  l.record({ original: 'S4-261941', decision: 'approved' });
  l.update();
  l.list(REAL);
  l.update(); l.update();
  check('Liaison: a chain whose newest revision S4-262471 is withdrawn: conflict, nothing written anywhere in it',
    [l.rec('S4-261941').state, written(l, 'S4-261941'), ['S4-262429', 'S4-262469', 'S4-262471'].map((id) => l.shown(id))],
    ['conflict', 0, ['dropdown:revised', 'dropdown:approved', 'dropdown:withdrawn']]);
  check('... the reason names the withdrawn revision', l.rec('S4-261941').reason, 'S4-262471 is already "withdrawn" in the report (decided before the transfer); the recorded "approved" was not written');
  const c = report('Liaison', listAt(hide));
  c.build(); c.update(); c.list(REAL); c.update(); c.update();
  check('... the tables are those of the same report without the record', changed(tables(c), tables(l)), []);
  l.change('resolve', 'S4-261941', { outcome: 'withdrawn', reason: 'S4-262469 was approved; its revision S4-262471 was withdrawn.' });
  check('closed as "withdrawn" with a reason: information, not blocking', [l.closeProblems(), l.close().informationNotes.some((n) => /^S4-261941: .*S4-262471 was withdrawn/.test(n))], [[], true]);
}

console.log('7. code rollback over the updated document: records ignored and kept, tables unchanged');
{
  const git = (spec) => { try { return execFileSync('git', ['show', spec], { cwd: ROOT, maxBuffer: 64 * 1024 * 1024, stdio: ['ignore', 'pipe', 'ignore'] }).toString('utf8'); } catch (e) { return null; } };
  // Recorded after MCC set the revision: "done" without a write. And one record still waiting during the rollback: a
  // TDoc of 11.x the list never revises.
  const WAIT = REAL.filter((t) => /^11\./.test(t.agenda) && !t.revisedTo && !t.isRevisionOf && t.status === 'noted')[0].id;
  const t9 = tables(r);
  r.record({ original: 'S4-262031', decision: 'agreed' });
  r.record({ original: WAIT, decision: 'agreed' });
  r.update();
  check('recorded after S4-262321 shows "agreed" already: transferred at once, nothing written', [r.rec('S4-262031').state, r.rec('S4-262031').to, written(r, 'S4-262031'), changed(t9, tables(r))], ['transferred', 'S4-262321', 0, []]);
  check('the candidate\'s document before the rollback (' + WAIT + ' waiting): records waiting, transferred, undone, cancelled, resolved',
    [WAIT, 'S4-261887', 'S4-262208', 'S4-262079', 'S4-261923', 'S4-262218'].map((id) => r.rec(id).state), ['pending', 'transferred', 'undone', 'cancelled', 'cancelled', 'resolved']);
  r.update();
  const t0 = tables(r); const p0 = provState(r);
  const typed = () => [r.field('S4-261887', 'Minutes'), r.field('S4-262313', 'Minutes'), r.field('S4-262313', 'E-mail Discussion'), r.field('S4-262406', 'Minutes'), r.field('S4-262404', 'Minutes')];
  const typed0 = typed();
  [['phase A (416875b)', '416875b55d49e57fe4fae1b2eced2e224dfb1bb4'], ['T-2026.10.33 (b7299c1)', 'b7299c12d12befe089070379ba5f50541d5dd929']].forEach(([name, commit]) => {
    const code = git(commit + ':Code.js');
    if (code === null) { failures++; console.log('  FAIL ' + commit + ' is not available: ' + name + ' rollback not tested'); return; }
    const old = report('6G', [], { code: code, sameDocumentAs: r });
    const runs = [old.update(), old.update()];
    check(name + ': the older code (no Revision Expected in it) runs its update over the document successfully',
      [typeof old.s.saveExpectedRevision, typeof old.s.syncProvisionalRevisionsOnUpdate_, runs.map((x) => x && x.success)], ['undefined', 'undefined', [true, true]]);
    check(name + ': two updates over the document: the records and Plenary keys untouched, no table changed, typed text kept',
      [JSON.stringify(provState(r)) === JSON.stringify(p0), changed(t0, tables(r)), typed()], [true, [], typed0]);
  });
  r.update(); r.update();
  check('the candidate again: converged (no table changed, the records as they were)', [changed(t0, tables(r)), JSON.stringify(provState(r)) === JSON.stringify(p0)], [[], true]);
}

const seconds = ((Date.now() - started) / 1000).toFixed(1);
console.log(`\n(${seconds} s)`);
if (failures) { console.log(`\n${failures} check(s) FAILED`); process.exit(1); }
console.log('\nAll checks passed.');
