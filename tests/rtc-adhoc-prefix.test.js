/**
 * The RTC ad-hoc TDoc series S4aR (2026-12-15).
 *
 * "RTC SWG Minutes – SA4-e (AH) RTC SWG post 138/1" (meeting 87020) could not be built: "The TDoc list was not used: it
 * could not be shown to be the list of this meeting (it has no TDoc)". Its Portal list has 17 TDocs, S4aR260158..174,
 * but the identifier registry (SA4_TDOC_FAMILIES) knew RTC only as A4aR, so no row of the list was a TDoc and the TDoc
 * list identity refused the list before its first-use (build) rule was reached. SA4_RTC/Docs/ holds S4aR documents from
 * 2022 to 2026 and, besides them, A4aR260033..097; both are RTC and both are recognized now.
 *
 * The identity rules are NOT changed: a list without a TDoc is still refused, and after the build every later list must
 * have the anchor's row (docs/TDOC_LIST_IDENTITY.md).
 *
 *   A.  the identifier: S4aR recognized, canonical spelling, A4aR unchanged
 *   B.  the identity rules on the real 87020 list (pure)
 *   C.  the real Build Report from Scratch and update on the real 87020 list: released T-2026.10.37 refuses, the fix builds;
 *       a later list of another meeting is still refused and changes nothing
 *   D.  the registry and the report family
 *
 * Run: node tests/rtc-adhoc-prefix.test.js
 */

const fs = require('fs');
const path = require('path');
const vm = require('vm');
const { execFileSync } = require('child_process');
const { loadCode } = require('./helpers/load-code.js');
const crypto = require('crypto');
const { templateReport } = require('./helpers/template-report.js');
const { makeBlob, unzip } = require('./helpers/fake-zip.js');
const { xlsx } = require('./helpers/fake-xlsx.js');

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

const LIST = JSON.parse(fs.readFileSync(path.join(__dirname, 'fixtures', 'meeting-87020-tdoc-list-2026-12-15.json'), 'utf8'));
const URL_87020 = 'https://portal.3gpp.org/ngppapp/GenerateDocumentList.aspx?meetingId=87020';
const CFG = { MEETING_ID: '87020', TDOC_LIST_URL: URL_87020, AGENDA_TDOC: '' };
const REFUSED_NO_TDOC = 'The TDoc list was not used: it could not be shown to be the list of this meeting (it has no TDoc)';
/** The raw rows as the report reads them: the full Portal header, the 17 TDocs, the empty last row. */
const rawRows = (tdocs) => {
  const h = LIST.header;
  return [h].concat(tdocs.map((t) => h.map((c) => ({ TDoc: t.id, Type: t.type, 'Agenda item': t.agenda, 'TDoc Status': t.status, 'Reservation date': t.reservedAt, Uploaded: t.uploaded ? '46367.6' : '' })[c] || ''))).concat([h.map(() => '')]);
};
const ROWS = rawRows(LIST.tdocs);
// The T-2026.10.37 release commit (template-release/T-2026.10.37): the code that refused the list.
const RELEASED = execFileSync('git', ['show', '35e92aa3767023a84746b84ef9ff7abe5a000baa:Code.js'], { cwd: __dirname, encoding: 'utf8', maxBuffer: 1 << 28 });

// ====================================================================== A
console.log('A. the identifier');
{
  const { sandbox: s } = loadCode();
  const p = s.parseExactSA4DocumentId_('S4aR260158');
  check('S4aR260158 is a TDoc of the RTC ad-hoc series', [p.isValid, p.raw, p.family, p.familyKey, p.seriesCode, p.yearCode, p.sequence], [true, 'S4aR260158', 'adhoc', 'rtc-adhoc-s4', 'R', '26', '0158']);
  check('any casing gives the canonical spelling', s.parseExactSA4DocumentId_('s4ar260174').raw, 'S4aR260174');
  check('A4aR260097 is still recognized, as before (key rtc-adhoc)', [s.parseExactSA4DocumentId_('A4aR260097').raw, s.parseExactSA4DocumentId_('A4aR260097').familyKey], ['A4aR260097', 'rtc-adhoc']);
  check('exact: nothing before or after (XS4aR260158, S4aR2601580, S4aR26015)', ['XS4aR260158', 'S4aR2601580', 'S4aR26015'].map((v) => s.parseExactSA4DocumentId_(v).isValid), [false, false, false]);
  check('search: a revision suffix and a file name give the base document', [s.parseSA4DocumentId_('S4aR260158r1').raw, s.parseSA4DocumentId_('S4aR260160_Ericsson.docx').raw], ['S4aR260158', 'S4aR260160']);
  check('in free text (an e-mail subject)', s.findSA4DocumentIdsInText_('[DCE][4.5] S4aR260161 and A4aR260087 draft'), ['S4aR260161', 'A4aR260087']);
  check('the released code did not know S4aR (the defect)', loadCode({ code: RELEASED }).sandbox.parseExactSA4DocumentId_('S4aR260158').isValid, false);
}

// ====================================================================== B
console.log('B. the identity rules on the real 87020 list (17 TDocs, no agenda TDoc)');
{
  const released = loadCode({ code: RELEASED }).sandbox;
  ['build', 'update', 'read'].forEach((use) => check('released T-2026.10.37, ' + use + ': refused, "it has no TDoc" (the production error)', released.evaluateTdocListIdentity_(ROWS, CFG, null, [], use).error, REFUSED_NO_TDOC));
  const { sandbox: s } = loadCode();
  check('the list has the 17 TDocs', Object.keys(s.tdocListRawNumbers_(ROWS, 0)), LIST.tdocs.map((t) => t.id));
  const b = s.evaluateTdocListIdentity_(ROWS, CFG, null, [], 'build');
  check('build (first use): accepted, the anchor is the lowest uploaded TDoc', [b.ok, b.via, b.anchor], [true, 'build', { tdoc: 'S4aR260158', meetingId: '87020', tdocListUrl: URL_87020 }]);
  const u = s.evaluateTdocListIdentity_(ROWS, CFG, null, [], 'update');
  check('update without anchor and without TDoc tables: still refused (Build Report from Scratch takes the list)', [u.ok, /no TDoc table to compare it with/.test(u.error)], [false, true]);
  const saved = JSON.stringify({ tdoc: 'S4aR260158', meetingId: '87020', tdocListUrl: URL_87020, acceptedAt: '2026-12-15T21:00:00Z' });
  check('update with the anchor: accepted via the anchor', s.evaluateTdocListIdentity_(ROWS, CFG, saved, [], 'update').via, 'anchor');
  const other = rawRows([1, 2, 3, 4, 5].map((n) => ({ id: 'S4aR26000' + n, type: 'pCR', agenda: '4.5', status: 'available', uploaded: true })));
  check('another meeting\'s list (S4aR260001..005) with the anchor: refused', s.evaluateTdocListIdentity_(other, CFG, saved, [], 'update').error,
    'The TDoc list was not used: it could not be shown to be the list of this meeting (it has no row for S4aR260158, a TDoc of the list this meeting had before -- it may be the list of another meeting)');
  check('an anchor of another meeting ID is not used', s.evaluateTdocListIdentity_(ROWS, Object.assign({}, CFG, { MEETING_ID: '87021' }), saved, [], 'update').ok, false);
  check('report tables all in the list: accepted via the report', s.evaluateTdocListIdentity_(ROWS, CFG, null, ['S4aR260160', 'S4aR260158'], 'update').via, 'report');
  check('a report table not in the list: refused', /1 of the 2 TDocs of the report's TDoc tables are not in it \(S4aR260100\)/.test(s.evaluateTdocListIdentity_(ROWS, CFG, null, ['S4aR260158', 'S4aR260100'], 'update').error), true);
  check('a list without a TDoc is still refused, also for a build (no skeleton-only build)', s.evaluateTdocListIdentity_(rawRows([]), CFG, null, [], 'build').error, REFUSED_NO_TDOC);
}

// ====================================================================== C
console.log('C. the real Build Report from Scratch on the real 87020 list (uploaded agenda, no agenda TDoc, as the report)');
const PROPS = { MEETING_ID: '87020', MEETING_NAME: 'SA4-e (AH) RTC SWG post 138/1', REPORT_SUFFIX: 'RTC', TDOC_LIST_URL: URL_87020, AGENDA_TDOC: null,
  FTP_BASE: 'https://www.3gpp.org/ftp/TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_RTC/Docs/', MEETING_DATE: 'December 16, 2026' };
// A synthetic RTC agenda workbook with the two items the real list uses (4.4, 4.5).
const AGENDA_ROWS = [['Synthetic RTC SWG agenda', null], [null, null], ['4.0', 'RTC SWG meeting'], ['4.1', 'Opening of the session'], ['4.2', 'Approval of the agenda'],
  ['4.3', 'RTC topic A'], ['4.4', 'RTC topic B'], ['4.5', 'RTC topic C'], ['4.6', 'Close of the session']];
const WORKBOOK = xlsx({ sheets: [{ name: 'Feuil1', rows: AGENDA_ROWS }] }).toString('base64');
const signed = (buf) => Array.from(new Int8Array(buf.buffer, buf.byteOffset, buf.length));
/** The services the upload uses (as tests/i38-uploaded-agenda.test.js gives them), then Agenda Source… preview and Apply. */
function rtcReport(code) {
  const r = templateReport({ tdocs: LIST.tdocs.map((t) => Object.assign({}, t)), tableSeparators: true, endParagraph: true, props: PROPS, code: code });
  const U = r.s.Utilities;
  U.unzip = unzip;
  U.newBlob = (bytes, type, name) => makeBlob(Buffer.from(bytes), type, name);
  U.base64Decode = (b) => signed(Buffer.from(b, 'base64'));
  U.DigestAlgorithm = { SHA_256: 'SHA_256' };
  U.Charset = { UTF_8: 'UTF_8' };
  U.computeDigest = (alg, v) => signed(crypto.createHash('sha256').update(typeof v === 'string' ? Buffer.from(v, 'utf8') : Buffer.from(v)).digest());
  r.s.LockService = { getDocumentLock: () => ({ tryLock: () => true, releaseLock: () => {} }) };
  r.s.HtmlService = { createHtmlOutput: (html) => { const o = { setWidth: () => o, setHeight: () => o, getContent: () => html }; return o; } };
  r.s.DriveApp = { createFile: () => ({ getId: () => 'DRIVEfile1', setTrashed() {} }) };
  const doc = r.s.DocumentApp.getActiveDocument();
  const ranges = [];
  doc.getNamedRanges = (n) => ranges.filter((x) => x.name === n && x.el && doc.getBody()._children.indexOf(x.el) !== -1);
  doc.addNamedRange = (n, range) => { const x = { name: n, el: range && range.el, remove: () => ranges.splice(ranges.indexOf(x), 1) }; ranges.push(x); return x; };
  doc.newRange = () => { const b = { el: null, addElement(e) { b.el = e; return b; }, build() { return { el: b.el }; } }; return b; };
  const request = { base64: WORKBOOK, fileName: 'Synthetic RTC agenda.xlsx', selection: { roots: ['4'] } };
  let pv = r.exec(() => r.s.previewUploadedAgenda(request));
  if (pv.ok && !pv.closing.numbers && pv.closing.alternative) { request.closing = pv.closing.alternative; pv = r.exec(() => r.s.previewUploadedAgenda(request)); }
  r.applied = pv.ok ? r.exec(() => r.s.applyUploadedAgenda(Object.assign({}, request, { token: pv.token, acks: { outside: true, diff: true, override: true, unchecked: false, rebuild: true, background: true } }))) : { ok: false, error: 'preview: ' + pv.error };
  return r;
}
const tdocsOf = (r) => r.s.detectTdocTablesInDocument_(r.body).map((f) => f.tdoc);
const docText = (r) => JSON.stringify(r.body._children.map((c) => (c.getType() === 'TABLE' ? 'T' : c.getText())));
{
  const r = rtcReport(RELEASED);
  check('released T-2026.10.37: the uploaded agenda is applied (the report\'s setup)', [r.applied.ok, r.applied.error || ''], [true, '']);
  const before = docText(r);
  let error = '';
  try { const b = r.build(); error = b.ok ? '' : (b.error || b.message || ''); } catch (e) { error = e.message; }
  check('released T-2026.10.37: the build is refused with the production error', error.indexOf(REFUSED_NO_TDOC) !== -1 ? REFUSED_NO_TDOC : error, REFUSED_NO_TDOC);
  check('released: the document is not cleared or changed, no anchor', [docText(r) === before, r.docProps.getProperty('TDOC_LIST_ANCHOR')], [true, null]);
}
{
  const r = rtcReport();
  check('fix: the uploaded agenda is applied', [r.applied.ok, r.applied.error || ''], [true, '']);
  const b = r.build();
  check('fix: the build succeeds', [b.ok, b.error || ''], [true, '']);
  check('fix: the 17 TDocs have their tables', tdocsOf(r).slice().sort(), LIST.tdocs.map((t) => t.id).sort());
  const anchor = JSON.parse(r.docProps.getProperty('TDOC_LIST_ANCHOR') || 'null');
  check('fix: the anchor recorded by the build', anchor && [anchor.tdoc, anchor.meetingId, anchor.tdocListUrl], ['S4aR260158', '87020', URL_87020]);
  const u = r.update();
  check('fix: the next update accepts the same list (via the anchor)', [u.success, r.logs.some((l) => /TDoc list identity: the list of this meeting \(anchor\)/.test(l))], [true, true]);
  // A new TDoc is reserved: the list grows, the anchor stays in it.
  r.tdocs.push({ id: 'S4aR260175', type: 'pCR', agenda: '4.5', status: 'reserved', uploaded: false });
  const u2 = r.update();
  check('fix: a grown list is accepted and the new TDoc gets its table', [u2.success, tdocsOf(r).indexOf('S4aR260175') !== -1], [true, true]);
  // The Portal returns another meeting's list: refused, nothing changed.
  const snapshot = docText(r);
  const props = JSON.stringify(r.docProps._store);
  r.tdocs = [1, 2, 3].map((n) => ({ id: 'S4aR26000' + n, type: 'pCR', agenda: '4.5', status: 'available', uploaded: true }));
  const u3 = r.update();
  check('fix: another meeting\'s list is refused by the update', [u3.success, /no row for S4aR260158/.test(u3.error || '')], [false, true]);
  check('fix: the refused update changed neither the document nor its properties', [docText(r) === snapshot, JSON.stringify(r.docProps._store) === props], [true, true]);
}

// ====================================================================== D
console.log('D. the registry and the report family');
{
  const { sandbox: s } = loadCode();
  const fams = JSON.parse(vm.runInContext('JSON.stringify(SA4_TDOC_FAMILIES)', vm.createContext(s)));
  check('keys are unique', fams.map((f) => f.key).filter((k, i, a) => a.indexOf(k) !== i), []);
  check('prefixes are unique', fams.map((f) => f.prefix.toLowerCase()).filter((k, i, a) => a.indexOf(k) !== i), []);
  check('both RTC series map to RTC', fams.filter((f) => f.reportFamily === 'RTC').map((f) => f.prefix), ['A4aR', 'S4aR']);
  const r = s.inferReportFamily_({ meetingType: 'adhoc', meetingName: 'SA4-e (AH) RTC SWG post 138/1', tdocFamilyKeys: { 'rtc-adhoc-s4': 17 } });
  check('S4aR documents and the meeting name: RTC', [r.family, r.tdocPrefixes], ['RTC', ['S4aR']]);
  check('every other family recognizes no S4aR number', fams.filter((f) => f.prefix !== 'S4aR').some((f) => new RegExp('^' + f.body + '$', 'i').test('S4aR260158')), false);
}

console.log(failures === 0 ? '\nall checks passed' : '\n' + failures + ' check(s) FAILED');
process.exit(failures === 0 ? 0 : 1);
