/**
 * Issue #38 (Code.js 2.32.0, with issue #36): an uploaded Excel agenda for ad-hoc reports -- docs/ISSUE38_UPLOADED_AGENDA.md.
 *
 * The workbooks are synthetic (tests/helpers/fake-xlsx.js): a shared agenda of the SWG meetings after a plenary with
 * Audio 1.x, MBS 2.x, Video 3.x, RTC 4.x and 6G 5.x, the 6G section with the nested items 5.5.1 - 5.5.14. They are real
 * ZIP bytes read by the REAL reader; the build, update and status are the REAL ones of tests/helpers/template-report.js.
 *
 *   A.  backward compatibility: no AGENDA_SOURCE (or 'portal'): the run of PR #37, byte for byte
 *   B.  the workbook reader: safe reading, refusals and warnings
 *   C.  selection: Audio only, 6G only, child items, several sections, exclusions
 *   D.  the preview's headings are the headings Build from Scratch writes; numbering conflicts are named
 *   E.  build and update: TDocs outside the selection are named, never placed under a new heading
 *   F.  a meeting without a Portal agenda; the TDoc-list identity stays independent of the uploaded agenda
 *   G.  override of a Portal agenda TDoc; back to the Portal agenda
 *   H.  re-upload: the diff needs an approval; nothing in the report changes until Build from Scratch
 *   I.  linked meetings (issue #36): each source against the selected agenda, its own map
 *   J.  failures: bad file, stale token, Drive copy, a mark that cannot be set, corrupt storage
 *   K.  CENTRAL fails closed: background update refused, add-on registration refused
 *   L.  storage: chunks, generations, characters outside the BMP
 *   M.  what changed in Code.js and ReportCreator.js
 *
 * Run: node tests/i38-uploaded-agenda.test.js
 */

const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { CODE_JS_PATH } = require('./helpers/load-code.js');
const { templateReport } = require('./helpers/template-report.js');
const { configurableReport } = require('./helpers/config-dialog.js');
const { makeBlob, unzip } = require('./helpers/fake-zip.js');
const { xlsx, POST_MEETING_ROWS } = require('./helpers/fake-xlsx.js');
const { makeFakeDrive } = require('./helpers/fake-drive-files.js');
const { codeWithoutIssue38, creatorWithoutIssue38, codeWithoutAhgRevisionsFolder, creatorWithoutAhgRevisionsFolder, hasAhgRevisionsFolder, creatorHasAhgRevisionsFolder, I38_SECTION_START, I38_SECTION_FUNCTIONS, I38_CHANGED_FUNCTIONS, I38_CREATOR_CHANGED_FUNCTIONS } = require('./helpers/before-structure-fix.js');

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
const t = (tdoc, agenda, extra) => Object.assign({ id: tdoc, agenda: agenda, status: 'available', uploaded: true }, extra || {});
const cellLink = (cell) => cell.editAsText().getLinkUrl(0) || '';
const snapshot = (body) => JSON.stringify(body._children.map((c) => (c.getType() === 'TABLE'
  ? ['T', Array.from({ length: c.getNumRows() }, (x, r) => Array.from({ length: c.getRow(r).getNumCells() }, (y, k) => [c.getRow(r).getCell(k).getText(), c.getRow(r).getCell(k)._dropdown ? c.getRow(r).getCell(k)._dropdown.optionId : null, cellLink(c.getRow(r).getCell(k))]))]
  : ['P', c.getHeading(), c.getText()])));
const props = (r) => JSON.stringify(Object.keys(r.docProps._store).sort().map((k) => [k, r.docProps._store[k]]));
const propsNoClock = (r) => props(r).replace(/\\"ts\\":\d+/g, 'ts').replace(/\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(\.\d+)?Z/g, 'iso');
// The resilient TDoc list (T-2026.10.40): this fake serves no Portal page, so the read is reported as
// MEMBERSHIP NOT VERIFIED and kept in TDOC_LIST_SOURCE_STATUS (owner decisions D2, D3); the code taken out for the comparison has none.
// Only TDOC_LIST_SOURCE_STATUS is left out, and only when it holds nothing but unverified reads (no history, no snapshot is
// written by an unverified read: those keys stay in the comparison).
const propsNoResilientList = (r) => JSON.stringify(JSON.parse(propsNoClock(r)).filter((x) => {
  if (x[0] !== 'TDOC_LIST_SOURCE_STATUS') return true;
  try { const st = JSON.parse(r.docProps._store[x[0]]); return !(st.reads.length && st.reads.every((y) => y.verdict === 'unverified') && !st.notKept.length); } catch (e) { return true; }
}));
const headings = (r) => r.outline().filter((x) => x.indexOf('# ') === 0).map((x) => x.slice(2));
const signed = (buf) => Array.from(new Int8Array(buf.buffer, buf.byteOffset, buf.length));
const B64 = (options) => xlsx(options).toString('base64');
const WORKBOOK = B64();
const lock = { getDocumentLock: () => ({ tryLock: () => true, releaseLock: () => {} }) };

/** The Apps Script services the upload uses (Utilities on real bytes, SHA-256 of node), the lock, named ranges, dialogs. */
function services(r) {
  const U = r.s.Utilities;
  U.unzip = unzip;
  U.newBlob = (bytes, type, name) => makeBlob(Buffer.from(bytes), type, name);
  U.base64Decode = (s) => { if (!/^[A-Za-z0-9+/=]*$/.test(s)) throw new Error('Could not decode string.'); return signed(Buffer.from(s, 'base64')); };
  U.DigestAlgorithm = { SHA_256: 'SHA_256' };
  U.Charset = { UTF_8: 'UTF_8' };
  U.computeDigest = (alg, v) => signed(crypto.createHash('sha256').update(typeof v === 'string' ? Buffer.from(v, 'utf8') : Buffer.from(v)).digest());
  r.s.LockService = lock;
  r.s.HtmlService = { createHtmlOutput: (html) => { const o = { setWidth: () => o, setHeight: () => o, getContent: () => html }; return o; } };
  r.driveFiles = [];
  r.s.DriveApp = { createFile: (blob) => { r.driveFiles.push(blob.getName ? blob.getName() : ''); return { getId: () => 'DRIVEfile' + r.driveFiles.length, setTrashed() {} }; } };
  // Named ranges as Google Docs has them: tied to their element, gone when the element leaves the body.
  const doc = r.s.DocumentApp.getActiveDocument();
  const ranges = [];
  // (A range always holds an element in Google Docs, whose body is never empty; the fake body of a report not built yet is.)
  const alive = (x) => !!x.el && doc.getBody()._children.indexOf(x.el) !== -1;
  doc.getNamedRanges = (n) => ranges.filter((x) => x.name === n && alive(x));
  doc.addNamedRange = (n, range) => { const x = { name: n, el: range && range.el, remove: () => ranges.splice(ranges.indexOf(x), 1) }; ranges.push(x); return x; };
  doc.newRange = () => { const b = { el: null, addElement(e) { b.el = e; return b; }, build() { return { el: b.el }; } }; return b; };
  r.marks = () => ranges.filter(alive).map((x) => x.name).sort();
  r.doc = doc;
  return r;
}

/**
 * A report of meeting 85916 (its fake Portal serves each meeting's list by its ID: `lists` { meetingId: { tdocs, agenda } }).
 * options of templateReport(); noBuild: not built (else built and updated once, as a Portal-agenda report).
 */
function report(lists, options) {
  const o = options || {};
  const r = services(templateReport(Object.assign({ tdocs: lists[PRIMARY_ID].tdocs, tableSeparators: true, endParagraph: true }, o)));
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
  r.preview = (request) => r.exec(() => r.s.previewUploadedAgenda(request));
  /**
   * Preview, then apply with the preview's token. acks: true for every acknowledgement unless given. closing: the numbers
   * of the headings the build adds; by default the preview's alternative when the natural ones belong to other items
   * (null: none chosen, as a user who did not choose).
   */
  r.apply = (selection, extra) => {
    const e = extra || {};
    const request = Object.assign({ base64: e.base64 || WORKBOOK, fileName: 'Synthetic post meeting agenda.xlsx', selection: selection }, e.request || {});
    if (e.useStored) { delete request.base64; request.useStored = true; }
    if (e.closing) request.closing = e.closing;
    let pv = r.preview(request);
    if (pv.ok && e.closing === undefined && !pv.closing.numbers && pv.closing.alternative) {
      request.closing = pv.closing.alternative;
      pv = r.preview(request);
    }
    if (!pv.ok) return { ok: false, error: 'preview: ' + pv.error, preview: pv };
    const acks = Object.assign({ outside: true, diff: true, override: true, unchecked: false, rebuild: true, background: true }, e.acks || {});
    const out = r.exec(() => r.s.applyUploadedAgenda(Object.assign({}, request, { token: e.token || pv.token, acks: acks, keepCopy: !!e.keepCopy })));
    out.preview = pv;
    return out;
  };
  if (o.noBuild) return r;
  const built = r.build();
  if (!built.ok) throw new Error('build failed: ' + (built.error || built.message));
  const u = r.update();
  if (!u.success) throw new Error('update failed: ' + u.error);
  return r;
}
const NO_PORTAL_AGENDA = { props: { AGENDA_TDOC: '' } };
/** The Audio meeting's list: TDocs under 1.3 and 1.7, one under 3.3 (Video) and one under 5.5.8 (6G). */
const AUDIO_LIST = () => ({ tdocs: [t('S4aA260218', '1.7'), t('S4aA260219', '1.3'), t('S4aA260220', '3.3'), t('S4aA260221', '5.5.8')], agenda: null });
/** The Update Report Now message of ReportCreator.js. */
const describeUpdate = (() => {
  const f = CREATOR.match(/function describeUpdateReportNowFailure_\(result\) \{[\s\S]*?\n\}\n/)[0];
  return new Function(f + '\nreturn describeUpdateReportNowFailure_;')();
})();
const buildNote = (built) => (built.phases || []).map((p) => p.detail || '').join('\n');

// ---------------------------------------------------------------- A
console.log('A. Backward compatibility');
{
  const released = codeWithoutIssue38(fs.readFileSync(CODE_JS_PATH, 'utf8'));
  check('the code without this layer is the code of PR #37 (no problem taking it out)', released.problems, []);
  check('ReportCreator.js without this layer (no problem taking it out)', creatorWithoutIssue38(CREATOR).problems, []);
  const LIST = () => ({ tdocs: [t('S4aA269101', '4.3'), t('S4aA269102', '4.4')], agenda: 'S4aA260090' });
  const now = report({ [PRIMARY_ID]: LIST() });
  const before = report({ [PRIMARY_ID]: LIST() }, { code: released.code });
  check('no AGENDA_SOURCE: build and update give the document of PR #37, byte for byte', snapshot(now.body) === snapshot(before.body), true);
  check('... and the same document properties (no new key; clock values aside)', propsNoResilientList(now) === propsNoResilientList(before), true);
  check('... no mark on the document', now.marks(), []);
  // A stored workbook with AGENDA_SOURCE 'portal' (an uploaded agenda switched off): the Portal agenda, as before.
  const off = report({ [PRIMARY_ID]: LIST() });
  check('an uploaded agenda applied (override acknowledged)', off.apply({ roots: ['1'] }).ok, true);
  check('... and switched off again: Portal source', off.exec(() => off.s.useUploadedAgendaSource(false)).ok, true);
  const builtOff = off.build();
  off.update();
  check('... Build from Scratch writes the Portal agenda, the document of PR #37', [builtOff.ok, snapshot(off.body) === snapshot(before.body)], [true, true]);
  check('... no mark, no "outside" record', [off.marks(), off.docProps.getProperty('UPLOADED_AGENDA_OUTSIDE')], [[], null]);
  // A main-meeting report is never touched: the selector is the main one.
  check('the selector of a report without AGENDA_SOURCE is null (the Portal default)', now.exec(() => now.s.uploadedAgendaSelector_(null)), null);
}

// ---------------------------------------------------------------- B
console.log('B. The workbook reader');
{
  const r = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  const read = (options) => r.exec(() => r.s.readUploadedAgendaWorkbook_(signed(xlsx(options))));
  const sheetOf = (rows) => read({ sheets: [{ name: 'Feuil1', rows: rows }] });
  const ok = read();
  check('the shared agenda: sheet Feuil1, 49 items, 1.0 to 5.6 with 5.5.1 - 5.5.14, nothing refused', [ok.ok, ok.sheets.length, ok.sheets[0].name, ok.sheets[0].items.length, ok.sheets[0].error], [true, 1, 'Feuil1', 49, '']);
  check('... items in sheet order, A number and B title, with their row', ok.sheets[0].items.slice(0, 2), [{ number: '1.0', title: 'Audio SWG meeting', row: 3 }, { number: '1.1', title: 'Opening of the session', row: 4 }]);
  check('... the nested items are kept as they are', ok.sheets[0].items.filter((x) => /^5\.5\./.test(x.number)).map((x) => x.number), Array.from({ length: 14 }, (x, k) => '5.5.' + (k + 1)));
  check('... rows without a number are listed as not used (title row, note row), no warning', [ok.sheets[0].ignored.map((x) => x.row), ok.sheets[0].warnings], [[1, 53], []]);
  const refused = (res) => (res.ok ? res.sheets[0].error : res.error);
  check('a formula in column A or B: refused (never evaluated)', /formula/.test(refused(sheetOf([['1.0', 'Audio'], ['1.1', { formula: 'HYPERLINK("https://example.invalid","x")', value: 'x' }]]))), true);
  check('an error value: refused', /error value/.test(refused(sheetOf([['1.0', 'Audio'], ['1.1', { error: '#REF!' }]]))), true);
  check('a number twice: refused, both rows named', refused(sheetOf([['1.0', 'Audio'], ['1.1', 'A'], ['1.1', 'B']])), 'Agenda item 1.1 appears twice (rows 2 and 3).');
  check('a number without a title: refused', refused(sheetOf([['1.0', 'Audio'], ['1.1', null]])), 'Row 2: agenda item 1.1 has no title (column B).');
  check('a title over 500 characters: refused', /longer than 500/.test(refused(sheetOf([['1.0', 'x'.repeat(501)]]))), true);
  check('nesting deeper than 4 levels: refused (not silently dropped)', /5\.5\.1\.2\.3 is not supported/.test(refused(sheetOf([['5.0', '6G'], ['5.5', 'K'], ['5.5.1.2.3', 'Deep']]))), true);
  check('a part of more than 3 digits: refused', /is not supported/.test(refused(sheetOf([['1.0', 'Audio'], ['1.1000', 'Too long']]))), true);
  check('no numbered row: refused', /no numbered agenda items/.test(refused(sheetOf([['Title only', null]]))), true);
  const warn = sheetOf([['1.0', 'Audio'], [{ num: '1.1' }, 'Numeric'], ['5.5.3', 'Orphan'], ['1.2', 'Late']]);
  check('numbers typed as numbers, a missing parent, an order break: warnings, the items kept', [warn.sheets[0].error, warn.sheets[0].items.map((x) => x.number), warn.sheets[0].warnings.length,
    /row\(s\) 2/.test(warn.sheets[0].warnings[0]), /5\.5\.3 has no parent item \(5\.5\)/.test(warn.sheets[0].warnings.join('|')), /1\.2 comes after 5\.5\.3/.test(warn.sheets[0].warnings.join('|'))],
  ['', ['1.0', '1.1', '5.5.3', '1.2'], 3, true, true, true]);
  const inline = sheetOf([[{ inline: '1.0' }, { inline: 'R&D <Audio> "x"' }]]);
  check('inline strings and XML entities are read as text', inline.sheets[0].items[0].title, 'R&D <Audio> "x"');
  check('a reference to a text the workbook does not have: refused', /refers to a text/.test(refused(sheetOf([[{ raw: '<c r="A1" t="s"><v>999</v></c>' }, 'Title']]))), true);
  check('macros (vbaProject.bin): refused', /macros/.test(read({ parts: [{ name: 'xl/vbaProject.bin', data: 'x' }] }).error), true);
  check('embedded objects: refused', /embedded/.test(read({ parts: [{ name: 'xl/embeddings/oleObject1.bin', data: 'x' }] }).error), true);
  check('a macro-enabled content type: refused', /macro-enabled/.test(read({ contentTypes: '<Types><Override ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/></Types>' }).error), true);
  check('an external link is never followed (the sheet is read as usual)', [read({ externalLink: 'https://example.invalid/x' }).ok], [true]);
  check('not a ZIP (an HTML page): refused', r.exec(() => r.s.readUploadedAgendaWorkbook_(signed(Buffer.from('<html>not a workbook</html>')))).error, 'The file is not an Excel workbook (.xlsx).');
  check('a ZIP without a workbook part: refused', /no workbook part/.test(r.exec(() => r.s.readUploadedAgendaWorkbook_(signed(require('./helpers/fake-xlsx.js').zip([{ name: 'a.txt', data: 'x' }])))).error), true);
  check('more than 2 MB: refused before it is read', r.exec(() => r.s.readUploadedAgendaWorkbook_(new Array(2 * 1024 * 1024 + 1).fill(0))).error, 'The file is larger than 2 MB.');
  const many = []; for (let i = 0; i < 3001; i++) many.push(['Row ' + i, null]);
  check('more than 3000 rows: refused', /more than 3000 rows/.test(refused(sheetOf(many))), true);
  const items = [['1.0', 'Audio']]; for (let i = 1; i <= 401; i++) items.push(['1.' + i, 'Item ' + i]);
  check('more than 400 items: refused', /more than 400 agenda items/.test(refused(sheetOf(items))), true);
  const two = read({ sheets: [{ name: 'Notes', rows: [['Nothing numbered', null]] }, { name: 'Feuil1', rows: POST_MEETING_ROWS() }] });
  check('several sheets: each read; one without items has its error', two.sheets.map((s) => [s.name, s.items.length, !!s.error]), [['Notes', 0, true], ['Feuil1', 49, false]]);
  const pv = r.preview({ base64: B64({ sheets: [{ name: 'Notes', rows: [['Nothing numbered', null]] }, { name: 'Feuil1', rows: POST_MEETING_ROWS() }] }), fileName: 'two.xlsx' });
  check('... the preview takes the first sheet with items and lists every sheet', [pv.ok, pv.sheet, pv.sheets.map((s) => s.name)], [true, 'Feuil1', ['Notes', 'Feuil1']]);
}

// ---------------------------------------------------------------- C
console.log('C. Selection');
{
  const r = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  const items = r.exec(() => r.s.readUploadedAgendaWorkbook_(signed(xlsx()))).sheets[0].items;
  const sel = (request) => { const x = r.exec(() => r.s.selectUploadedAgendaItems_(items, request)); return x.ok ? x.numbers : x.error; };
  const groups = r.exec(() => r.s.uploadedAgendaGroups_(items));
  check('five SWG sections with their root item', groups.map((g) => [g.root, g.number, g.title, g.items.length]),
    [['1', '1.0', 'Audio SWG meeting', 9], ['2', '2.0', 'MBS SWG meeting', 6], ['3', '3.0', 'Video SWG meeting', 7], ['4', '4.0', 'RTC SWG meeting', 6], ['5', '5.0', '6G SWG meeting', 21]]);
  check('Audio only: 1.0 - 1.8', sel({ roots: ['1'] }), ['1.0', '1.1', '1.2', '1.3', '1.4', '1.5', '1.6', '1.7', '1.8']);
  check('6G only: 5.0 - 5.6 with every nested item', sel({ roots: ['5'] }).length, 21);
  check('one child item: its parents and its section come with it', sel({ items: ['5.5.8'] }), ['5.0', '5.5', '5.5.8']);
  check('child items of one parent', sel({ items: ['5.5.2', '5.5.11'] }), ['5.0', '5.5', '5.5.2', '5.5.11']);
  check('several sections: in sheet order', sel({ roots: ['5', '1'] }).filter((n) => /\.0$/.test(n)), ['1.0', '5.0']);
  check('a section without some items; an excluded parent takes its children', sel({ roots: ['5'], exclude: ['5.5', '5.4'] }), ['5.0', '5.1', '5.2', '5.3', '5.6']);
  check('a section and single items of another', sel({ roots: ['1'], items: ['3.4'] }), ['1.0', '1.1', '1.2', '1.3', '1.4', '1.5', '1.6', '1.7', '1.8', '3.0', '3.4']);
  check('an unknown section, an unknown item, nothing: refused', [sel({ roots: ['9'] }), sel({ items: ['1.99'] }), sel({})],
    ['The workbook has no section 9.', 'The workbook has no agenda item 1.99.', 'Choose at least one section or agenda item.']);
}

// ---------------------------------------------------------------- D
console.log('D. The preview shows the headings Build from Scratch writes');
{
  const STYLE = { HEADING2: 'H2', HEADING3: 'H3' };
  const builtHeadings = (r) => r.body._children.filter((c) => c.getType() !== 'TABLE' && c.getHeading && c.getHeading() !== 'NORMAL').map((c) => [c.getText(), c.getHeading()]);
  const cases = [['Audio only', { roots: ['1'] }], ['6G only (nested headings)', { roots: ['5'] }], ['a child item', { items: ['5.5.8'] }],
    ['Audio and 6G', { roots: ['1', '5'] }], ['two items of two sections', { items: ['1.3', '3.4'] }], ['6G without its closing item', { roots: ['5'], exclude: ['5.6'] }]];
  cases.forEach(([name, selection]) => {
    const r = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
    const applied = r.apply(selection);
    const built = r.build();
    const preview = applied.preview.outline.map((h) => [h.text, STYLE[h.style]]);
    check(name + ': the preview is the build, heading for heading and style for style', [applied.ok, built.ok, JSON.stringify(builtHeadings(r)) === JSON.stringify(preview)], [true, true, true]);
    if (JSON.stringify(builtHeadings(r)) !== JSON.stringify(preview)) console.log(builtHeadings(r), preview);
  });
  const r = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  const six = r.preview({ base64: WORKBOOK, fileName: 'x.xlsx', selection: { roots: ['5'] } });
  check('6G: 5.0 and 5.x Heading 2, 5.5.x Heading 3; the opening administration under 5.1', [six.outline.filter((h) => /^5\.5\.\d+ /.test(h.text) && !h.admin).every((h) => h.style === 'HEADING3'),
    six.outline.filter((h) => /^5\.\d+ /.test(h.text)).every((h) => h.style === 'HEADING2'), six.outline.filter((h) => h.admin).map((h) => h.text.split(' ')[0])],
  [true, true, ['5.1.1', '5.1.2', '5.1.5', '5.1.5.1', '5.1.5.2', '5.1.5.3', '5.1.5.4']]);
  check('a complete section: no numbering conflict', six.headingWarnings, []);
  const child = r.preview({ base64: WORKBOOK, fileName: 'x.xlsx', selection: { items: ['5.5.8'] } });
  check('one child item (owner review C): the natural closing numbers 5.5.9/5.5.10 belong to other workbook items -- named, no numbers until the owner chooses',
    [child.closing.numbers, child.closing.clashes, child.closing.alternative, child.closing.suggest, child.headingWarnings],
    [null, ['Any other business would be 5.5.9, but 5.5.9 is "5.5.9 6G key issue 9" in the workbook (not selected).', 'Close of the session would be 5.5.10, but 5.5.10 is "5.5.10 6G key issue 10" in the workbook (not selected).'],
      { aob: '5.7', close: '5.8' }, [{ number: '5.6', title: 'Close of the session' }], []]);
  const both = r.preview({ base64: WORKBOOK, fileName: 'x.xlsx', selection: { roots: ['1', '5'] } });
  check('Audio and 6G: the opening administration is written once (named)', [both.headingWarnings.length, /once, as 1\.1\.1/.test(both.headingWarnings[0])], [1, true]);
}

// ---------------------------------------------------------------- E
console.log('E. Build and update: TDocs outside the selection');
{
  const r = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  const applied = r.apply({ roots: ['1'] });
  check('the preview names the TDocs outside the selection; applying needs their acknowledgement', [applied.preview.checks[0].outside, applied.ok], [[{ item: '3.3', tdocs: 1 }, { item: '5.5.8', tdocs: 1 }], true]);
  check('... without it: refused', r.apply({ roots: ['1'] }, { acks: { outside: false } }).error, 'Confirm that the 2 TDoc(s) under items outside the selection are not placed in the report (they are named after each update).');
  check('applying does not change the document', r.body._children.length <= 1, true);
  const built = r.build();
  check('Build from Scratch: the Audio TDocs under their items, nothing else', [built.ok, r.order()], [true, ['S4aA260219', 'S4aA260218']]);
  check('... the build result names the TDocs not placed and what to do', /2 TDoc\(s\) of the meeting's list are under agenda items the uploaded agenda selection does not have.*3\.3 \(1\), 5\.5\.8 \(1\).*Agenda Source…/.test(buildNote(built)), true);
  check('... the mark is on the document', r.marks(), ['SA4_UPLOADED_AGENDA']);
  const heads = headings(r);
  r.lists[PRIMARY_ID].tdocs.push(t('S4aA260222', '1.4'), t('S4aA260223', '4.3'));
  const u = r.update();
  check('an update: the new Audio TDoc placed, the RTC one not, no heading created', [u.success, r.order().indexOf('S4aA260222') !== -1, r.order().indexOf('S4aA260223'), headings(r).length === heads.length], [true, true, -1, true]);
  check('... the update result names them (3 TDocs, 3 items)', [u.agendaOutside.total, u.agendaOutside.items], [3, { '3.3': 1, '5.5.8': 1, '4.3': 1 }]);
  check('... and Update Report Now says so', /3 TDocs of the meeting's list are NOT in the report: the uploaded agenda selection does not have their items \(3\.3: 1, 4\.3: 1, 5\.5\.8: 1\)\.\nAdd the items in Agenda Source…/.test(describeUpdate(u)), true);
  const status = r.exec(() => r.s.uploadedAgendaStatusLines_(null)).join('');
  check('... Report Status Summary names them', /🚩 UPLOADED AGENDA: 3 TDoc\(s\).*3\.3 \(1\), 4\.3 \(1\), 5\.5\.8 \(1\)/.test(status), true);
  // A TDoc moved by a document reallocation into the selection is placed (the reallocation is the remedy the message names).
  const realMap = r.s.getReallocationMap_;
  r.s.getReallocationMap_ = () => ({ S4aA260220: { original: '3.3', new: '9.9' } });
  const refusedBuild = r.build();
  check('a saved reallocation to an item outside the selection: Build from Scratch refused', [refusedBuild.ok, /this meeting's agenda has no item 9\.9/.test(refusedBuild.error || refusedBuild.message)], [false, true]);
  r.s.getReallocationMap_ = () => ({ S4aA260220: { original: '3.3', new: '1.5' } });
  const moved = r.build();
  check('a reallocation into the selection: the TDoc is placed there and no longer named', [moved.ok, r.outline().indexOf('S4aA260220') > r.outline().indexOf('# 1.5 Audio topic C'), /3\.3 \(1\)/.test(buildNote(moved))], [true, true, false]);
  r.s.getReallocationMap_ = realMap;
}

// ---------------------------------------------------------------- F
console.log('F. No Portal agenda; identity');
{
  const r = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  const readiness = () => r.exec(() => r.s.getBuildReadiness_(null)).issues.map((i) => i.code);
  check('no agenda TDoc, no agenda.csv, nothing uploaded: the build is not ready (agenda required)', readiness().indexOf('AGENDA_TDOC_REQUIRED') !== -1, true);
  // The real Configure Meeting of a template report (tests/helpers/config-dialog.js).
  const configure = (props) => { const c = configurableReport({ props: Object.assign({ MEETING_TYPE: 'adhoc', MEETING_ID: PRIMARY_ID, MEETING_NAME: 'Synthetic ad-hoc' }, props || {}) }); c.s.configureMeetingSettings(); return c.dialogs[c.dialogs.length - 1].html; };
  const empty = configure();
  check('... Configure Meeting offers Agenda Source… and reports no uploaded agenda', [/Agenda Source…/.test(empty), /id="uploadedAgenda" value=""/.test(empty)], [true, true]);
  check('an uploaded agenda applied: ready', [r.apply({ roots: ['1'] }).ok, readiness().indexOf('AGENDA_TDOC_REQUIRED')], [true, -1]);
  const stored = {}; Object.keys(r.docProps._store).filter((k) => /^(UPLOADED_AGENDA|AGENDA_SOURCE)/.test(k)).forEach((k) => { stored[k] = r.docProps._store[k]; });
  const applied = configure(stored);
  check('... Configure Meeting shows it (the agenda requirement met; file, items, sections)', [/id="uploadedAgenda" value="uploaded"/.test(applied), /Agenda source: uploaded agenda Synthetic post meeting agenda\.xlsx \(9 items, section\(s\) 1\)\./.test(applied)], [true, true]);
  check('... the build runs from it, without reading a Portal agenda', (() => { let asked = 0; r.s.downloadMeetingAgenda_ = () => { asked++; return []; }; const b = r.build(); return [b.ok, asked, headings(r)[0]]; })(), [true, 0, '1.0 Audio SWG meeting']);
  // Identity: the list of another meeting is refused as before, whatever the agenda source.
  const i = report({ [PRIMARY_ID]: { tdocs: [t('S4aA260218', '1.7')], agenda: 'S4aA260090' } }, { noBuild: true });
  check('with a Portal agenda TDoc (overridden by the upload)', i.apply({ roots: ['1'] }).ok, true);
  check('... built and updated', [i.build().ok, i.update().success], [true, true]);
  const doc = snapshot(i.body);
  const store = props(i);
  i.lists[PRIMARY_ID] = { tdocs: [t('S4aA260218', '1.7'), t('S4aA269999', '1.3')], agenda: null };
  const u = i.update();
  check('a swapped list (no row for the agenda TDoc): refused as without an uploaded agenda, nothing changed', [u.success, /no row for S4aA260090/.test(u.error), snapshot(i.body) === doc, props(i) === store], [false, true, true, true]);
  check('the identity check is unchanged code (the uploaded agenda is not used by it)', /else assertTdocListIdentity_\(data, cfg, context, book\.unverified && use === 'update' \? 'read' : use\);/.test(CODE) && !/uploadedAgenda/i.test(CODE.slice(CODE.indexOf('function assertTdocListIdentity_('), CODE.indexOf('\n}\n', CODE.indexOf('function assertTdocListIdentity_(')))), true);
}

// ---------------------------------------------------------------- G
console.log('G. Override of a Portal agenda; back to the Portal');
{
  const LIST = () => ({ tdocs: [t('S4aA269101', '4.3'), t('S4aA260218', '1.7')], agenda: 'S4aA260090' });
  const r = report({ [PRIMARY_ID]: LIST() });
  const portalHeads = headings(r);
  check('a Portal agenda TDoc: applying without the override acknowledgement is refused', r.apply({ roots: ['1'] }, { acks: { override: false } }).error,
    'The Portal has the agenda TDoc S4aA260090. Confirm that the uploaded agenda replaces it as the agenda of the report.');
  check('... nothing stored, no mark', [r.docProps.getProperty('AGENDA_SOURCE'), r.docProps.getProperty('UPLOADED_AGENDA'), r.marks()], [null, null, []]);
  check('with it: applied', r.apply({ roots: ['1'] }).ok, true);
  check('... the report keeps its headings until Build from Scratch', headings(r), portalHeads);
  r.update();
  check('... an update never renames, moves or adds a heading', headings(r), portalHeads);
  r.build();
  check('Build from Scratch: the uploaded agenda', [headings(r)[0], r.order()], ['1.0 Audio SWG meeting', ['S4aA260218']]);
  check('back to the Portal agenda: the workbook stays stored; the mark stays until Build from Scratch (the report keeps the uploaded agenda until then)', [r.exec(() => r.s.useUploadedAgendaSource(false)).ok, r.marks(), r.docProps.getProperty('AGENDA_SOURCE'), !!r.docProps.getProperty('UPLOADED_AGENDA')], [true, ['SA4_UPLOADED_AGENDA'], 'portal', true]);
  r.build();
  check('... Build from Scratch: the Portal agenda again; the mark and the selection in effect end', [headings(r).slice(0, 3), r.marks(), r.docProps.getProperty('UPLOADED_AGENDA_SELECTION')], [portalHeads.slice(0, 3), [], null]);
  check('the stored agenda again: not by a switch (owner review: it is checked again) ...', [/preview checks it again/.test(r.exec(() => r.s.useUploadedAgendaSource(true)).error), r.marks(), r.docProps.getProperty('AGENDA_SOURCE')], [true, [], 'portal']);
  check('... but through the preview and Apply of the stored workbook: the mark first', [r.apply({ roots: ['1'] }, { useStored: true }).ok, r.marks(), r.docProps.getProperty('AGENDA_SOURCE')], [true, ['SA4_UPLOADED_AGENDA'], 'uploaded']);
}

// ---------------------------------------------------------------- H
console.log('H. Re-upload');
{
  const r = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  r.apply({ roots: ['1'] });
  r.build();
  const doc = snapshot(r.body);
  const first = JSON.parse(r.exec(() => JSON.stringify(r.s.readUploadedAgenda_(r.docProps).record)));
  check('the provenance: file name, size, SHA-256, sheet, time; the items and the selection', [first.file.name, first.file.bytes > 0, /^[0-9a-f]{64}$/.test(first.file.sha256), first.file.sheet, !!first.file.uploadedAt, first.items.length, first.selection.length, first.file.driveFileId],
    ['Synthetic post meeting agenda.xlsx', true, true, 'Feuil1', true, 49, 9, null]);
  // The same workbook and selection again: no diff, no approval needed.
  const same = r.apply({ roots: ['1'] }, { acks: { diff: false } });
  check('the same workbook and selection again: no change, no approval needed', [same.ok, same.preview.diff.none], [true, true]);
  // A new version: 1.4 retitled, 1.6 removed, 1.9 added, 1.3 and 1.5 swapped.
  const rows = POST_MEETING_ROWS().filter((x) => x[0] !== '1.6').map((x) => (x[0] === '1.4' ? ['1.4', 'Audio topic B (renamed)'] : x));
  const i3 = rows.findIndex((x) => x[0] === '1.3');
  const i5 = rows.findIndex((x) => x[0] === '1.5');
  [rows[i3], rows[i5]] = [rows[i5], rows[i3]];
  rows.splice(rows.findIndex((x) => x[0] === '1.8') + 1, 0, ['1.9', 'Audio late item']);
  const v2 = B64({ sheets: [{ name: 'Feuil1', rows: rows }] });
  const refused = r.apply({ roots: ['1'] }, { base64: v2, acks: { diff: false } });
  check('a new version of the workbook: the diff names every change', [refused.preview.diff.added, refused.preview.diff.removed, refused.preview.diff.retitled, refused.preview.diff.moved],
    [['1.9'], ['1.6'], [{ number: '1.4', from: 'Audio topic B', to: 'Audio topic B (renamed)' }], ['1.5', '1.3']]);
  check('... the out-of-order rows are warned', /1\.4 comes after 1\.5/.test(refused.preview.warnings.join('|')), true);
  check('... a built report: applying needs the approval', refused.error, 'Approve the changes to the report\'s agenda (they take effect at the next Build from Scratch).');
  const ok = r.apply({ roots: ['1'] }, { base64: v2 });
  check('... with it: stored as a new generation, the old chunks gone', [ok.ok, JSON.parse(r.docProps.getProperty('UPLOADED_AGENDA')).gen, Object.keys(r.docProps._store).filter((k) => /^UPLOADED_AGENDA_\d+_/.test(k)).every((k) => /^UPLOADED_AGENDA_3_/.test(k))], [true, 3, true]);
  check('... the report unchanged (no silent renumbering, renaming or move)', snapshot(r.body) === doc, true);
  r.update();
  check('... an update neither: the old headings stay (N: with TDocs under the new items)', headings(r).indexOf('1.4 Audio topic B') !== -1 && headings(r).indexOf('1.9 Audio late item') === -1, true);
  r.build();
  check('... Build from Scratch writes the new agenda', [headings(r).indexOf('1.4 Audio topic B (renamed)') !== -1, headings(r).indexOf('1.6 Audio topic D'), headings(r).indexOf('1.9 Audio late item') !== -1], [true, -1, true]);
  // The selection of the stored workbook changes without a new upload.
  const more = r.apply({ roots: ['1', '5'] }, { useStored: true });
  check('a new selection of the stored workbook: its provenance is kept', [more.ok, JSON.parse(r.exec(() => JSON.stringify(r.s.readUploadedAgenda_(r.docProps).record.file))).sha256 === crypto.createHash('sha256').update(Buffer.from(v2, 'base64')).digest('hex'), more.preview.diff.added.length], [true, true, 21]);
  // A private Drive copy (optional).
  const copy = r.apply({ roots: ['1'] }, { keepCopy: true });
  check('"Keep a private copy": the workbook is saved in the user\'s Drive, its id in the provenance', [copy.ok, r.driveFiles.filter((n) => /^Uploaded agenda [0-9a-f]{8} - Synthetic post meeting agenda\.xlsx$/.test(n)).length,
    'DRIVEfile' + (r.driveFiles.findIndex((n) => /^Uploaded agenda /.test(n)) + 1) === JSON.parse(r.exec(() => JSON.stringify(r.s.readUploadedAgenda_(r.docProps).record.file))).driveFileId], [true, 1, true]);
}

// ---------------------------------------------------------------- I
console.log('I. Linked meetings');
{
  const record = (extra) => Object.assign({ key: 'L1', meetingId: LINKED_ID, name: 'Synthetic AHG call (continued)', startDate: '2027-01-12', endDate: '2027-01-12',
    tdocListUrl: LIST_URL(LINKED_ID), agendaTdoc: '', anchor: { tdoc: 'S4aA270001', acceptedAt: '2027-01-12T10:00:00Z' }, ftpBase: '', revisionsUrl: '', agendaMap: {} }, extra || {});
  const LINKED = () => ({ tdocs: [t('S4aA270001', '1.3'), t('S4aA270002', '1.7'), t('S4aA270003', '5.5.8'), t('S4aA270004', '1.12')], agenda: null });
  const r = report({ [PRIMARY_ID]: { tdocs: [t('S4aA260218', '1.7'), t('S4aA260219', '1.3')], agenda: 'S4aA260090' }, [LINKED_ID]: LINKED() }, { noBuild: true });
  r.docProps.setProperty('LINKED_MEETINGS', JSON.stringify({ v: 1, sources: [record({ agendaMap: { '1.12': '1.6', '5.5.8': 'exclude' } })], sessionSources: {} }));
  const applied = r.apply({ roots: ['1'] });
  const checks = applied.preview.checks;
  check('the preview checks each list against the selection, the linked one with its own map', checks.map((c) => [c.key, c.meetingId, c.tdocs, c.placed, c.outside, c.unknown]),
    [['primary', PRIMARY_ID, 2, 2, [], []], ['L1', LINKED_ID, 4, 3, [], []]]);
  const without = r.preview({ base64: WORKBOOK, fileName: 'x.xlsx', selection: { roots: ['1'] } });
  r.docProps.setProperty('LINKED_MEETINGS', JSON.stringify({ v: 1, sources: [record()], sessionSources: {} }));
  const unmapped = r.preview({ base64: WORKBOOK, fileName: 'x.xlsx', selection: { roots: ['1'] } });
  check('... without the map: 5.5.8 outside the selection, 1.12 not in the workbook', [unmapped.checks[1].outside, unmapped.checks[1].unknown], [[{ item: '5.5.8', tdocs: 1 }], [{ item: '1.12', tdocs: 1 }]]);
  check('... the agenda TDoc (under no item) is not counted', without.checks[0].tdocs, 2);
  r.docProps.setProperty('LINKED_MEETINGS', JSON.stringify({ v: 1, sources: [record({ agendaMap: { '1.12': '1.6', '5.5.8': 'exclude' } })], sessionSources: {} }));
  const built = r.build();
  check('Build from Scratch: TDocs of both meetings under the selected agenda (1.12 mapped to 1.6, 5.5.8 excluded)', [built.ok, r.order().slice().sort()], [true, ['S4aA260218', 'S4aA260219', 'S4aA270001', 'S4aA270002', 'S4aA270004'].sort()]);
  check('... S4aA270004 under 1.6', r.outline().indexOf('S4aA270004') > r.outline().indexOf('# 1.6 Audio topic D') && r.outline().indexOf('S4aA270004') < r.outline().indexOf('# 1.7 Audio liaison statements'), true);
  check('... both marks (linked meetings, uploaded agenda)', r.marks(), ['SA4_LINKED_MEETINGS', 'SA4_UPLOADED_AGENDA']);
  // An unmapped linked item: skipped by issue #36 (never a new heading), not counted as "outside" of the own list.
  r.lists[LINKED_ID].tdocs.push(t('S4aA270005', '3.3'));
  const u = r.update();
  check('a linked TDoc under an item outside the selection: not placed, named by the linked-meeting warning', [u.success, r.order().indexOf('S4aA270005'), (u.linkedSkipped || []).map((x) => x.tdoc || x[0])], [true, -1, ['S4aA270005']]);
  check('... the own list has nothing outside the selection (the agenda TDoc is under no item)', u.agendaOutside, undefined);
}

// ---------------------------------------------------------------- J
console.log('J. Failures');
{
  const r = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  const empty = props(r);
  check('no file', r.preview({ fileName: 'x.xlsx' }).error, 'No file was received.');
  check('not base64', r.preview({ base64: '%%%', fileName: 'x.xlsx' }).error, 'The file could not be read.');
  check('over 2 MB as base64: refused before decoding', r.preview({ base64: 'A'.repeat(2 * 1024 * 1024 * 4 / 3 + 8), fileName: 'x.xlsx' }).error, 'The file is larger than 2 MB.');
  check('a workbook with a formula: the preview says which cell', /Cell B4 has a formula/.test(r.preview({ base64: B64({ sheets: [{ name: 'Feuil1', rows: [['A', null], [null, null], ['1.0', 'Audio'], ['1.1', { formula: '1+1', value: '2' }]] }] }), fileName: 'x.xlsx' }).error), true);
  check('a selection the workbook does not have', r.apply({ items: ['7.1'] }).error, 'preview: The workbook has no agenda item 7.1.');
  check('a stale token (the workbook, the selection or the report changed): refused', r.apply({ roots: ['1'] }, { token: 'deadbeef' }).error, 'The workbook, the selection or the report changed since the preview: preview again.');
  check('the token is the server\'s: another selection than previewed is refused', (() => {
    const pv = r.preview({ base64: WORKBOOK, fileName: 'x.xlsx', selection: { roots: ['1'] } });
    return r.exec(() => r.s.applyUploadedAgenda({ base64: WORKBOOK, fileName: 'x.xlsx', selection: { roots: ['5'] }, token: pv.token, acks: { outside: true, background: true } })).ok;
  })(), false);
  check('no CENTRAL acknowledgement: refused', /CENTRAL/.test(r.apply({ roots: ['1'] }, { acks: { background: false } }).error), true);
  const driveFails = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  const createFile = driveFails.s.DriveApp.createFile;
  driveFails.s.DriveApp.createFile = (blob) => { if (blob.getName && /^Uploaded agenda /.test(blob.getName())) throw new Error('Drive quota'); return createFile(blob); };
  const before = props(driveFails);
  check('the private copy cannot be saved: refused, nothing changed', [/could not be saved in your Drive \(Drive quota\); nothing was changed/.test(driveFails.apply({ roots: ['1'] }, { keepCopy: true }).error), props(driveFails) === before, driveFails.marks()], [true, true, []]);
  const noMark = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  noMark.doc.addNamedRange = () => { throw new Error('Too many named ranges'); };
  const before2 = props(noMark);
  check('the mark cannot be set: refused, nothing stored', [/could not be set, so nothing was changed/.test(noMark.apply({ roots: ['1'] }).error), props(noMark) === before2], [true, true]);
  check('every failure above left the report as it was', props(r) === empty, true);
  // Corrupt storage: a chunk lost.
  r.apply({ roots: ['1'] });
  r.build();
  const doc = snapshot(r.body);
  const index = JSON.parse(r.docProps.getProperty('UPLOADED_AGENDA'));
  r.docProps.deleteProperty('UPLOADED_AGENDA_' + index.gen + '_0');
  const b = r.build();
  check('a stored agenda that cannot be read: Build from Scratch refused, the document as it was', [b.ok, /stored uploaded agenda cannot be read \(a part is missing\)/.test(b.error || b.message), snapshot(r.body) === doc], [false, true, true]);
  check('... Report Status Summary says so', /🚩 UPLOADED AGENDA: The stored uploaded agenda cannot be read/.test(r.exec(() => r.s.uploadedAgendaStatusLines_(null)).join('')), true);
  check('... readiness: not ready (no agenda)', r.exec(() => r.s.getBuildReadiness_(null)).issues.map((i) => i.code).indexOf('AGENDA_TDOC_REQUIRED') !== -1, true);
  const refusedUpdate = r.update();
  check('... an update is refused too, before anything changes (it names the problem and the remedy)', [refusedUpdate.success, /a part is missing\)[\s\S]*Agenda Source…/.test(refusedUpdate.error), snapshot(r.body) === doc], [false, true, true]);
  r.docProps.setProperty('UPLOADED_AGENDA', '{not json');
  check('a corrupt index: the same refusal', /cannot be read \(index\)/.test(r.exec(() => r.s.uploadedAgendaState_(null)).error), true);
}

// ---------------------------------------------------------------- K
console.log('K. CENTRAL fails closed');
{
  const background = (r) => {
    const calls = [];
    r.s.getRegisteredReportDocument_ = () => ({ enabled: true });
    r.s.updateRegisteredReportDocument_ = () => { calls.push('lastRunAt'); return {}; };
    r.s.continuousUpdateCore_ = () => { calls.push('core'); return { success: true }; };
    let outcome;
    try { r.s.continuousUpdateForDocument_('REPORTdoc000000000000000000000000000000000'); outcome = 'ran'; } catch (e) { outcome = e.uploadedAgenda ? 'refused' : 'error: ' + e.message; }
    return [outcome, calls];
  };
  const r = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  r.apply({ roots: ['1'] });
  r.build();
  check('a report with an uploaded agenda: the CENTRAL background update is refused, nothing runs, lastRunAt not advanced', background(r), ['refused', []]);
  check('... every list read in background mode too (a second line)', (() => { try { r.s.downloadAndGroupTdocs_({ TDOC_LIST_URL: LIST_URL(PRIMARY_ID) }, { documentId: 'x', mode: 'addon-background', document: r.doc }, null, 'update'); return 'read'; } catch (e) { return e.uploadedAgenda ? 'refused' : e.message; } })(), 'refused');
  check('... Enable Automatic Updates of the add-on is refused', /uses an uploaded agenda/.test(r.exec(() => r.s.uploadedAgendaAddonRefusal_({ documentId: 'x', document: r.doc }))), true);
  const unreadable = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  unreadable.doc.getNamedRanges = () => { throw new Error('Service unavailable: Docs'); };
  check('the mark cannot be read: refused (fail closed; the linked-meetings check reads the marks first)', (() => { const [o, calls] = background(unreadable); return [/^error: .*could not be read \(Service unavailable: Docs\), so a background update by the CENTRAL add-on is refused/.test(o), calls]; })(), [true, []]);
  check('... the uploaded-agenda check alone refuses as well', (() => { try { unreadable.s.assertUploadedAgendaNotInBackground_({ documentId: 'x', mode: 'addon-background', document: unreadable.doc }); return 'ran'; } catch (e) { return e.message; } })(), 'The document mark of the uploaded agenda could not be read (Service unavailable: Docs), so a background update by the CENTRAL add-on is refused and nothing was changed.');
  const plain = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  check('a report without an uploaded agenda: the background update runs as before', background(plain), ['ran', ['core', 'lastRunAt']]);
  // The mark follows the configuration: a deleted first paragraph, a copy of the report.
  const m = report({ [PRIMARY_ID]: Object.assign(AUDIO_LIST(), { agenda: 'S4aA260090' }) }, { noBuild: true });
  m.apply({ roots: ['1'] });
  m.build();
  const carrier = m.doc.getNamedRanges('SA4_UPLOADED_AGENDA')[0].el;
  m.body._children.splice(m.body._children.indexOf(carrier), 1);
  check('the paragraph of the mark deleted: Report Status Summary says so', /UPLOADED AGENDA: the document mark is missing \(a safeguard/.test(m.exec(() => m.s.uploadedAgendaStatusLines_(null)).join('')), true);
  check('... the next own update sets it again', [m.update().success, m.marks()], [true, ['SA4_UPLOADED_AGENDA']]);
  m.docProps.setProperty('AGENDA_SOURCE', 'portal');
  m.docProps.deleteProperty('UPLOADED_AGENDA_SELECTION');
  check('a stale mark (Portal source, no uploaded selection in effect, e.g. a copy): the next own update removes it', [m.update().success, m.marks()], [true, []]);
}

// ---------------------------------------------------------------- L
console.log('L. Storage');
{
  const r = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  const emoji = '\uD83C\uDFB5';
  const items = []; for (let i = 1; i <= 120; i++) items.push(['1.' + i, 'Item ' + emoji.repeat(i % 7 + 1) + ' x'.repeat(i % 13)]);
  const rec = { v: 1, file: { name: 'n.xlsx', sha256: 'a'.repeat(64), sheet: 'Feuil1' }, items: items, selection: items.map((x) => x[0]), closing: { aob: '1.121', close: '1.122' }, appliedAt: 'now' };
  r.exec(() => r.s.writeUploadedAgenda_(r.docProps, rec));
  const chunks = Object.keys(r.docProps._store).filter((k) => /^UPLOADED_AGENDA_1_/.test(k)).map((k) => r.docProps._store[k]);
  check('several chunks; none ends in half a character', [chunks.length > 1, chunks.every((c) => { const x = c.charCodeAt(c.length - 1); return !(x >= 0xD800 && x <= 0xDBFF); })], [true, true]);
  check('read back exactly', JSON.stringify(r.exec(() => r.s.readUploadedAgenda_(r.docProps)).record) === JSON.stringify(rec), true);
  r.docProps.setProperty('UPLOADED_AGENDA_1_1', chunks[1].slice(1));
  check('a changed chunk: detected', r.exec(() => r.s.readUploadedAgenda_(r.docProps)).status, 'invalid');
  const big = { v: 1, file: { name: 'n.xlsx', sha256: 'a'.repeat(64), sheet: 'Feuil1' }, items: [['1.1', 'x'.repeat(61000)]], selection: ['1.1'] };
  check('too large to store: refused', (() => { try { r.exec(() => r.s.writeUploadedAgenda_(r.docProps, big)); return 'stored'; } catch (e) { return /too large/.test(e.message); } })(), true);
  check('a selection naming an item the record does not have: invalid', (() => {
    const s = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
    s.exec(() => s.s.writeUploadedAgenda_(s.docProps, { v: 1, file: { name: 'n', sha256: 'a', sheet: 'S' }, items: [['1.1', 'a']], selection: ['1.2'] }));
    return s.exec(() => s.s.readUploadedAgenda_(s.docProps)).error;
  })(), 'The stored uploaded agenda cannot be read (selection).');
}

// ---------------------------------------------------------------- N
console.log('N. Independent review: the selection takes effect at the build; fail closed; hostile input');
{
  // 1. A new selection of a built report: updates keep the selection of the last build until Build from Scratch.
  const r = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  r.apply({ items: ['1.3'] });
  r.build();
  const heads = headings(r);
  check('built with 1.3 only: the selection in effect', JSON.parse(r.docProps.getProperty('UPLOADED_AGENDA_SELECTION')), ['1.0', '1.3']);
  check('a wider selection applied (Audio and Video, whose items have TDocs)', r.apply({ roots: ['1', '3'] }).ok, true);
  check('... Report Status Summary: it takes effect at the next Build from Scratch', /takes effect at the next Build from Scratch/.test(r.exec(() => r.s.uploadedAgendaStatusLines_(null)).join('')), true);
  check('... the dialog says so too', r.exec(() => r.s.uploadedAgendaData()).pending, 'pending');
  const u = r.update();
  check('... an update: no new heading, no TDoc of the new items, they are named', [u.success, JSON.stringify(headings(r)) === JSON.stringify(heads), r.order(), Object.keys(u.agendaOutside.items).sort()],
    [true, true, ['S4aA260219'], ['1.7', '3.3', '5.5.8']]);
  const b = r.build();
  check('... Build from Scratch puts it into effect: the TDocs of 1.7 and 3.3 under their items', [b.ok, r.order(), JSON.parse(r.docProps.getProperty('UPLOADED_AGENDA_SELECTION')).length, r.exec(() => r.s.uploadedAgendaData()).pending], [true, ['S4aA260219', 'S4aA260218', 'S4aA260220'], 16, '']);
  // 2. The selection in effect cannot be read: refused, never 'all'.
  r.docProps.setProperty('UPLOADED_AGENDA_SELECTION', '[]');
  const doc = snapshot(r.body);
  const bad = r.update();
  check('a selection in effect that cannot be read: the update is refused, the report unchanged (never every item)', [bad.success, /agenda selection of the uploaded agenda cannot be read/.test(bad.error), snapshot(r.body) === doc], [false, true, true]);
  check('... Report Status Summary says so', /selection in effect cannot be read/.test(r.exec(() => r.s.uploadedAgendaStatusLines_(null)).join('')), true);
  check('... the remedy: Apply again removes it', [r.apply({ roots: ['1', '3'] }).ok, r.docProps.getProperty('UPLOADED_AGENDA_SELECTION')], [true, null]);
  const rebuilt = r.build();
  check('... and Build from Scratch writes a new one; updates go on', [rebuilt.ok, JSON.parse(r.docProps.getProperty('UPLOADED_AGENDA_SELECTION')).length, r.update().success], [true, 16, true]);
  // B. Built with the upload, switched to the Portal, not built again: updates keep the uploaded selection; so does the mark.
  const sw = report({ [PRIMARY_ID]: Object.assign(AUDIO_LIST(), { agenda: 'S4aA260090' }) }, { noBuild: true });
  sw.apply({ roots: ['1'] });
  sw.build();
  const swHeads = headings(sw);
  check('switched to the Portal after a build with the upload', sw.exec(() => sw.s.useUploadedAgendaSource(false)).ok, true);
  const swU = sw.update();
  check('... an update keeps the uploaded selection: no new heading, the other TDocs named', [swU.success, JSON.stringify(headings(sw)) === JSON.stringify(swHeads), swU.agendaOutside && swU.agendaOutside.total], [true, true, 2]);
  check('... the CENTRAL mark stays while that selection is in effect', sw.marks(), ['SA4_UPLOADED_AGENDA']);
  check('... Report Status Summary says the report keeps the uploaded agenda until Build from Scratch', /keeps the uploaded agenda it was built with/.test(sw.exec(() => sw.s.uploadedAgendaStatusLines_(null)).join('')), true);
  const swB = sw.build();
  const fresh = report({ [PRIMARY_ID]: Object.assign(AUDIO_LIST(), { agenda: 'S4aA260090' }) }, { noBuild: true, code: codeWithoutIssue38(fs.readFileSync(CODE_JS_PATH, 'utf8')).code });
  fresh.build();
  check('... Build from Scratch from the Portal agenda: the document of a Portal build by the PR #37 code; the selection and the mark end', [swB.ok, JSON.stringify(headings(sw)) === JSON.stringify(headings(fresh)), JSON.stringify(sw.order()) === JSON.stringify(fresh.order()), sw.docProps.getProperty('UPLOADED_AGENDA_SELECTION'), sw.marks()],
    [true, true, true, null, []]);
  // C. Applied before the first build (with a Portal agenda TDoc): an update already uses the applied selection.
  const pre = report({ [PRIMARY_ID]: Object.assign(AUDIO_LIST(), { agenda: 'S4aA260090' }) }, { noBuild: true });
  pre.apply({ roots: ['1'] });
  const preU = pre.update();
  check('applied, not built yet: an update places only the selection and names the rest', [preU.success, pre.order().sort(), headings(pre).filter((h) => /^(3\.3|5\.5\.8) /.test(h)), preU.agendaOutside && preU.agendaOutside.total], [true, ['S4aA260218', 'S4aA260219'], [], 2]);
  // 3. Build from Scratch: the marks are set again right after the body is cleared (a build that fails later keeps them).
  const m = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  m.apply({ roots: ['1'] });
  m.build();
  const ctx = m.s.getMeetingContext_;
  m.s.getMeetingContext_ = () => { throw new Error('time limit'); };
  const failed = m.build();
  m.s.getMeetingContext_ = ctx;
  check('a build that stops after clearing the body: the mark is there (CENTRAL stays refused)', [failed.ok, m.marks()], [false, ['SA4_UPLOADED_AGENDA']]);
  // 4. The add-on refuses on the agenda source too, not only on the mark.
  const doc4 = m.doc;
  const ranges = doc4.getNamedRanges;
  doc4.getNamedRanges = () => [];
  check('add-on registration: refused by the agenda source when the mark is missing', /uses an uploaded agenda/.test(m.exec(() => m.s.uploadedAgendaAddonRefusal_(null))), true);
  doc4.getNamedRanges = ranges;
  // 5. Hostile XML is refused at once (no quadratic scan).
  const started = Date.now();
  const hostile = m.preview({ base64: B64({ sheets: [{ name: 'Feuil1', xml: '<worksheet><sheetData>' + '<row>'.repeat(80000) + '</sheetData></worksheet>' }] }), fileName: 'x.xlsx' });
  check('80,000 unclosed rows: refused as not well-formed, in well under a second', [hostile.ok, /not well-formed/.test(hostile.error), Date.now() - started < 1000], [false, true, true]);
  const cells = m.preview({ base64: B64({ sheets: [{ name: 'Feuil1', xml: '<worksheet><sheetData><row r="1">' + '<c r="A1">'.repeat(50000) + '</row></sheetData></worksheet>' }] }), fileName: 'x.xlsx' });
  check('unclosed cells: refused the same way', /not well-formed/.test(cells.error), true);
  const started2 = Date.now();
  const reordered = m.preview({ base64: B64({ sheets: [{ name: 'Feuil1', xml: '<worksheet><sheetData>' + '</row>'.repeat(40000) + '<row>'.repeat(40000) + '</sheetData></worksheet>' }] }), fileName: 'x.xlsx' });
  check('end tags before their start tags (equal counts): refused as well, at once', [/not well-formed/.test(reordered.error), Date.now() - started2 < 1000], [true, true]);
  const nested = m.exec(() => m.s.uploadedAgendaXmlBalanced_('<row><row></row></row>', ['row']));
  const fine = m.exec(() => m.s.uploadedAgendaXmlBalanced_('<si><t xml:space="preserve">a</t><rPh sb="0"><t>b</t></rPh></si><si/><row r="1"/><row><c r="B2"/><c><f t="shared" si="0"/><v>1</v></c></row><tabColor rgb="x"/>', ['si', 't', 'rPh', 'row', 'c', 'f', 'v']));
  check('... a nested row refused; self-closing tags, xml:space and look-alike tags (tabColor) accepted', [nested, fine], [false, true]);
  const sst = m.exec(() => m.s.readUploadedAgendaWorkbook_(signed(xlsx({ parts: [] })))).ok;
  check('a normal workbook still reads', sst, true);
  // 6. Too large to store: refused in the preview, before any mark, Drive copy or write.
  const big = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  const rows = [['1.0', 'Audio']]; for (let i = 1; i <= 300; i++) rows.push(['1.' + i, 'A long synthetic title '.repeat(10).slice(0, 220) + i]);
  const before = props(big);
  const tooBig = big.apply({ roots: ['1'] }, { base64: B64({ sheets: [{ name: 'Feuil1', rows: rows }] }), keepCopy: true });
  check('a sheet too large to store: refused in the preview; no mark, no Drive copy, nothing stored', [/too large to be stored/.test(tooBig.error), big.marks(), big.driveFiles.filter((n) => /^Uploaded agenda/.test(n)).length, props(big) === before], [true, [], 0, true]);
  // 7. On/off: ad-hoc reports only, a boolean only.
  check('Agenda Source on/off: not a boolean -> refused', big.exec(() => big.s.useUploadedAgendaSource('yes')).ok, false);
  const main = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  main.apply({ roots: ['1'] });
  main.exec(() => main.s.useUploadedAgendaSource(false));
  main.docProps.setProperty('MEETING_TYPE', 'main');
  check('... a report that is now a main meeting cannot switch the uploaded agenda on', [main.exec(() => main.s.useUploadedAgendaSource(true)).error, main.docProps.getProperty('AGENDA_SOURCE')], ['An uploaded agenda is for ad-hoc reports only.', 'portal']);
  // 8. Approvals: against the agenda in use; agenda.csv is overridden explicitly; lists that cannot be read.
  const portal = report({ [PRIMARY_ID]: { tdocs: [t('S4aA269101', '4.3'), t('S4aA260218', '1.7')], agenda: 'S4aA260090' } });
  const pv = portal.preview({ base64: WORKBOOK, fileName: 'x.xlsx', selection: { roots: ['1'] } });
  check('a report built from the Portal agenda: the diff is against its agenda in use (first upload included)', [pv.built, pv.diff.removed.indexOf('4.3') !== -1, pv.diff.added.indexOf('1.7') !== -1], [true, true, true]);
  check('... applying needs the approval', /Approve the changes/.test(portal.apply({ roots: ['1'] }, { acks: { diff: false } }).error), true);
  const csv = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  csv.s.isAdhocAgendaCsvUrlFor_ = () => true;
  check('an agenda.csv is the Portal agenda: overriding it needs the acknowledgement', csv.apply({ roots: ['1'] }, { acks: { override: false } }).error, 'The Portal has the agenda (agenda.csv). Confirm that the uploaded agenda replaces it as the agenda of the report.');
  const down = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  down.s.readTdocListWorkbook_ = () => ({ ok: false, values: null, reason: 'HTTP 503' });
  const downPv = down.apply({ roots: ['1'] });
  check('a TDoc list that cannot be read: not 0 outside, an explicit acknowledgement', [downPv.preview.unchecked, downPv.error], [1, '1 TDoc list(s) could not be read, so their TDocs were not checked against the selection. Confirm to go on without that check.']);
  check('... with it: applied', down.apply({ roots: ['1'] }, { acks: { unchecked: true } }).ok, true);
  // 9. The TDocs outside cannot be recorded: the update stops before any change (never a stale summary).
  const rec = report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  rec.apply({ roots: ['1'] });
  rec.build();
  const recDoc = snapshot(rec.body);
  const set = rec.docProps.setProperty;
  rec.docProps.setProperty = (k, v) => { if (k === 'UPLOADED_AGENDA_OUTSIDE') throw new Error('Quota'); return set(k, v); };
  rec.lists[PRIMARY_ID].tdocs.push(t('S4aA260230', '1.4'));
  const recU = rec.update();
  rec.docProps.setProperty = set;
  check('the TDocs outside cannot be recorded: the update is refused, the report unchanged', [recU.success, /could not be recorded \(Quota\), so nothing was changed/.test(recU.error), snapshot(rec.body) === recDoc], [false, true, true]);
  // 10. Number cells as Excel shows them.
  const noise = rec.exec(() => rec.s.readUploadedAgendaWorkbook_(signed(xlsx({ sheets: [{ name: 'Feuil1', rows: [[{ num: '2' }, 'MBS'], [{ num: '2.2999999999999998' }, 'Noise']] }] })))).sheets[0];
  check('a number cell with binary noise is read as Excel shows it (2.3), with the number-cell warning', [noise.error, noise.items.map((x) => x.number), /row\(s\) 1, 2/.test(noise.warnings.join('|'))], ['', ['2', '2.3'], true]);
  // 11. Configure Meeting of a main meeting: no Agenda Source link.
  const mainDialog = configurableReport({ props: { MEETING_TYPE: 'main' } });
  mainDialog.s.configureMeetingSettings();
  check('Configure Meeting of a main meeting: no Agenda Source link', /openUploadedAgenda/.test(mainDialog.dialogs[mainDialog.dialogs.length - 1].html), false);
}

// ---------------------------------------------------------------- O
console.log('O. Owner review of PR #39: numbers the build adds; Build from Scratch and minutes; CENTRAL; switching; 3GPP data; linked maps');
{
  const STYLE = { HEADING2: 'H2', HEADING3: 'H3' };
  const builtHeadings = (r) => r.body._children.filter((c) => c.getType() !== 'TABLE' && c.getHeading && c.getHeading() !== 'NORMAL').map((c) => [c.getText(), c.getHeading()]);
  const previewed = (applied) => applied.preview.outline.map((h) => [h.text, STYLE[h.style]]);
  const WB_NUMBERS = POST_MEETING_ROWS().map((x) => String(x[0])).filter((n) => /^\d+(\.\d+)*$/.test(n));
  /** Heading numbers of the built report that a workbook item owns although it is not selected ([] is right). */
  const foreign = (r) => { const sel = JSON.parse(r.docProps.getProperty('UPLOADED_AGENDA_SELECTION') || '[]'); return builtHeadings(r).map((h) => h[0].split(' ')[0]).filter((n) => WB_NUMBERS.indexOf(n) !== -1 && sel.indexOf(n) === -1); };
  const fresh = (options) => report({ [PRIMARY_ID]: AUDIO_LIST() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA, options || {}));

  // C. 5.5.8 alone: refused until numbers are chosen; the proposed free numbers; the build writes what the preview showed.
  const a = fresh();
  const refused = a.apply({ items: ['5.5.8'] }, { closing: null });
  check('C: 5.5.8 alone, no numbers chosen -- Apply refused, naming the workbook items that own 5.5.9/5.5.10 and the remedies; nothing stored, no mark',
    [refused.ok, /5\.5\.9 is "5\.5\.9 6G key issue 9" in the workbook \(not selected\)/.test(refused.error), /Select 5\.6 "Close of the session", or choose free numbers \(e\.g\. 5\.7 and 5\.8\)/.test(refused.error), a.docProps.getProperty('UPLOADED_AGENDA'), a.marks()],
    [false, true, true, null, []]);
  check('... the preview marks the two headings and offers the free numbers', [refused.preview.closing.numbers, refused.preview.outline.slice(-2).map((h) => h.text), refused.preview.closing.alternative],
    [null, ['5.5.9 Any other business', '5.5.10 Close of the session'], { aob: '5.7', close: '5.8' }]);
  const applied = a.apply({ items: ['5.5.8'] });
  const built = a.build();
  check('... with the free numbers 5.7/5.8: applied and built; every heading is the preview\'s, style for style', [applied.ok, built.ok, JSON.stringify(builtHeadings(a)) === JSON.stringify(previewed(applied))], [true, true, true]);
  check('... the report ends with 5.7 Any other business and 5.8 Close of the session (Heading 2); 5.5.8 keeps its TDoc', [builtHeadings(a).slice(-2), a.outline().indexOf('S4aA260221') > a.outline().indexOf('# 5.5.8 6G key issue 8')],
    [[['5.7 Any other business', 'H2'], ['5.8 Close of the session', 'H2']], true]);
  check('... no heading takes the number of a workbook item that is not selected; the record keeps the numbers', [foreign(a), JSON.parse(a.exec(() => JSON.stringify(a.s.readUploadedAgenda_(a.docProps).record.closing)))], [[], { aob: '5.7', close: '5.8' }]);
  const before = JSON.stringify(builtHeadings(a));
  check('... an update keeps them: nothing renumbered or added', [a.update().success, JSON.stringify(builtHeadings(a)) === before], [true, true]);
  const own = fresh();
  const ownApplied = own.apply({ items: ['5.5.8'] }, { closing: { aob: '5.20', close: '5.21' } });
  own.build();
  check('C: numbers the owner types (5.20, 5.21): applied and written by the build', [ownApplied.ok, builtHeadings(own).slice(-2).map((h) => h[0])], [true, ['5.20 Any other business', '5.21 Close of the session']]);
  const tryNumbers = (closing) => { const x = fresh(); const res = x.apply({ items: ['5.5.8'] }, { closing: closing }); return [res.ok ? 'applied' : res.error.replace(/^preview: /, ''), x.docProps.getProperty('UPLOADED_AGENDA')]; };
  check('C: numbers that are taken, before the selection, out of order, or not numbers -- refused, nothing stored', [
    tryNumbers({ aob: '5.5.9', close: '5.8' }), tryNumbers({ aob: '5.3', close: '5.8' }), tryNumbers({ aob: '5.0.1', close: '5.8' }), tryNumbers({ aob: '5.4.1', close: '5.8' }),
    tryNumbers({ aob: '5.8', close: '5.7' }), tryNumbers({ aob: '5.7', close: '5.7' }), tryNumbers({ aob: 'x', close: '5.8' }), tryNumbers({ aob: '5.7' })], [
    ['"Any other business" cannot be 5.5.9: 5.5.9 is "5.5.9 6G key issue 9" in the workbook (not selected).', null],
    ['"Any other business" cannot be 5.3: 5.3 is "5.3 6G media study overview" in the workbook (not selected).', null],
    ['"Any other business" cannot be 5.0.1: 5.0.1 is "5.0.1 Opening of the session" in the report.', null],
    ['"Any other business" cannot be 5.4.1: it must come after the last selected item (5.5.8).', null],
    ['"Close of the session" must come after "Any other business".', null], ['"Close of the session" must come after "Any other business".', null],
    ['Give "Any other business" a number such as 5.7.', null], ['Give "Close of the session" a number such as 5.8.', null]]);
  const tk = fresh();
  const tokenPv = tk.preview({ base64: WORKBOOK, fileName: 'x.xlsx', selection: { items: ['5.5.8'] }, closing: { aob: '5.7', close: '5.8' } });
  const swapped = tk.exec(() => tk.s.applyUploadedAgenda({ base64: WORKBOOK, fileName: 'x.xlsx', selection: { items: ['5.5.8'] }, closing: { aob: '5.20', close: '5.21' }, token: tokenPv.token, acks: { outside: true, background: true } }));
  check('C: the token covers the numbers: numbers other than the previewed ones are refused', [swapped.ok, /changed since the preview/.test(swapped.error)], [false, true]);
  // Mixed SWG subsets and other single items: real builds, compared with the preview; never a number of an unselected item.
  [['Audio 1.7 and 6G 5.5.8', { items: ['1.7', '5.5.8'] }, { aob: '5.7', close: '5.8' }], ['Video 3.4 and the RTC section (which has its closing item)', { roots: ['4'], items: ['3.4'] }, { aob: null, close: null }],
    ['the Audio section and 6G 5.5.8', { roots: ['1'], items: ['5.5.8'] }, { aob: null, close: null }], ['MBS 2.3 and 6G 5.5.14 (free natural numbers)', { items: ['2.3', '5.5.14'] }, { aob: '5.5.15', close: '5.5.16' }],
    ['Video 3.2 alone', { items: ['3.2'] }, { aob: '3.7', close: '3.8' }], ['6G without its closing item (AOB and Close no longer share one number)', { roots: ['5'], exclude: ['5.6'] }, { aob: '5.5.15', close: '5.5.16' }]].forEach(([name, selection, numbers]) => {
    const r = fresh();
    const ap = r.apply(selection);
    const bt = r.build();
    check('C: ' + name + ' -- applied, built as previewed, closing numbers ' + JSON.stringify(numbers) + ', no number of an unselected workbook item',
      [ap.ok, bt.ok, JSON.stringify(builtHeadings(r)) === JSON.stringify(previewed(ap)), ap.preview.closing.numbers, foreign(r)], [true, true, true, numbers, []]);
  });
  // A heading of the administration on a workbook number: no alternative -- blocked until that item is selected.
  const ADMIN_ROWS = [['5.0', '6G SWG meeting'], ['5.0.1', 'Welcome'], ['5.5', '6G key issues'], ['5.5.7', 'KI 7'], ['5.5.8', 'KI 8'], ['5.6', 'Close of the session']];
  const adm = fresh();
  const blocked = adm.apply({ items: ['5.5.8'] }, { base64: B64({ sheets: [{ name: 'Feuil1', rows: ADMIN_ROWS }] }) });
  check('C: the build would write "5.0.1 Opening of the session" where the workbook has 5.0.1 "Welcome": Apply refused, naming it', [blocked.ok, blocked.error, adm.docProps.getProperty('UPLOADED_AGENDA')],
    [false, 'The build adds "5.0.1 Opening of the session", but 5.0.1 is "Welcome" in the workbook. Select 5.0.1 too: the build then numbers its administration after it.', null]);
  const admOk = adm.apply({ items: ['5.0.1', '5.5.8'] }, { base64: B64({ sheets: [{ name: 'Feuil1', rows: ADMIN_ROWS }] }) });
  const admBuilt = adm.build();
  check('... with 5.0.1 selected: the administration follows it (5.0.2), built as previewed', [admOk.ok, admBuilt.ok, JSON.stringify(builtHeadings(adm)) === JSON.stringify(previewed(admOk)), builtHeadings(adm).map((h) => h[0]).filter((h) => /Opening of the session/.test(h))],
    [true, true, true, ['5.0.2 Opening of the session']]);
  // Stored numbers that no longer fit (a tampered record) or are missing: the build is refused before the document changes.
  const tampered = fresh();
  tampered.apply({ items: ['5.5.8'] });
  tampered.build();
  const tamperedDoc = snapshot(tampered.body);
  const record = JSON.parse(tampered.exec(() => JSON.stringify(tampered.s.readUploadedAgenda_(tampered.docProps).record)));
  record.closing = { aob: '5.5.9', close: '5.5.10' };
  tampered.exec(() => tampered.s.writeUploadedAgenda_(tampered.docProps, record));
  const tb = tampered.build();
  check('C: stored numbers that belong to other items: Build from Scratch refused, the document as it was', [tb.ok, /do not fit .*5\.5\.9 is "5\.5\.9 6G key issue 9"/.test(tb.error || tb.message), snapshot(tampered.body) === tamperedDoc], [false, true, true]);
  delete record.closing;
  tampered.exec(() => tampered.s.writeUploadedAgenda_(tampered.docProps, record));
  const tu = tampered.update();
  check('... a record without its numbers cannot be read: the update is refused too, nothing changed', [/cannot be read \(closing numbers\)/.test(tampered.exec(() => tampered.s.uploadedAgendaState_(null)).error), tu.success, snapshot(tampered.body) === tamperedDoc], [true, false, true]);

  // D. Build from Scratch: pending agenda, minutes, the warning, copy-first.
  const m = fresh({ drive: makeFakeDrive() });
  const copies = [];
  let copyFails = false;
  m.s.DriveApp.getFileById = (id) => {
    if (id !== 'REPORTdoc000000000000000000000000000000000') throw new Error('File not found: ' + id);
    return { getName: () => 'SA4 report (synthetic)', getParents: () => { let n = 1; return { hasNext: () => n-- > 0, next: () => ({ folder: 'reports' }) }; },
      makeCopy: (name, folder) => { if (copyFails) throw new Error('Drive quota'); copies.push([name, !!folder]); return { getUrl: () => 'https://docs.google.com/document/d/COPY' + copies.length + '/edit' }; } };
  };
  let asked = '';
  const ui = { alert: (title, text) => { asked = text; return 'NO'; }, ButtonSet: { YES_NO: 'YES_NO' }, Button: { YES: 'YES', NO: 'NO' } };
  const question = () => { m.exec(() => m.s.confirmTemplateBuildFromScratch_(ui)); return asked; };
  m.apply({ roots: ['1'] });
  m.build();
  check('D: built, nothing pending: the Build from Scratch question is as before (no agenda warning)', /^This replaces the content of this document/.test(question()), true);
  const at17 = m.body._children.findIndex((c) => c.getText && c.getText() === '1.7 Audio liaison statements');
  m.body.insertParagraph(at17 + 1, 'MINUTES: the group agreed the liaison reply.');
  const heads = headings(m);
  const noAck = m.apply({ roots: ['1', '3'] }, { acks: { rebuild: false } });
  check('D: a new agenda for a built report: Apply needs the explicit acknowledgement that Build from Scratch replaces the minutes', [noAck.ok, /Build from Scratch, which replaces the whole document and removes the minutes typed in it/.test(noAck.error)], [false, true]);
  const pending = m.apply({ roots: ['1', '3'] });
  check('... with it: applied, the message says PENDING and what the build will do', [pending.ok, /It is PENDING: it takes effect only at the next Build from Scratch, which replaces the whole document/.test(pending.message)], [true, true]);
  check('... Report Status Summary, the dialog and Configure Meeting show the pending change', [/agenda change is pending.*Save a copy of the report first/.test(m.exec(() => m.s.uploadedAgendaStatusLines_(null)).join('')),
    m.exec(() => m.s.uploadedAgendaData()).pending, /PENDING: it takes effect at the next Build from Scratch/.test(m.exec(() => m.s.uploadedAgendaConfigStatus_()))], [true, 'pending', true]);
  const mu = m.update();
  check('D: Update Report Now with the change pending: no heading renumbered, added or removed, the minutes kept', [mu.success, JSON.stringify(headings(m)) === JSON.stringify(heads),
    m.body._children.some((c) => c.getText && c.getText() === 'MINUTES: the group agreed the liaison reply.')], [true, true, true]);
  const warned = question();
  check('D: the Build from Scratch question starts with the agenda change: new headings, minutes removed everywhere, no copy saved', [/^⚠️ AGENDA CHANGE: this build writes the uploaded agenda "Synthetic post meeting agenda\.xlsx" \(16 items\)/.test(warned),
    /new headings: 3\.0, 3\.1, 3\.2, 3\.3, 3\.4, 3\.5, 3\.6/.test(warned), /Minutes typed under ANY heading are removed/.test(warned), /❌ No copy of the report was saved after the agenda was applied/.test(warned), /This replaces the content of this document/.test(warned)],
    [true, true, true, true, true]);
  const saved = m.exec(() => m.s.saveReportCopyBeforeAgendaChange());
  check('D: Save a copy of this report: a copy in the report\'s folder, recorded', [saved.ok, copies.length, copies[0][1], /^SA4 report \(synthetic\) \(copy before agenda change \d{4}-\d\d-\d\d \d\d:\d\d UTC\)$/.test(saved.name), m.exec(() => m.s.uploadedAgendaData()).backup.url],
    [true, 1, true, true, 'https://docs.google.com/document/d/COPY1/edit']);
  check('... the question names the copy', /✅ A copy of the report was saved at .*"SA4 report \(synthetic\) \(copy before agenda change/.test(question()), true);
  m.docProps.setProperty('UPLOADED_AGENDA_BACKUP', JSON.stringify({ v: 1, at: '2000-01-01T00:00:00.000Z', name: 'old copy', url: 'https://docs.google.com/document/d/OLD/edit' }));
  check('... a copy older than the agenda change does not count', /❌ No copy/.test(question()), true);
  m.docProps.setProperty('UPLOADED_AGENDA_BACKUP', JSON.stringify({ v: 1, at: '2999-01-01T00:00:00.000Z', name: 'x', url: 'javascript:alert(1)' }));
  check('... a stored link that is not a Google Docs link is never shown as a link', m.exec(() => m.s.uploadedAgendaData()).backup.url, '');
  copyFails = true;
  const failedCopy = m.exec(() => m.s.saveReportCopyBeforeAgendaChange());
  check('... a copy that cannot be saved: the reason, nothing changed', [failedCopy.ok, failedCopy.error, JSON.parse(m.docProps.getProperty('UPLOADED_AGENDA_BACKUP')).name], [false, 'The copy of the report could not be saved (Drive quota). Nothing was changed.', 'x']);
  const mb = m.build();
  check('D: Build from Scratch then writes the new agenda; nothing is pending and the question has no warning any more', [mb.ok, headings(m).indexOf('3.4 Video topic C') !== -1 || headings(m).some((h) => /^3\.4 /.test(h)), m.exec(() => m.s.uploadedAgendaData()).pending, /^This replaces/.test(question())], [true, true, '', true]);
  m.exec(() => m.s.useUploadedAgendaSource(false));
  check('D: switched to the Portal agenda while the uploaded one is in effect: the question warns that the build returns to the Portal agenda', /⚠️ AGENDA CHANGE: this build returns to the Portal agenda/.test(question()), true);
  check('... the dialog shows it as pending', m.exec(() => m.s.uploadedAgendaData()).portalPending, true);
  // The scripts of the two dialogs parse (the page is built from strings).
  const scriptOf = (html) => html.slice(html.indexOf('<script>') + 8, html.lastIndexOf('</script>'));
  const parses = (html) => { try { new Function(scriptOf(html)); return true; } catch (e) { return e.message; } };
  check('D/A: the Agenda Source and Linked Meetings pages are valid scripts', [parses(m.exec(() => m.s.uploadedAgendaHtml_())), parses(m.exec(() => m.s.linkedMeetingsHtml_()))], [true, true]);

  // A. CENTRAL: registration is not supported (the deployed CENTRAL does not know linked or uploaded-agenda reports).
  const page = m.exec(() => m.s.uploadedAgendaHtml_());
  const linkedPage = m.exec(() => m.s.linkedMeetingsHtml_());
  check('A: the dialogs say that registering with CENTRAL is not supported; nothing promises a "2.32.0 or later" CENTRAL any more',
    [/registering this report with the CENTRAL add-on is <b>not supported<\/b>/.test(page), /Registering a report with linked meetings with the CENTRAL add-on is <b>not supported<\/b>/.test(linkedPage), /registration is not supported for a report with linked meetings/.test(linkedPage), /2\.32\.0 or later/.test(CODE)],
    [true, true, true, false]);
  const noCentral = fresh().apply({ roots: ['1'] }, { acks: { background: false } });
  check('... Apply without the confirmation: refused, saying registration is not supported', noCentral.error, 'Confirm that this report is not registered with the CENTRAL add-on. Registration is not supported for a report with an uploaded agenda: the deployed CENTRAL does not know uploaded agendas.');

  // 4. Switching Portal <-> uploaded with builds and updates in between.
  const sw = report({ [PRIMARY_ID]: Object.assign(AUDIO_LIST(), { agenda: 'S4aA260090' }) });
  const portalHeads = headings(sw);
  const state = () => [sw.docProps.getProperty('AGENDA_SOURCE'), sw.marks(), JSON.parse(sw.docProps.getProperty('UPLOADED_AGENDA_SELECTION') || 'null')];
  sw.apply({ items: ['1.7', '5.5.8'] });
  const step1 = [sw.update().success, JSON.stringify(headings(sw)) === JSON.stringify(portalHeads)].concat(state());
  sw.build();
  const uploadedHeads = headings(sw);
  const step2 = [uploadedHeads[0], uploadedHeads.slice(-2)].concat(state());
  sw.exec(() => sw.s.useUploadedAgendaSource(false));
  const step3 = [sw.update().success, JSON.stringify(headings(sw)) === JSON.stringify(uploadedHeads)].concat(state());
  sw.build();
  sw.update(); // as report() made the first one: built, then updated
  const step4 = [JSON.stringify(headings(sw)) === JSON.stringify(portalHeads)].concat(state());
  const again = sw.apply({ items: ['1.7', '5.5.8'] }, { useStored: true });
  sw.build();
  const step5 = [again.ok, JSON.stringify(headings(sw)) === JSON.stringify(uploadedHeads)].concat(state());
  check('4: Portal -> uploaded (pending; the update keeps the Portal headings) -> built -> Portal (the update keeps the uploaded headings) -> built -> uploaded again',
    [step1, step2, step3, step4, step5], [
      [true, true, 'uploaded', ['SA4_UPLOADED_AGENDA'], null],
      ['1.0 Audio SWG meeting', ['5.7 Any other business', '5.8 Close of the session'], 'uploaded', ['SA4_UPLOADED_AGENDA'], ['1.0', '1.7', '5.0', '5.5', '5.5.8']],
      [true, true, 'portal', ['SA4_UPLOADED_AGENDA'], ['1.0', '1.7', '5.0', '5.5', '5.5.8']],
      [true, 'portal', [], null],
      [true, true, 'uploaded', ['SA4_UPLOADED_AGENDA'], ['1.0', '1.7', '5.0', '5.5', '5.5.8']]]);

  // 4. Missing or malformed 3GPP data.
  const down = fresh();
  down.apply({ roots: ['1'] });
  down.build();
  const downDoc = snapshot(down.body);
  const fetch = down.s.UrlFetchApp.fetch;
  down.s.UrlFetchApp.fetch = (url, opt) => (/GenerateDocumentList/.test(url) ? { getResponseCode: () => 503, getContentText: () => 'Service Unavailable', getBlob: () => null, getContent: () => [] } : fetch(url, opt));
  const du = down.update();
  const db = down.build();
  down.s.UrlFetchApp.fetch = fetch;
  check('4: the Portal TDoc list cannot be read (HTTP 503): update and Build from Scratch refused with the reason, the document as it was',
    [du.success, /Could not download TDOC list: HTTP 503/.test(du.error), db.ok, /HTTP 503/.test(db.error || db.message), snapshot(down.body) === downDoc], [false, true, false, true, true]);
  const odd = report({ [PRIMARY_ID]: { tdocs: [t('S4aA260218', '1.7'), t('S4aA260240', 'TBD'), t('S4aA260241', ' 1.7 '), t('S4aA260243', '1.7.'), t('S4aA260244', '5.5.8')], agenda: null } }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
  const oddApplied = odd.apply({ roots: ['1'] });
  const oddBuilt = odd.build();
  check('4: malformed agenda items in the list ("TBD", "1.7.", " 1.7 "): the padded one placed, the others named in the preview and the build, never a heading',
    [oddApplied.preview.checks[0].unknown, oddBuilt.ok, odd.order(), /TBD \(1\), 1\.7\. \(1\), 5\.5\.8 \(1\)/.test(buildNote(oddBuilt)), headings(odd).filter((h) => /^(TBD|1\.7\.) /.test(h))],
    [[{ item: 'TBD', tdocs: 1 }, { item: '1.7.', tdocs: 1 }], true, ['S4aA260218', 'S4aA260241'], true, []]);
  const cols = fresh();
  cols.s.readTdocListWorkbook_ = () => ({ ok: true, values: [['TDoc', 'Title'], ['S4aA260218', 'x']], reason: '' });
  const colsPv = cols.apply({ roots: ['1'] });
  check('4: a list without its "Agenda item" column: not checked (never "0 outside"), Apply needs the explicit acknowledgement', [colsPv.preview.checks[0].error, colsPv.preview.unchecked, colsPv.ok],
    ['The TDoc list has no "TDoc" or "Agenda item" column, so its TDocs could not be checked.', 1, false]);

  // 4. Linked source mapping: a linked TDoc mapped to an item outside the selection stays named (it vanished before).
  const linkedRecord = { key: 'L1', meetingId: LINKED_ID, name: 'Synthetic AHG call (continued)', startDate: '2027-01-12', endDate: '2027-01-12',
    tdocListUrl: LIST_URL(LINKED_ID), agendaTdoc: '', anchor: { tdoc: 'S4aA270001', acceptedAt: '2027-01-12T10:00:00Z' }, ftpBase: '', revisionsUrl: '', agendaMap: { '1.12': '3.3', '5.5.8': '1.7' } };
  const lk = report({ [PRIMARY_ID]: { tdocs: [t('S4aA260218', '1.7')], agenda: 'S4aA260090' }, [LINKED_ID]: { tdocs: [t('S4aA270001', '1.3'), t('S4aA270003', '5.5.8'), t('S4aA270004', '1.12')], agenda: null } }, { noBuild: true });
  lk.docProps.setProperty('LINKED_MEETINGS', JSON.stringify({ v: 1, sources: [linkedRecord], sessionSources: {} }));
  const lkApplied = lk.apply({ roots: ['1'] });
  const lkBuilt = lk.build();
  check('4: linked map 5.5.8 -> 1.7 (in the selection) and 1.12 -> 3.3 (outside): the preview counts each; the build places S4aA270003 under 1.7 and not S4aA270004',
    [lkApplied.preview.checks[1].placedItems, lkApplied.preview.checks[1].outside, lkBuilt.ok, lk.outline().indexOf('S4aA270003') > lk.outline().indexOf('# 1.7 Audio liaison statements'), lk.order().indexOf('S4aA270004')],
    [['1.3', '1.7'], [{ item: '3.3', tdocs: 1 }], true, true, -1]);
  const lkU = lk.update();
  check('... the TDoc mapped outside the report is named by the build, Update Report Now and Report Status Summary (it was silent)',
    [/S4aA270004 \(L1, 1\.12\)/.test(buildNote(lkBuilt)), (lkU.linkedSkipped || []).map((x) => x.tdoc), /S4aA270004 \(L1, agenda item 1\.12\)/.test(lk.exec(() => lk.s.linkedSkippedStatusLines_(null)).join('\n'))], [true, ['S4aA270004'], true]);
  linkedRecord.agendaMap['1.12'] = 'exclude';
  lk.docProps.setProperty('LINKED_MEETINGS', JSON.stringify({ v: 1, sources: [linkedRecord], sessionSources: {} }));
  check('... excluded on purpose: no longer named', lk.exec(() => lk.s.linkedSkippedStatusLines_(null)).join(''), '');
  linkedRecord.agendaMap['1.12'] = '1.6';
  lk.docProps.setProperty('LINKED_MEETINGS', JSON.stringify({ v: 1, sources: [linkedRecord], sessionSources: {} }));
  check('... mapped to an item of the report: not named, and the next update places it under 1.6', [lk.exec(() => lk.s.linkedSkippedStatusLines_(null)).join(''), lk.update().success,
    lk.outline().indexOf('S4aA270004') > lk.outline().indexOf('# 1.6 Audio topic D') && lk.outline().indexOf('S4aA270004') < lk.outline().indexOf('# 1.7 Audio liaison statements')], ['', true, true]);

  // Third independent review.
  // 1. "Document Reallocations" (opening item + 3) is reserved: a workbook item there blocks, and no typed number may take it.
  const REALLOC_ROWS = [['5.0', '6G SWG meeting'], ['5.0.3', 'Approval of the agenda'], ['5.5', '6G key issues'], ['5.5.8', 'KI 8'], ['5.6', 'Close of the session']];
  const ra = fresh().apply({ items: ['5.5.8'] }, { base64: B64({ sheets: [{ name: 'Feuil1', rows: REALLOC_ROWS }] }) });
  check('R1: the build writes "5.0.3 Document Reallocations" when the report has a reallocation, but the workbook has 5.0.3: Apply refused', [ra.ok, /"5\.0\.3 Document Reallocations" when the report has a reallocation, but 5\.0\.3 is "Approval of the agenda"/.test(ra.error)], [false, true]);
  check('... a typed closing number on the reallocation heading is refused', tryNumbers({ aob: '5.0.3', close: '5.21' })[0], '"Any other business" cannot be 5.0.3: 5.0.3 is "5.0.3 Document Reallocations" in the report.');
  // 3. Numbers compare as numbers; no leading zeros.
  check('R3: 5.06 is 5.6 (a workbook item); a leading zero is refused', [tryNumbers({ aob: '5.06', close: '5.07' })[0], tryNumbers({ aob: '5.07', close: '5.08' })[0]],
    ['Give "Any other business" a number such as 5.7.', 'Give "Any other business" a number such as 5.7.']);
  // 4. A natural number the report cannot store is a clash, not a record that cannot be read.
  const big = fresh().preview({ base64: B64({ sheets: [{ name: 'Feuil1', rows: [['7.0', 'X'], ['7.999', 'Last']] }] }), fileName: 'x.xlsx', selection: { roots: ['7'] } });
  check('R4: after 7.999 the natural 7.1000 cannot be stored: a choice is needed (7.1000 is never stored)', [big.closing.numbers, /7\.1000, a number the report cannot use/.test(big.closing.clashes[0])], [null, true]);
  // 5. An agenda numbered 1, 2, 3: the closing item after the selection is suggested.
  const flat = fresh().preview({ base64: B64({ sheets: [{ name: 'Feuil1', rows: [['1', 'Audio'], ['2', 'Video'], ['3', 'Close of the meeting']] }] }), fileName: 'x.xlsx', selection: { items: ['1'] } });
  check('R5: agendas numbered 1, 2, 3: "3 Close of the meeting" suggested', flat.closing.suggest, [{ number: '3', title: 'Close of the meeting' }]);
  // 2. A pending retitle or other closing numbers (the same selected numbers) shows as pending.
  const rt = fresh();
  rt.apply({ roots: ['1'] });
  rt.build();
  check('R2: built: nothing pending', rt.exec(() => rt.s.uploadedAgendaData()).pending, '');
  const renamed = POST_MEETING_ROWS().map((x) => (x[0] === '1.3' ? ['1.3', 'Audio topic A (renamed)'] : x));
  rt.apply({ roots: ['1'] }, { base64: B64({ sheets: [{ name: 'Feuil1', rows: renamed }] }) });
  check('... the same numbers with 1.3 retitled: pending in the dialog, the status and Configure Meeting; the question names it',
    [rt.exec(() => rt.s.uploadedAgendaData()).pending, /agenda change is pending/.test(rt.exec(() => rt.s.uploadedAgendaStatusLines_(null)).join('')), /PENDING/.test(rt.exec(() => rt.s.uploadedAgendaConfigStatus_())), /renamed: 1\.3/.test(rt.exec(() => rt.s.uploadedAgendaBuildWarning_()))],
    ['pending', true, true, true]);
  const cn = fresh();
  cn.apply({ items: ['5.5.8'] });
  cn.build();
  cn.apply({ items: ['5.5.8'] }, { useStored: true, closing: { aob: '5.20', close: '5.21' } });
  check('... the same selection with other closing numbers: pending, and the question names the new numbers', [cn.exec(() => cn.s.uploadedAgendaData()).pending, /headings the build adds .*: 5\.20, 5\.21/.test(cn.exec(() => cn.s.uploadedAgendaBuildWarning_()))], ['pending', true]);
  cn.build();
  check('... built: they are written, nothing pending', [builtHeadings(cn).slice(-2).map((h) => h[0]), cn.exec(() => cn.s.uploadedAgendaData()).pending], [['5.20 Any other business', '5.21 Close of the session'], '']);
}

// ---------------------------------------------------------------- M
console.log('M. What changed');
{
  const start = CODE.indexOf(I38_SECTION_START);
  const section = CODE.slice(start, CODE.indexOf('// END OF ISSUE 38', start));
  const declared = [...section.matchAll(/^function ([A-Za-z0-9_$]+)\(/gm)].map((x) => x[1]);
  check('the section: these functions, nothing else', declared, I38_SECTION_FUNCTIONS);
  check('the section has no year, TDoc prefix or meeting ID in its code (nothing inferred from them)', section.split('\n').filter((l) => !/^\s*(\/\/|\*)/.test(l)).filter((l) => /\b20(2|3)\d\b|S4a[A-Z]2\d|\b8\d{4}\b/.test(l)), []);
  // The functions whose text differs from the code without this layer (derived, not the ledger's own list).
  const END = '\n}\n';
  const bodies = (code) => {
    const m = {};
    code.split(/\n(?=function [A-Za-z0-9_$]+\()/).forEach((p) => { const x = /^function ([A-Za-z0-9_$]+)\(/.exec(p); if (x) m[x[1]] = p.indexOf(END) === -1 ? p : p.slice(0, p.indexOf(END) + 2); });
    return m;
  };
  const changed = (now, before) => { const a = bodies(now); const b = bodies(before); return Object.keys(b).filter((n) => a[n] !== undefined && a[n] !== b[n]).sort(); };
  // The AHG revisions folder (2026-12-16) came later and has its own ledger: it is taken out first here.
  const CODE_I38 = hasAhgRevisionsFolder(CODE) ? codeWithoutAhgRevisionsFolder(CODE).code : CODE;
  const CREATOR_I38 = creatorHasAhgRevisionsFolder(CREATOR) ? creatorWithoutAhgRevisionsFolder(CREATOR).code : CREATOR;
  const codeChanged = changed(CODE_I38, codeWithoutIssue38(CODE).code);
  const creatorChanged = changed(CREATOR_I38, creatorWithoutIssue38(CREATOR).code);
  check('the hooks are in these released functions only (derived from the code; the PR #37 linked-meetings dialog for the CENTRAL wording)', codeChanged,
    ['acceptLinkedMeeting', 'analyzeReportStatus', 'assertMeetingReadyToBuild_', 'buildSkeletonWithTdocTables', 'configureMeetingSettings', 'continuousUpdateCore_', 'continuousUpdateForDocument_', 'downloadAndGroupTdocs_', 'enableAutomaticUpdatesForAddon', 'getBuildReadiness_', 'getMeetingContext_', 'linkedMeetingsHtml_', 'linkedSkippedStatusLines_', 'linkedSkippedSummary_', 'perfTimed_']);
  check('... the ledger names the same functions', I38_CHANGED_FUNCTIONS.slice().sort(), codeChanged);
  check('ReportCreator.js: the menu item, the outcome text, the creation hint, the Build from Scratch question (derived)', [creatorChanged, I38_CREATOR_CHANGED_FUNCTIONS.slice().sort(), (CREATOR.match(/'openUploadedAgenda'/g) || []).length],
    [['buildTemplateReportMenu_', 'confirmTemplateBuildFromScratch_', 'describeNewReportProposal_', 'describeUpdateReportNowFailure_'], ['buildTemplateReportMenu_', 'confirmTemplateBuildFromScratch_', 'describeNewReportProposal_', 'describeUpdateReportNowFailure_'], 1]);
  check('the section stands before the ISSUE 36 section (which stays last)', start < CODE.indexOf('// ISSUE 36:'), true);
  check('the page escapes every workbook text it shows (no raw item, title, file or sheet name)', (() => {
    const html = CODE.slice(CODE.indexOf('function uploadedAgendaHtml_('));
    return !/\+(?:it|g|x|o|p\.file|d\.stored\.file|s)\.(?:title|number|name|text|item|list|workbook)\+/.test(html.slice(0, html.indexOf('\n}\n')));
  })(), true);
}

// ---------------------------------------------------------------- P
console.log('P. Live test B: typed minutes survive Update Report Now (the minutes guard)');
{
  const MARK = 'MINUTES TEST 1';
  const IDS = ['S4aA260218', 'S4aA260219', 'S4aA260220', 'S4aA260221', 'S4aA260222', 'S4aA260223', 'S4aA260224', 'S4aA260225', 'S4aA260226', 'S4aA260227', 'S4aA260228', 'S4aA260229', 'S4aA260230'];
  const LIVE = () => ({ tdocs: IDS.map((id) => t(id, '1.7', id === 'S4aA260221' ? { status: 'revised' } : {})), agenda: null });
  const logOf = (r) => { const lines = []; r.s.Logger.log = (m) => { lines.push(String(m)); }; return lines; };
  const hasMark = (r) => r.body._children.some((c) => c.getType() !== 'TABLE' && String(c.getText()).indexOf(MARK) !== -1);
  // The live sequence: 1.7 alone built (13 TDocs), updated, then the whole Audio section applied and PENDING.
  const live = () => {
    const r = report({ [PRIMARY_ID]: LIVE() }, Object.assign({ noBuild: true }, NO_PORTAL_AGENDA));
    r.apply({ items: ['1.7'] });
    r.build();
    r.update();
    r.apply({ roots: ['1'] });
    return r;
  };
  const r0 = live();
  check('the live conditions: built with 1.7 alone, the whole section pending, 13 TDocs under 1.7', [r0.exec(() => r0.s.uploadedAgendaData()).pending !== '', r0.order().length], [true, 13]);
  const kids = r0.body._children;
  const h = kids.findIndex((c) => c.getType() !== 'TABLE' && /^1\.7 /.test(c.getText()));
  const end = kids.findIndex((c, i) => i > h && c.getType() !== 'TABLE' && c.getHeading() !== 'NORMAL');
  const cases = [];
  for (let i = h + 1; i <= end; i++) {
    cases.push({ at: i });
    if (i < end && kids[i].getType() !== 'TABLE' && kids[i].getText() === '') cases.push({ into: i });
  }
  const results = cases.map((c) => {
    const r = live();
    if (c.into !== undefined) r.body._children[c.into].setText(MARK); else r.body.insertParagraph(c.at, MARK);
    const before = r.body._children.findIndex((x) => x.getType() !== 'TABLE' && x.getText() === MARK);
    const log = logOf(r);
    const u = r.update();
    const after = r.body._children.findIndex((x) => x.getType() !== 'TABLE' && x.getText() === MARK);
    return { ok: u.success === true && after === before && !u.minutesGuard && log.indexOf('=== COMPLETE ===') !== -1 && log.some((l) => /^Minutes guard: 1 typed paragraph/.test(l)), c: c };
  });
  check('a paragraph typed anywhere under 1.7 (each position, new or into an empty line): Update Report Now keeps it where it stood, COMPLETE (' + cases.length + ' positions)',
    results.filter((x) => !x.ok).map((x) => x.c), []);

  // The guard: a stage that removes typed text is named, the text put back where it stood, and the update is not COMPLETE.
  const r = live();
  const at = r.body._children.findIndex((c, i) => i > h && c.getType() === 'TABLE') + 1;
  r.body.insertParagraph(at, MARK);
  const prev = r.body._children[at - 1];
  const real = r.s.rearrangeRevisionTables_;
  r.s.rearrangeRevisionTables_ = function () { const p = r.body._children.find((x) => x.getType() !== 'TABLE' && x.getText() === MARK); r.body.removeChild(p); return real.apply(this, arguments); };
  const log = logOf(r);
  const u = r.update();
  r.s.rearrangeRevisionTables_ = real;
  const back = r.body._children.findIndex((x) => x.getType() !== 'TABLE' && x.getText() === MARK);
  check('a stage that removes typed text: named (the revision stage), put back right after the element it followed', [u.success, u.minutesGuard && u.minutesGuard.removed.map((x) => [x.text, /rearrangeRevisionTables_/.test(x.stage), x.restored]), back === r.body._children.indexOf(prev) + 1],
    [true, [[MARK, true, true]], true]);
  check('... the log names it and does not say COMPLETE', [log.some((l) => /TYPED TEXT REMOVED by revision ordering/.test(l)), log.some((l) => /^Minutes guard: TYPED TEXT REMOVED by revision ordering.*: a paragraph of 14 characters under 1\.7; put back where it stood\.$/.test(l)), log.indexOf('=== COMPLETE ==='), log.some((l) => /^=== NOT COMPLETE: typed text was removed/.test(l))], [true, true, -1, true]);
  const said = r.exec(() => r.s.describeMinutesGuard_(u.minutesGuard));
  check('... Update Report Now says it first: removed, by which stage, put back', [/^⚠️ TEXT TYPED IN THE REPORT WAS REMOVED during this update and has been PUT BACK/.test(said), /"MINUTES TEST 1" \(under 1\.7 .*\) -- removed by revision ordering.*; put back/.test(said)], [true, true]);
  const u2 = r.update();
  check('... the next update: nothing removed, COMPLETE again', [u2.success, !!u2.minutesGuard, hasMark(r)], [true, false, true]);

  // A failing update that had removed typed text puts it back before it ends.
  const f = live();
  f.body.insertParagraph(at, MARK);
  const realT = f.s.rearrangeRevisionTables_;
  f.s.rearrangeRevisionTables_ = function () { f.body.removeChild(f.body._children.find((x) => x.getType() !== 'TABLE' && x.getText() === MARK)); throw new Error('synthetic failure'); };
  const fu = f.update();
  f.s.rearrangeRevisionTables_ = realT;
  check('a failing update that removed typed text: the update fails, the text is back, and its result says so', [fu.success, hasMark(f), fu.minutesGuard && fu.minutesGuard.removed.map((x) => [x.text, x.restored])], [false, true, [[MARK, true]]]);
  const describeWithGuard = new Function(CODE.match(/function describeMinutesGuard_\(guard\) \{[\s\S]*?\n\}\n/)[0] + CREATOR.match(/function describeUpdateReportNowFailure_\(result\) \{[\s\S]*?\n\}\n/)[0] + '\nreturn describeUpdateReportNowFailure_;')();
  const both = describeWithGuard({ success: true, minutesGuard: u.minutesGuard, collectorFailures: [{ step: 'RSS', error: 'HTTP 503' }] });
  check('... Update Report Now: the removed text first, then what else it has to say (a failed part)', [/^⚠️ TEXT TYPED/.test(both), /\n\nThe report update finished, but one part failed:\n• RSS: HTTP 503/.test(both)], [true, true]);

  // Moved, not lost: a stage that copies the paragraph elsewhere and removes the original (as the structure repair moves a
  // section) is not reported and nothing is put back.
  const m = live();
  m.body.insertParagraph(at, MARK);
  const realM = m.s.rearrangeRevisionTables_;
  m.s.rearrangeRevisionTables_ = function () {
    const kids = m.body._children;
    const p = kids.find((x) => x.getType() !== 'TABLE' && x.getText() === MARK);
    const head = kids.find((x) => x.getType() !== 'TABLE' && /^1\.7 /.test(x.getText()) && x.getHeading() !== 'NORMAL');
    m.body.insertParagraph(kids.length - 1, head.copy());
    m.body.insertParagraph(kids.length - 1, p.copy());
    m.body.removeChild(p);
    return realM.apply(this, arguments);
  };
  const mlog = logOf(m);
  const mu = m.update();
  m.s.rearrangeRevisionTables_ = realM;
  check('moved by a stage with its heading (as the structure repair moves a section): no alarm, not put back, COMPLETE', [mu.success, !!mu.minutesGuard, m.body._children.filter((x) => x.getType() !== 'TABLE' && x.getText() === MARK).length, mlog.indexOf('=== COMPLETE ===') !== -1, mlog.some((l) => /is in the document elsewhere/.test(l))],
    [true, false, 1, true, true]);
  // The structure repair may write the moved heading anew ("1.7" becomes "1.7 <title>"): the agenda number decides.
  const m2 = live();
  m2.body.insertParagraph(at, MARK);
  const realM2 = m2.s.rearrangeRevisionTables_;
  m2.s.rearrangeRevisionTables_ = function () {
    const kids = m2.body._children;
    const p = kids.find((x) => x.getType() !== 'TABLE' && x.getText() === MARK);
    const head = kids.find((x) => x.getType() !== 'TABLE' && /^1\.7 /.test(x.getText()) && x.getHeading() !== 'NORMAL');
    m2.body.insertParagraph(kids.length - 1, head.copy()).setText('1.7 A heading written anew');
    m2.body.insertParagraph(kids.length - 1, p.copy());
    m2.body.removeChild(p);
    return realM2.apply(this, arguments);
  };
  const m2log = logOf(m2);
  const m2u = m2.update();
  m2.s.rearrangeRevisionTables_ = realM2;
  check('moved with a heading written anew (same agenda number): no alarm, not put back, COMPLETE', [m2u.success, !!m2u.minutesGuard, m2.body._children.filter((x) => x.getType() !== 'TABLE' && x.getText() === MARK).length, m2log.indexOf('=== COMPLETE ===') !== -1],
    [true, false, 1, true]);
  // The same words under another heading are no move: the removed paragraph is put back and the update is not COMPLETE.
  const o = live();
  o.body.insertParagraph(at, MARK);
  const realO = o.s.rearrangeRevisionTables_;
  o.s.rearrangeRevisionTables_ = function () { const p = o.body._children.find((x) => x.getType() !== 'TABLE' && x.getText() === MARK); o.body.insertParagraph(o.body._children.length - 1, p.copy()); o.body.removeChild(p); return realO.apply(this, arguments); };
  const olog = logOf(o);
  const ou = o.update();
  o.s.rearrangeRevisionTables_ = realO;
  check('the same words under another heading: no move -- removed, put back under 1.7, not COMPLETE', [ou.success, ou.minutesGuard && ou.minutesGuard.removed.map((x) => x.restored), o.body._children.filter((x) => x.getType() !== 'TABLE' && x.getText() === MARK).length, olog.indexOf('=== COMPLETE ===')],
    [true, [true], 2, -1]);

  // Not only the uploaded agenda: an ordinary Portal-agenda report, and one with a linked meeting.
  const p = report({ [PRIMARY_ID]: { tdocs: [t('S4aA260218', '1.7'), t('S4aA260219', '1.3')], agenda: 'S4aA260090' } });
  p.update();
  const pAt = p.body._children.findIndex((c) => c.getType() === 'TABLE' && /S4aA260218/.test(c.getCell(0, 1).getText())) + 1;
  p.body.insertParagraph(pAt, MARK);
  const pu = p.update();
  check('a Portal-agenda report: typed text under 1.7 kept, nothing removed', [pu.success, hasMark(p), !!pu.minutesGuard], [true, true, false]);
  const LINKED = () => ({ tdocs: [t('S4aA270001', '1.3'), t('S4aA270002', '1.7')], agenda: null });
  const l = report({ [PRIMARY_ID]: { tdocs: [t('S4aA260218', '1.7'), t('S4aA260219', '1.3')], agenda: 'S4aA260090' }, [LINKED_ID]: LINKED() }, { noBuild: true });
  l.docProps.setProperty('LINKED_MEETINGS', JSON.stringify({ v: 1, sources: [{ key: 'L1', meetingId: LINKED_ID, name: 'Synthetic AHG call (continued)', startDate: '2027-01-12', endDate: '2027-01-12',
    tdocListUrl: LIST_URL(LINKED_ID), agendaTdoc: '', anchor: { tdoc: 'S4aA270001', acceptedAt: '2027-01-12T10:00:00Z' }, ftpBase: '', revisionsUrl: '', agendaMap: {} }], sessionSources: {} }));
  l.build();
  l.update();
  const lAt = l.body._children.findIndex((c) => c.getType() === 'TABLE' && /S4aA270002/.test(c.getCell(0, 1).getText())) + 1;
  l.body.insertParagraph(lAt, MARK);
  const lu = l.update();
  check('a report with a linked meeting: typed text after the linked TDoc kept, nothing removed', [lu.success, hasMark(l), !!lu.minutesGuard, l.order().indexOf('S4aA270002') !== -1], [true, true, false, true]);
  check('the log never holds the typed text (a heading number and a length only)', [log, mlog].some((lines) => lines.some((l) => l.indexOf(MARK) !== -1)), false);
  // On in an ad-hoc report; in a main report only with MINUTES_GUARD 'on' (its update has a fixed DocumentApp budget).
  const onOff = (props) => { const x = report({ [PRIMARY_ID]: { tdocs: [t('S4aA260218', '1.7')], agenda: 'S4aA260090' } }); Object.keys(props).forEach((k) => x.docProps.setProperty(k, props[k])); return x.exec(() => x.s.minutesGuardEnabled_(null)); };
  check('the guard runs: ad-hoc yes, main no, main with MINUTES_GUARD on yes, ad-hoc with MINUTES_GUARD off no',
    [onOff({ MEETING_TYPE: 'adhoc' }), onOff({ MEETING_TYPE: 'main' }), onOff({ MEETING_TYPE: 'main', MINUTES_GUARD: 'on' }), onOff({ MEETING_TYPE: 'adhoc', MINUTES_GUARD: 'off' })], [true, false, true, false]);
  const mode = (props) => { const x = report({ [PRIMARY_ID]: { tdocs: [t('S4aA260218', '1.7')], agenda: 'S4aA260090' } }); Object.keys(props).forEach((k) => x.docProps.setProperty(k, props[k])); return x.exec(() => x.s.minutesGuardMode_(null)); };
  check('the guard mode: ad-hoc on, main off, MINUTES_GUARD trace / on / off / unknown',
    [mode({ MEETING_TYPE: 'adhoc' }), mode({ MEETING_TYPE: 'main' }), mode({ MEETING_TYPE: 'main', MINUTES_GUARD: 'trace' }), mode({ MEETING_TYPE: 'main', MINUTES_GUARD: ' ON ' }), mode({ MEETING_TYPE: 'adhoc', MINUTES_GUARD: 'off' }), mode({ MEETING_TYPE: 'adhoc', MINUTES_GUARD: 'x' })],
    ['on', 'off', 'trace', 'on', 'off', 'on']);
  // The saved document is read again only with MINUTES_GUARD 'trace' (an update otherwise reads its report once).
  const tr = live();
  tr.body.insertParagraph(at, MARK);
  const trDefault = logOf(tr);
  tr.update();
  tr.docProps.setProperty('MINUTES_GUARD', 'trace');
  const trLog = logOf(tr);
  const tru = tr.update();
  check('the saved-document check: not in a default update, only with MINUTES_GUARD trace (and then text still there: nothing said)',
    [trDefault.some((l) => /saved-document check/.test(l)), trLog.some((l) => /saved-document check/.test(l)), tru.success, !!tru.minutesGuard, hasMark(tr), trLog.indexOf('=== COMPLETE ===') !== -1],
    [false, true, true, false, true, true]);
  // After the restore (the document is then saved and closed) no stage check runs, and a second restore (the catch path)
  // keeps what the first one found.
  const z = live();
  z.body.insertParagraph(at, MARK);
  const realZ = z.s.rearrangeRevisionTables_;
  z.s.rearrangeRevisionTables_ = function () { z.body.removeChild(z.body._children.find((x) => x.getType() !== 'TABLE' && x.getText() === MARK)); return realZ.apply(this, arguments); };
  const realS = z.s.minutesGuardAfterSave_;
  let afterRestore = null;
  const zlog = logOf(z);
  z.s.minutesGuardAfterSave_ = function () {
    // Runs after the restore: the paragraph put back is taken out again (as a closed document's element would read as
    // gone); a stage check must not mark it, and a second restore must return the first result.
    const first = JSON.stringify(z.s.minutesGuardResult_());
    const put = z.body._children.find((x) => x.getType() !== 'TABLE' && x.getText() === MARK);
    z.body.removeChild(put);
    z.s.minutesGuardCheck_('status dropdowns');
    const again = z.s.minutesGuardRestore_(z.body);
    afterRestore = [zlog.some((l) => /after status dropdowns/.test(l)), JSON.stringify({ recorded: 1, removed: again }) === first, JSON.parse(first).removed.length];
    return realS.apply(this, arguments);
  };
  const zu = z.update();
  z.s.rearrangeRevisionTables_ = realZ;
  z.s.minutesGuardAfterSave_ = realS;
  check('after the restore: no stage check marks anything lost; a second restore returns the first result', [afterRestore, zu.minutesGuard && zu.minutesGuard.removed.length], [[false, true, 1], 1]);
  // Text under an unnumbered heading in the agenda: not guarded, and the log says how much.
  const u3 = live();
  const hAt = u3.body._children.findIndex((c, i) => i > h && c.getType() === 'TABLE') + 1;
  const sub = u3.body.insertParagraph(hAt, 'Conclusions');
  sub.setHeading('HEADING3');
  u3.body.insertParagraph(hAt + 1, MARK);
  const u3log = logOf(u3);
  u3.update();
  check('a sub-heading typed in an agenda item: the text under it is not guarded, and the log says so', u3log.some((l) => /^Minutes guard: 0 typed paragraph.*Not guarded: 1 paragraph\(s\) under unnumbered headings/.test(l)), true);
  check('the guard: blanks are no typed text',[r.exec(() => r.s.minutesGuardIsText_('  ​')), r.exec(() => r.s.minutesGuardIsText_('x'))], [false, true]);
}

console.log(failures ? '\n' + failures + ' check(s) FAILED' : '\nall checks passed');
process.exit(failures ? 1 : 0);
