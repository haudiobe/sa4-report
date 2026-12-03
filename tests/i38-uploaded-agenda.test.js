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
const { codeWithoutIssue38, creatorWithoutIssue38, I38_SECTION_START, I38_SECTION_FUNCTIONS, I38_CHANGED_FUNCTIONS, I38_CREATOR_CHANGED_FUNCTIONS } = require('./helpers/before-structure-fix.js');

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
  /** Preview, then apply with the preview's token. acks: true for every acknowledgement unless given. */
  r.apply = (selection, extra) => {
    const e = extra || {};
    const request = Object.assign({ base64: e.base64 || WORKBOOK, fileName: 'Synthetic post meeting agenda.xlsx', selection: selection }, e.request || {});
    if (e.useStored) { delete request.base64; request.useStored = true; }
    const pv = r.preview(request);
    if (!pv.ok) return { ok: false, error: 'preview: ' + pv.error, preview: pv };
    const acks = Object.assign({ outside: true, diff: true, override: true, background: true }, e.acks || {});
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
  check('... and the same document properties (no new key; clock values aside)', propsNoClock(now) === propsNoClock(before), true);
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
  check('one child item: the closing headings the build adds take 5.5.9, which the workbook gives to another item -- named', [child.headingWarnings.length,
    /Two headings get the number 5\.5\.9/.test(child.headingWarnings.join('|')), /in the workbook 5\.5\.9 is "6G key issue 9" \(not selected\)/.test(child.headingWarnings.join('|'))], [3, true, true]);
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
  check('the identity check is unchanged code (the uploaded agenda is not used by it)', /else assertTdocListIdentity_\(data, cfg, context, use\);/.test(CODE) && !/uploadedAgenda/i.test(CODE.slice(CODE.indexOf('function assertTdocListIdentity_('), CODE.indexOf('\n}\n', CODE.indexOf('function assertTdocListIdentity_(')))), true);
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
  check('the stored agenda again (no new upload): the mark first', [r.exec(() => r.s.useUploadedAgendaSource(true)).ok, r.marks(), r.docProps.getProperty('AGENDA_SOURCE')], [true, ['SA4_UPLOADED_AGENDA'], 'uploaded']);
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
  check('the paragraph of the mark deleted: Report Status Summary says so', /mark that stops CENTRAL background updates is missing/.test(m.exec(() => m.s.uploadedAgendaStatusLines_(null)).join('')), true);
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
  const rec = { v: 1, file: { name: 'n.xlsx', sha256: 'a'.repeat(64), sheet: 'Feuil1' }, items: items, selection: items.map((x) => x[0]), appliedAt: 'now' };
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

// ---------------------------------------------------------------- M
console.log('M. What changed');
{
  const start = CODE.indexOf(I38_SECTION_START);
  const section = CODE.slice(start, CODE.indexOf('// END OF ISSUE 38', start));
  const declared = [...section.matchAll(/^function ([A-Za-z0-9_$]+)\(/gm)].map((x) => x[1]);
  check('the section: these functions, nothing else', declared, I38_SECTION_FUNCTIONS);
  check('the section has no year, TDoc prefix or meeting ID in its code (nothing inferred from them)', section.split('\n').filter((l) => !/^\s*(\/\/|\*)/.test(l)).filter((l) => /\b20(2|3)\d\b|S4a[A-Z]2\d|\b8\d{4}\b/.test(l)), []);
  check('the hooks are in these released functions only', I38_CHANGED_FUNCTIONS, ['getMeetingContext_', 'downloadAndGroupTdocs_', 'buildSkeletonWithTdocTables', 'continuousUpdateCore_', 'continuousUpdateForDocument_', 'enableAutomaticUpdatesForAddon', 'analyzeReportStatus', 'getBuildReadiness_', 'assertMeetingReadyToBuild_', 'configureMeetingSettings']);
  check('ReportCreator.js: the menu item, the outcome text, the creation hint', [I38_CREATOR_CHANGED_FUNCTIONS, (CREATOR.match(/'openUploadedAgenda'/g) || []).length], [['buildTemplateReportMenu_', 'describeUpdateReportNowFailure_', 'describeNewReportProposal_'], 1]);
  check('the section stands before the ISSUE 36 section (which stays last)', start < CODE.indexOf('// ISSUE 36:'), true);
  check('the page escapes every workbook text it shows (no raw item, title, file or sheet name)', (() => {
    const html = CODE.slice(CODE.indexOf('function uploadedAgendaHtml_('));
    return !/\+(?:it|g|x|o|p\.file|d\.stored\.file|s)\.(?:title|number|name|text|item|list|workbook)\+/.test(html.slice(0, html.indexOf('\n}\n')));
  })(), true);
}

console.log(failures ? '\n' + failures + ' check(s) FAILED' : '\nall checks passed');
process.exit(failures ? 1 : 0);
