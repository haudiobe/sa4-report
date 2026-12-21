/**
 * The Disposition Summary and Close Report (after T-2026.10.15) --
 * docs/DISPOSITION_SUMMARY.md.
 *
 * A report gets, when the user asks for it, a section at its end that lists
 * every TDoc of the report in one of three tables by its Status: agreed and
 * endorsed, otherwise disposed, not yet disposed. Close Report writes that
 * summary and says whether the report is ready to close: no TDoc that is not
 * yet disposed, and no TDoc the report has as revised whose revision 3GU (the
 * TDoc list) does not have.
 *
 * These tests run the REAL build, the REAL update, the REAL status dropdowns
 * (fake Docs API) and the REAL TDoc-list download (fake sheet) of
 * tests/helpers/template-report.js, on a document that keeps a paragraph
 * between two tables and its last paragraph, as Google Docs does.
 *
 *   A.  the classification of every status, and of a status it does not know
 *   B.  the summary: every TDoc once, counts, order, links, title, source, status
 *   C.  repeated: idempotent, one summary, no empty paragraphs gained,
 *       the rest of the report unchanged, and text typed into it never removed
 *   D.  Close Report: what blocks it, what it lists, what it changes (only the summary)
 *   E.  revised in the report, not in 3GU
 *   F.  where the summary stands, and that the agenda, the close and the
 *       Attendance section stay before it (ad-hoc and main meeting, with and
 *       without close and Attendance, text typed by hand at the end)
 *   G.  the MBS report (tests/fixtures/mbs-report-structure-damaged.json) --
 *       the three tables as Close Report leaves them
 *   H.  backward safety: a report without a summary is never given one;
 *       Build Report from Scratch
 *   I.  what changed in Code.js and ReportCreator.js, and nothing else
 *   J.  a summary an earlier candidate wrote (00a50c5, 4276161) is rewritten in the current form
 *   K.  Close Report shows its result at once and in full, in a dialog the execution does not wait on
 *   L.  partially agreed; every revision 3GU names in "Revised to" (the real 6G shapes)
 *
 * Run: node tests/disposition-summary-close-report.test.js
 */

const fs = require('fs');
const path = require('path');
const { execFileSync } = require('child_process');
const { loadCode, CODE_JS_PATH } = require('./helpers/load-code.js');
const { makeFakeDocumentBody } = require('./helpers/fake-document.js');
const { templateReport, withUnverifiedTdocList, zip } = require('./helpers/template-report.js');
const { codeWithoutListIdentity, codeWithoutDispositionSummary, creatorWithoutDispositionSummary, creatorWithoutMeetingTimeZones, DISPOSITION_SECTION_START, DISPOSITION_SECTION_END, DISPOSITION_SECTION_FUNCTIONS, DISPOSITION_CHANGED_FUNCTIONS,
  DISPOSITION_CREATOR_CHANGED_FUNCTIONS } = require('./helpers/before-structure-fix.js');

let failures = 0;
function check(name, actual, expected) {
  const a = JSON.stringify(actual);
  const e = JSON.stringify(expected);
  if (a === e) {
    console.log(`  ok   ${name}`);
  } else {
    failures++;
    console.log(`  FAIL ${name}\n         expected ${e}\n         actual   ${a}`);
  }
}

const ROOT = path.join(__dirname, '..');
const SUMMARY = 'Disposition Summary';
const ATTENDANCE = 'Attendance';
const TITLES = ['Agreed, Endorsed and Approved Documents', 'Other Disposed Documents', 'Documents Not Yet Disposed'];
// The fourteen options of the "Document Status" dropdown of the master template, in its order
// (docs/STATUS_DROPDOWN_RELEASE_CANDIDATE.md, the template seeding).
const OPTIONS = ['available', 'noted', 'agreed', 'revised', 'parked', 'merged', 'approved', 'reserved', 'endorsed', 'withdrawn', 'other', 'replied', 'Plenary', 'postponed'];

const id = (n) => 'S4aA2691' + String(n).padStart(2, '0');
const t = (n, agenda, status, extra) => Object.assign({ id: id(n), agenda: agenda, status: status || 'available', uploaded: true }, extra || {});
const isHeading = (c) => c.getType() === 'PARAGRAPH' && c.getHeading() !== 'NORMAL';
// Issue #28 A: the class lines of the summary are Heading 2; the summary ends at a heading that is not one.
const endsSummary = (c) => isHeading(c) && !/ \(\d+\)$/.test(c.getText());
const isEmpty = (c) => c.getType() === 'PARAGRAPH' && c.getHeading() === 'NORMAL' && c.getText() === '';
const isTdocTable = (c) => c.getType() === 'TABLE' && c.getNumRows() > 0 && c.getRow(0).getNumCells() === 2 && c.getRow(0).getCell(0).getText() === 'TDoc';
const isSummaryTable = (c) => c.getType() === 'TABLE' && c.getNumRows() > 0 && c.getRow(0).getNumCells() === 4 && c.getRow(0).getCell(1).getText() === 'Title' && c.getRow(0).getCell(3).getText() === 'Status';
const cellLink = (cell) => cell.editAsText().getLinkUrl(0) || '';
/** The whole document, element by element: what a reader sees, and the links. */
const snapshot = (body) => JSON.stringify(body._children.map((c) => (c.getType() === 'TABLE'
  ? ['T', Array.from({ length: c.getNumRows() }, (x, r) => Array.from({ length: c.getRow(r).getNumCells() }, (y, k) => [c.getRow(r).getCell(k).getText(), c.getRow(r).getCell(k)._dropdown ? c.getRow(r).getCell(k)._dropdown.optionId : null, cellLink(c.getRow(r).getCell(k))]))]
  : ['P', c.getHeading(), c.getText(), !!c._bold])));
/**
 * The document without what the summary owns (its heading to the end of what it wrote): everything a summary must leave
 * as it is, prose typed below it included. The option selected in a dropdown is left out -- the tests pick decisions;
 * what a status shows is checked by shownAll(). So are the empty paragraphs that end the document (Google Docs keeps one
 * after a table that ends it).
 */
const outsideSummary = (r) => {
  const s = r.s.findDispositionSummarySection_(r.body);
  let all = JSON.parse(snapshot(r.body)).map((e) => (e[0] === 'T' ? ['T', e[1].map((row) => row.map((cell) => [cell[0], cell[2]]))] : e));
  if (s) all = all.slice(0, s.start).concat(all.slice(s.contentEnd));
  while (all.length && all[all.length - 1][0] === 'P' && all[all.length - 1][1] === 'NORMAL' && all[all.length - 1][2] === '') all.pop();
  return JSON.stringify(all);
};
/** Headings and TDoc numbers, in order; a summary table as '[summary n]'. */
const outline = (body) => body._children.map((c) => (isTdocTable(c) ? c.getRow(0).getCell(1).getText() : isSummaryTable(c) ? '[summary ' + (c.getNumRows() - 1) + ']' : endsSummary(c) ? '# ' + c.getText() : null)).filter(Boolean);
/** The summary as it reads: [title line, [[tdoc, title, source, status, link]] | 'None.'] per class. */
function summaryOf(body) {
  const at = body._children.findIndex((c) => isHeading(c) && c.getText() === SUMMARY);
  if (at === -1) return null;
  const out = [];
  for (let i = at + 1; i < body._children.length && !endsSummary(body._children[i]); i++) {
    const c = body._children[i];
    if (c.getType() === 'PARAGRAPH' && /\(\d+\)$/.test(c.getText())) out.push([c.getText()]);
    else if (c.getType() === 'PARAGRAPH' && c.getText() === 'None.') out[out.length - 1].push('None.');
    else if (isSummaryTable(c)) out[out.length - 1].push(Array.from({ length: c.getNumRows() - 1 }, (x, r) => [0, 1, 2, 3].map((k) => c.getRow(r + 1).getCell(k).getText()).concat([cellLink(c.getRow(r + 1).getCell(0))])));
  }
  return out;
}
const summaryHeadings = (body) => body._children.filter((c) => isHeading(c) && c.getText() === SUMMARY).length;
const empties = (body) => body._children.filter(isEmpty).length;
/** Everything after the summary heading that is not the summary: agenda headings, TDoc tables, the Attendance heading. */
const afterSummary = (body) => {
  const at = body._children.findIndex((c) => isHeading(c) && c.getText() === SUMMARY);
  return at === -1 ? ['(no summary)'] : body._children.slice(at + 1).map((c) => (isTdocTable(c) ? c.getRow(0).getCell(1).getText() : endsSummary(c) ? '# ' + c.getText() : null)).filter(Boolean);
};

/**
 * Close Report shows its result in a modal HTML dialog, not an alert (an alert keeps the execution waiting until it is
 * dismissed: the 6G smoke copy ran out of execution time with one open). The dialog is recorded as an entry of
 * r.ui.alerts -- [title, the result as text (logged by closeReport() just before), 'dialog', its HTML] -- and in
 * r.ui.dialogs; r.ui.blocking counts the alerts Close Report would wait on.
 */
function withDialogs(r) {
  r.s.HtmlService = { createHtmlOutput: (html) => { const o = { setWidth: () => o, setHeight: () => o, getContent: () => html }; return o; } };
  r.ui.dialogs = [];
  r.ui.showModalDialog = (output, title) => { r.ui.dialogs.push([title, output.getContent()]); r.ui.alerts.push([title, r.logs[r.logs.length - 1], 'dialog', output.getContent()]); };
  return withUnverifiedTdocList(r); // T-2026.10.40: the fake serves no Portal page (see the helper)
}

/** A built template report with status dropdowns; `decisions` { n: option } are picked in the dropdowns by hand. */
function built(tdocs, decisions, options) {
  const r = withDialogs(templateReport(Object.assign({ tdocs: tdocs, tableSeparators: true, endParagraph: true }, options || {})));
  const b = r.build();
  if (!b.ok) throw new Error('build failed: ' + b.error);
  // The build writes the TDocs of the agenda it was built from; the first update adds those of the closing item.
  const u = r.update();
  if (!u.success) throw new Error('update failed: ' + u.error);
  decide(r, decisions || {});
  return r;
}
function decide(r, decisions) {
  r.user(() => Object.keys(decisions).forEach((n) => r.api.pick(id(n), decisions[n])));
}
const updateSummary = (r) => r.exec(() => r.s.updateDispositionSummary());
const closeReport = (r) => r.exec(() => r.s.closeReport());
const lastAlert = (r) => r.ui.alerts[r.ui.alerts.length - 1];
const shownAll = (r) => r.order().map((n) => n + '=' + r.shown(n));

// ====================================================================== A
console.log('A. the classification of the statuses');
{
  const { sandbox: s } = loadCode();
  const cls = (status) => s.classifyTdocDisposition_(status).disposition;
  check('agreed, endorsed and approved: AGREED_ENDORSED_APPROVED, as three statuses', ['agreed', 'endorsed', 'approved'].map(cls), Array(3).fill('AGREED_ENDORSED_APPROVED'));
  check('approved is in the first class, and not other disposed', [cls('approved'), cls('Approved'), cls('approved') === 'DISPOSED_OTHER'], ['AGREED_ENDORSED_APPROVED', 'AGREED_ENDORSED_APPROVED', false]);
  check('noted, revised, merged, withdrawn, replied: DISPOSED_OTHER',
    ['noted', 'revised', 'merged', 'withdrawn', 'replied'].map(cls), Array(5).fill('DISPOSED_OTHER'));
  check('every option is in exactly one class: 3 + 5 + 6 = 14', ['AGREED_ENDORSED_APPROVED', 'DISPOSED_OTHER', 'UNRESOLVED'].map((k) => OPTIONS.filter((o) => cls(o) === k).length), [3, 5, 6]);
  check('available, reserved, parked, postponed, Plenary, other: UNRESOLVED', ['available', 'reserved', 'parked', 'postponed', 'Plenary', 'other'].map(cls), Array(6).fill('UNRESOLVED'));
  check('postponed: no final decision at this meeting -- not yet disposed, a known status', s.classifyTdocDisposition_('Postponed'), { label: 'postponed', known: true, disposition: 'UNRESOLVED' });
  check('every one of the fourteen options of the template is classified', OPTIONS.filter((o) => !s.classifyTdocDisposition_(o).known), []);
  const constant = fs.readFileSync(CODE_JS_PATH, 'utf8').replace(/\r/g, '').match(/const DISPOSITION_OF_STATUS_ = \{([\s\S]*?)\};/)[1];
  check('DISPOSITION_OF_STATUS_ names exactly the options of the template, by their label, and "partially agreed"',
    (constant.match(/'([a-z ]+)':/g) || []).map((m) => m.slice(1, -2)).sort(), OPTIONS.map((o) => o.toLowerCase()).concat(['partially agreed']).sort());
  check('partially agreed: a known final status in the first class, with its own label (not "agreed"); case and whitespace as for every status',
    ['partially agreed', 'Partially Agreed', '  PARTIALLY   agreed '].map((x) => s.classifyTdocDisposition_(x)), Array(3).fill({ label: 'partially agreed', known: true, disposition: 'AGREED_ENDORSED_APPROVED' }));
  const helper = fs.readFileSync(path.join(__dirname, 'helpers', 'template-report.js'), 'utf8');
  check('the options are those of the template definition the test report is built with', JSON.parse(helper.match(/const STATUS_NAMES = (\[[^\]]*\]);/)[1].replace(/'/g, '"')), OPTIONS);
  check('case, outer and inner whitespace do not matter; the Portal wording "Replied to" is replied',
    ['  AGREED ', 'Endorsed', 'Replied to', 'replied  to', 'PLENARY'].map((x) => s.classifyTdocDisposition_(x)),
    [{ label: 'agreed', known: true, disposition: 'AGREED_ENDORSED_APPROVED' }, { label: 'endorsed', known: true, disposition: 'AGREED_ENDORSED_APPROVED' }, { label: 'replied', known: true, disposition: 'DISPOSED_OTHER' },
      { label: 'replied', known: true, disposition: 'DISPOSED_OTHER' }, { label: 'plenary', known: true, disposition: 'UNRESOLVED' }]);
  check('a status it does not know is UNRESOLVED and not known: fail safe, never disposed',
    ['agreed, see minutes', 'not pursued', 'rejected', 'technically endorsed', '', null, undefined].map((x) => [cls(x), s.classifyTdocDisposition_(x).known]), Array(7).fill(['UNRESOLVED', false]));
  check('the three classes in the order of the summary', JSON.parse(JSON.stringify(s.buildDispositionSummaryModel_([]))).map((c) => [c.key, c.title]),
    [['AGREED_ENDORSED_APPROVED', TITLES[0]], ['DISPOSED_OTHER', TITLES[1]], ['UNRESOLVED', TITLES[2]]]);
}

// ====================================================================== B
console.log('B. the summary: every TDoc once, counts, order, links, title, source, status');
{
  // 4.3: 01 agreed, 02 revised -> 03 (agreed), 04 parked; 4.4: 05 endorsed, 06 noted (not uploaded: no link), 07 available;
  // 4.5: 08 withdrawn, 09 reserved, 10 merged; 5: 11 approved.
  const tdocs = [t(1, '4.3'), t(2, '4.3', 'revised', { revisedTo: id(3) }), t(3, '4.3'), t(4, '4.3'), t(5, '4.4'), t(6, '4.4', 'available', { uploaded: false }), t(7, '4.4'),
    t(8, '4.5'), t(9, '4.5', 'reserved', { uploaded: false }), t(10, '4.5'), t(11, '5')];
  const r = built(tdocs, { 1: 'agreed', 3: 'agreed', 4: 'parked', 5: 'endorsed', 6: 'noted', 8: 'withdrawn', 10: 'merged', 11: 'approved' });
  const order = r.order();
  check('the report: eleven TDoc tables, 03 below 02', order, [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11].map(id));
  const statusSummary = () => { r.exec(() => r.s.analyzeReportStatus()); const text = lastAlert(r)[1]; r.ui.alerts.pop(); return text; };
  const statusSummaryBefore = statusSummary();
  updateSummary(r);
  check('Report Status Summary says what it said before: the summary tables are not counted as TDocs', statusSummary(), statusSummaryBefore);
  const sum = summaryOf(r.body);
  const row = (n, status, link) => [id(n), 'Synthetic title of ' + id(n), 'ExampleCorp', status, link === false ? '' : zip(id(n))];
  check('three tables with counts; the TDocs in the order of the report; title, source, status as in their tables; the TDoc linked as in its table', sum, [
    [TITLES[0] + ' (4)', [row(1, 'agreed'), row(3, 'agreed'), row(5, 'endorsed'), row(11, 'approved')]],
    [TITLES[1] + ' (4)', [row(2, 'revised'), row(6, 'noted', false), row(8, 'withdrawn'), row(10, 'merged')]],
    [TITLES[2] + ' (3)', [row(4, 'parked'), row(7, 'available'), row(9, 'reserved', false)]]]);
  const listed = sum.reduce((all, c) => all.concat(c[1].map((x) => x[0])), []);
  check('every TDoc of the report exactly once', [listed.slice().sort(), listed.length], [order.slice().sort(), order.length]);
  check('Agreed, Endorsed and Approved keep their own status', sum[0][1].map((x) => x[3]), ['agreed', 'agreed', 'endorsed', 'approved']);
  check('the approved TDoc is in the first table and in no other', sum.map((c) => c[1].some((x) => x[0] === id(11))), [true, false, false]);
  check('the three tables are mutually exclusive: no TDoc in two of them', listed.filter((n, i) => listed.indexOf(n) !== i), []);
  check('the dialog says what was done and the counts', lastAlert(r).slice(0, 2), [SUMMARY, 'Disposition Summary written at the end of the report.\n\n11 TDocs: 4 agreed/endorsed/approved, 4 other disposed, 3 not yet disposed.']);
  const at = r.body._children.findIndex((c) => isHeading(c) && c.getText() === SUMMARY);
  const heading = r.body._children[at];
  const lines = r.body._children.slice(at + 1).filter((c) => c.getType() === 'PARAGRAPH' && c.getText());
  // Issue #28 A: by default the class lines stay bold Normal text (Heading 2 is the opt-in DISPOSITION_CLASS_HEADINGS=heading2).
  check('the heading is a level-one heading; the class lines are bold Normal text, the note is not bold', [heading.getHeading(), lines.map((p) => [p.getText().slice(0, 18), p.getHeading(), !!p._bold])],
    ['H1', [['Written from the S', 'NORMAL', false], [TITLES[0].slice(0, 18), 'NORMAL', true], [TITLES[1].slice(0, 18), 'NORMAL', true], [TITLES[2].slice(0, 18), 'NORMAL', true]]]);
  const table = r.body._children.filter(isSummaryTable)[0];
  check('a summary table: header row bold and shaded, the rows not bold (although the line before it is bold)',
    [[0, 1, 2, 3].map((k) => table.getRow(0).getCell(k)._bold), [0, 1, 2, 3].map((k) => table.getRow(1).getCell(k)._bold), table.getRow(0).getCell(0)._background], [[true, true, true, true], [false, false, false, false], '#D9EAF7']);
  check('a summary table is not a TDoc table to the readers of TDoc tables (its TDoc cell is "Title")', r.exec(() => r.s.detectTdocTablesInDocument_(r.body).map((f) => f.tdoc)), order);

  // A class without TDocs: "None.".
  const r2 = built([t(1, '4.3'), t(2, '4.3')], { 1: 'agreed', 2: 'noted' });
  updateSummary(r2);
  check('a class without TDocs says "None."', summaryOf(r2.body).map((c) => [c[0], c[1] === 'None.' ? 'None.' : c[1].length]), [[TITLES[0] + ' (1)', 1], [TITLES[1] + ' (1)', 1], [TITLES[2] + ' (0)', 'None.']]);

  // Statuses as text (a report without status dropdowns), a status the classification does not know, and two tables of one TDoc.
  const r3 = withDialogs(templateReport({ tdocs: [t(1, '4.3'), t(2, '4.3'), t(3, '4.4')], tableSeparators: true, release: false, docs: false }));
  r3.build();
  const setStatus = (n, text, which) => r3.user(() => { const table = r3.tdocTables().filter((x) => x.getRow(0).getCell(1).getText() === id(n))[which || 0]; for (let i = 0; i < table.getNumRows(); i++) if (table.getRow(i).getCell(0).getText() === 'Status') table.getRow(i).getCell(1).setText(text); });
  setStatus(1, 'Agreed');
  setStatus(2, 'agreed, see minutes');
  setStatus(3, 'noted');
  r3.user(() => { const copy = r3.table(id(3)).copy(); r3.body.insertTable(r3.body.getChildIndex(r3.table(id(3))) + 1, copy); });
  setStatus(3, 'endorsed', 1);
  updateSummary(r3);
  check('text statuses: as written; an unknown status is not yet disposed and says so; a TDoc with two tables of different statuses is listed once, not yet disposed',
    summaryOf(r3.body).map((c) => [c[0], c[1] === 'None.' ? 'None.' : c[1].map((x) => x[0] + ' ' + x[3])]),
    [[TITLES[0] + ' (1)', [id(1) + ' Agreed']], [TITLES[1] + ' (0)', 'None.'], [TITLES[2] + ' (2)', [id(2) + ' agreed, see minutes (not a known status)', id(3) + ' conflicting: noted / endorsed']]]);
}

// ====================================================================== C
console.log('C. repeated: idempotent, one summary, no empty paragraphs gained, the rest unchanged, text typed into it never removed');
{
  const tdocs = [t(1, '4.3'), t(2, '4.3'), t(3, '4.4'), t(4, '4.5'), t(5, '5')];
  const r = built(tdocs, { 1: 'agreed', 2: 'noted', 3: 'parked', 5: 'endorsed' });
  r.user(() => {
    // Minutes and a disposition typed by hand, and a sentence under the close.
    const table = r.table(id(1));
    for (let i = 0; i < table.getNumRows(); i++) if (table.getRow(i).getCell(0).getText() === 'Minutes') table.getRow(i).getCell(1).setText('Presented by ExampleCorp. Agreed after discussion.');
    const close = r.body._children.findIndex((c) => isHeading(c) && /Close of the meeting/.test(c.getText()));
    r.body.insertParagraph(close + 1, 'The session was closed at 17:00.');
  });
  const before = outsideSummary(r);
  const statusesBefore = shownAll(r);
  updateSummary(r);
  const first = snapshot(r.body);
  const firstCount = r.body._children.length;
  const firstEmpties = empties(r.body);
  check('the first run writes it; the rest of the report is as it was', [lastAlert(r)[1].split('\n')[0], outsideSummary(r) === before], ['Disposition Summary written at the end of the report.', true]);
  for (let i = 0; i < 5; i++) updateSummary(r);
  check('five more runs: "already up to date", the document identical, element for element', [lastAlert(r)[1].split('\n')[0], snapshot(r.body) === first], ['Disposition Summary was already up to date.', true]);
  for (let i = 0; i < 5; i++) check('update ' + (i + 1) + ' completes and leaves the summary unchanged', r.update(), { success: true, error: null, dispositionSummary: 'unchanged' });
  check('after five updates: the document identical, one summary, no element and no empty paragraph more', [snapshot(r.body) === first, summaryHeadings(r.body), r.body._children.length - firstCount, empties(r.body) - firstEmpties],
    [true, 1, 0, 0]);

  // A decision changes: the summary follows, and goes on following; nothing grows.
  decide(r, { 3: 'agreed' });
  check('an update after a decision rewrites the summary', r.update(), { success: true, error: null, dispositionSummary: 'replaced' });
  check('03 moved to the agreed table', summaryOf(r.body).map((c) => c[0]), [TITLES[0] + ' (3)', TITLES[1] + ' (1)', TITLES[2] + ' (1)']);
  for (let k = 0; k < 6; k++) { decide(r, { 4: k % 2 ? 'available' : 'noted' }); r.update(); updateSummary(r); }
  check('six more changes back and forth: one summary, no element and no empty paragraph more, the rest of the report as it was',
    [summaryHeadings(r.body), r.body._children.length - firstCount, empties(r.body) - firstEmpties, outsideSummary(r) === before], [1, 0, 0, true]);
  check('no status was changed by any of it (only the picks of the test)', shownAll(r), statusesBefore.map((x) => x.replace(id(3) + '=dropdown:parked', id(3) + '=dropdown:agreed').replace(id(4) + '=dropdown:available', id(4) + '=dropdown:available')));

  // Text typed INTO the summary (between its note and its first table) is never removed: nothing is written, and the user is told.
  r.user(() => { const at = r.body._children.findIndex((c) => isHeading(c) && c.getText() === SUMMARY); r.body.insertParagraph(at + 2, 'Note of the chair: 4.5 to be continued.'); });
  decide(r, { 4: 'agreed' });
  const typed = snapshot(r.body);
  updateSummary(r);
  check('typed text in the section: Update Disposition Summary writes nothing and says why',
    [snapshot(r.body) === typed, /not updated: text was typed into it \("Note of the chair: 4.5 to be continued."\), above a part of the summary/.test(lastAlert(r)[1])], [true, true]);
  check('... and so does an update, which completes', [r.update(), snapshot(r.body) === typed, r.logs.filter((l) => /^Disposition Summary: not updated/.test(l)).length > 0],
    [{ success: true, error: null, dispositionSummary: 'refused' }, true, true]);
  r.user(() => { const p = r.body._children.filter((c) => c.getType() === 'PARAGRAPH' && c.getText() === 'Note of the chair: 4.5 to be continued.')[0]; p.removeFromParent(); });
  updateSummary(r);
  check('once the text is moved out, it is written again', [lastAlert(r)[1].split('\n')[0], summaryOf(r.body)[0][0]], ['Disposition Summary updated.', TITLES[0] + ' (4)']);

  // A status that cannot be read: nothing is written.
  const r2 = built([t(1, '4.3'), t(2, '4.3')], { 1: 'agreed', 2: 'noted' });
  updateSummary(r2);
  decide(r2, { 2: 'agreed' });
  const kept = snapshot(r2.body);
  r2.api.fail.get = () => 'Service unavailable';
  updateSummary(r2);
  check('a dropdown status that cannot be read: nothing written, the user is told which', [snapshot(r2.body) === kept, lastAlert(r2)[1]],
    [true, 'The Disposition Summary was not written: the Status of ' + id(1) + ', ' + id(2) + ' could not be read. Try again in a minute.']);
}

// ====================================================================== D
console.log('D. Close Report: what blocks it, what it lists, and that it changes nothing but the summary');
{
  const clean = built([t(1, '4.3'), t(2, '4.3', 'revised', { revisedTo: id(3) }), t(3, '4.3'), t(4, '4.4'), t(5, '5')], { 1: 'agreed', 3: 'endorsed', 4: 'withdrawn', 5: 'noted' });
  const statuses = shownAll(clean);
  const tdocList = JSON.stringify(clean.tdocs);
  const writesBefore = clean.api.count('batchUpdate');
  const result = closeReport(clean);
  check('a clean report: ready to close', [result.ready, lastAlert(clean)[0]], [true, 'Report ready to close']);
  check('the dialog: counts and the summary', lastAlert(clean)[1],
    'Report ready to close.\n\n5 TDocs checked.\n2 agreed/endorsed/approved.\n3 other disposed.\n0 not yet disposed.\nRevision not reserved in 3GU: 0.\nRevision reserved but not uploaded in 3GU: 0.\n' +
    'Revision state could not be verified in 3GU: 0.\n\nDisposition Summary written at the end of the report.\nExternal verification (TDoc list of this meeting, 3GU): completed.');
  check('it wrote the summary, and changed no status, nothing in 3GU and nothing through the Docs API', [summaryHeadings(clean.body), shownAll(clean), JSON.stringify(clean.tdocs) === tdocList, clean.api.count('batchUpdate') - writesBefore],
    [1, statuses, true, 0]);
  check('it stored nothing', Object.keys(clean.docProps._store).filter((k) => /CLOSE|DISPOSITION|CLOSED/i.test(k)), []);
  closeReport(clean);
  check('run again: ready, the summary already up to date', [lastAlert(clean)[0], lastAlert(clean)[1].split('\n').slice(-2)[0], summaryHeadings(clean.body)], ['Report ready to close', 'Disposition Summary was already up to date.', 1]);

  const approvedOnly = built([t(1, '4.3'), t(2, '4.3')], { 1: 'approved', 2: 'agreed' });
  const ares = closeReport(approvedOnly);
  check('approved does not block: ready, counted with agreed/endorsed', [ares.ready, lastAlert(approvedOnly)[1].split('\n').slice(2, 6)],
    [true, ['2 TDocs checked.', '2 agreed/endorsed/approved.', '0 other disposed.', '0 not yet disposed.']]);

  ['available', 'reserved', 'parked', 'postponed'].forEach((status) => {
    const r = built([t(1, '4.3'), t(2, '4.3')], { 1: 'agreed', 2: status });
    const res = closeReport(r);
    check(status + ' blocks; the TDoc is listed with title, source and status', [res.ready, lastAlert(r)[0], lastAlert(r)[1].split('\n').filter((l) => /^• /.test(l))],
      [false, 'Report NOT ready to close', ['• ' + id(2) + ' | Synthetic title of ' + id(2) + ' | ExampleCorp | ' + status]]);
    check(status + ': the summary is written all the same, and the status is not changed', [summaryOf(r.body)[2][0], r.shown(id(2))], [TITLES[2] + ' (1)', 'dropdown:' + status]);
  });

  const several = built([t(1, '4.3'), t(2, '4.3'), t(3, '4.4'), t(4, '4.4'), t(5, '4.5')], { 1: 'available', 2: 'Plenary', 3: 'agreed', 4: 'other', 5: 'reserved' });
  const res = closeReport(several);
  const text = lastAlert(several)[1];
  // T-2026.10.33: the Status "Plenary" is the TDoc's routing to the plenary -- information, not a blocking issue; the others block.
  check('several not yet disposed: every blocking one is listed, in the order of the report; the one with Status "Plenary" under Information', [res.ready, res.unresolved.map((e) => e.tdoc), text.split('\n').filter((l) => /^• /.test(l)).map((l) => l.split(' | ')[0].slice(2)),
    res.plenaryRouted.map((p) => [p.tdoc, p.routing, p.undisposed])],
    [false, [id(1), id(4), id(5)], [id(1), id(4), id(5), id(2)], [[id(2), 'Status "Plenary"', false]]]);
  check('the dialog says NOT READY TO CLOSE, the counts, and what to do', [text.split('\n')[0], text.split('\n').slice(2, 9), /NOT YET DISPOSED \(3\) -- TDoc \| Title \| Source \| Current Status:/.test(text),
    text.split('\n').slice(-1)[0]],
    ['Report NOT READY TO CLOSE.', ['5 TDocs checked.', '1 agreed/endorsed/approved.', '0 other disposed.',
      '4 not yet disposed in the Disposition Summary: 3 blocking, 1 handed to the plenary (1 with Status "Plenary"): information, not blocking.', 'Revision not reserved in 3GU: 0.', 'Revision reserved but not uploaded in 3GU: 0.',
      'Revision state could not be verified in 3GU: 0.'], true,
      'Nothing was changed but the Disposition Summary. Correct the TDocs above and run Close Report again.']);

  const unknown = withDialogs(templateReport({ tdocs: [t(1, '4.3'), t(2, '4.3')], tableSeparators: true, release: false, docs: false }));
  unknown.build();
  unknown.user(() => ['Agreed', 'Agreed with changes'].forEach((status, k) => { const table = unknown.table(id(k + 1)); for (let i = 0; i < table.getNumRows(); i++) if (table.getRow(i).getCell(0).getText() === 'Status') table.getRow(i).getCell(1).setText(status); }));
  const u = closeReport(unknown);
  check('a status the classification does not know blocks, and is named as such', [u.ready, lastAlert(unknown)[1].split('\n').filter((l) => /^• /.test(l))],
    [false, ['• ' + id(2) + ' | Synthetic title of ' + id(2) + ' | ExampleCorp | Agreed with changes (not a known status)']]);

  // Many: the dialog shows forty and points to the summary, which has all.
  const many = built(Array.from({ length: 45 }, (x, i) => t(i + 1, '4.3')), {});
  const m = closeReport(many);
  const ml = lastAlert(many)[1].split('\n');
  check('45 not yet disposed: the dialog lists forty and points to the summary; the summary lists all',
    [m.unresolved.length, ml.filter((l) => /^• /.test(l)).length, ml.filter((l) => /^… and 5 more: see "Documents Not Yet Disposed" in the Disposition Summary\.$/.test(l)).length, summaryOf(many.body)[2][1].length], [45, 40, 1, 45]);

  // Close Report always reads the TDoc list of the meeting: the external check, required for ready. After T-2026.10.17 the
  // summary and the TDocs it checks come from the report (its registration table); a list that cannot be read does not stop
  // the summary, it makes the report not ready.
  const listFetches = (r, from) => r.fetches.slice(from).filter((f) => /GenerateDocumentList/.test(f)).length;
  const norevision = built([t(1, '4.3')], { 1: 'agreed' });
  const nf = norevision.fetches.length;
  check('no TDoc revised in the report: the TDoc list is read all the same (once), and the report is ready', [closeReport(norevision).ready, listFetches(norevision, nf)], [true, 1]);
  // What cannot be checked blocks: the TDoc list cannot be read.
  const broken = built([t(1, '4.3', 'revised', { revisedTo: id(2) }), t(2, '4.3')], { 2: 'agreed' });
  broken.s.SpreadsheetApp = { open: () => { throw new Error('Spreadsheet conversion failed'); } };
  const bres = closeReport(broken);
  check('the TDoc list cannot be read: the summary written from the report, NOT ready, the revised TDoc not verified, the reason given',
    [bres.ready, bres.externalVerified, summaryHeadings(broken.body), bres.checked, bres.revisions.map((x) => [x.tdoc, x.kind]), bres.summaryState, lastAlert(broken)[1].split('\n').filter((l) => /^(⚠️|External)/.test(l))],
    [false, false, 1, 2, [[id(1), 'revision-not-verified']], 'created', ['External verification (TDoc list of this meeting, 3GU): NOT completed.',
      // After T-2026.10.18: the Portal's TDoc list page is tried too (not served here), and the dialog names both.
      '⚠️ External verification could not be completed: the TDoc list of this meeting could not be read: Spreadsheet conversion failed; the Portal TDoc list page (TdocList.aspx) could not be used either: the page has no TDoc list grid (a login or error page, or another layout). The Disposition Summary is written from the report; the revisions were not checked in 3GU. Run Close Report again once the TDoc list of this meeting can be read.']]);
  // A Drive copy of a report, or Resolve without Save: no saved meeting (the configuration guard). The TDoc list is not read --
  // never the built-in SA4#136 defaults -- so the external check is not done and the report is not ready; the summary is the report's.
  const unsaved = built([t(1, '4.3', 'revised', { revisedTo: id(2) }), t(2, '4.3')], { 2: 'agreed' });
  delete unsaved.docProps._store.MEETING_TYPE;
  delete unsaved.docProps._store.REPORT_SUFFIX;
  const fetchesBefore = unsaved.fetches.length;
  const ures = closeReport(unsaved);
  check('a report with no saved meeting: not ready, the summary from the report, no TDoc list read, the reason given',
    [ures.ready, ures.summaryState, summaryHeadings(unsaved.body), listFetches(unsaved, fetchesBefore), /^External verification could not be completed: the TDoc list of this meeting could not be read/.test(ures.problems[0] || '')],
    [false, 'created', 1, 0, true]);
  const unreadable = built([t(1, '4.3')], { 1: 'agreed' });
  unreadable.api.fail.get = () => 'Service unavailable';
  const nres = closeReport(unreadable);
  check('a status that cannot be read: not ready, no summary written', [nres.ready, summaryHeadings(unreadable.body), /could not be read, so the report could not be checked/.test(lastAlert(unreadable)[1])], [false, 0, true]);
  check('in the master template Close Report and Update Disposition Summary are refused', (() => {
    const m2 = built([t(1, '4.3')], {});
    m2.s.DocumentApp.getActiveDocument().getId = () => 'TEMPLATEdoc0000000000000000000000000000000';
    const errs = [];
    ['closeReport', 'updateDispositionSummary'].forEach((f) => { try { m2.exec(() => m2.s[f]()); errs.push('none'); } catch (e) { errs.push(/SA4 Report Template itself/.test(e.message)); } });
    return errs;
  })(), [true, true]);
}

// ====================================================================== E
console.log('E. revised in the report: not reserved, reserved but not uploaded, complete, not verified');
{
  const states = (r) => closeReport(r).revisions.map((x) => [x.tdoc, x.kind, x.state3gu, x.action]);
  const RESERVE = 'Author needs to reserve the revision in 3GU.';
  const UPLOAD = 'Author needs to upload the reserved revision in 3GU.';
  const VERIFY = 'Check the TDoc and its revision in 3GU.';
  // Not revised in the report, an ordinary TDoc list.
  const plain = built([t(1, '4.3'), t(2, '4.3')], { 1: 'agreed', 2: 'noted' });
  check('not revised in the report, an ordinary TDoc list: no warning', states(plain), []);

  // C. Complete: reserved (01 revised to 02 in the list) and uploaded (02 has its link).
  const proper = built([t(1, '4.3', 'revised', { revisedTo: id(2) }), t(2, '4.3')], { 2: 'agreed' });
  check('C. revision reserved and uploaded in 3GU: no warning, ready', [states(proper), closeReport(proper).ready], [[], true]);

  // A. Revised in the report (chosen in the dropdown), still available in 3GU: not reserved.
  const pending = built([t(1, '4.3'), t(2, '4.3')], { 1: 'revised', 2: 'agreed' });
  const pres = closeReport(pending);
  check('A. revised in the report, available in 3GU, no "Revised to": "Revision not reserved in 3GU.", reserve it', [pres.ready, pres.revisions.map((x) => [x.tdoc, x.kind, x.label, x.reportStatus, x.state3gu, x.action])],
    [false, [[id(1), 'revision-not-reserved', 'Revision not reserved in 3GU.', 'revised', 'available', RESERVE]]]);
  check('A. the dialog: its own list, Original TDoc | Revision | Source | Report state | 3GU state, and the action', lastAlert(pending)[1].split('\n').filter((l) => /^(• |   → |REVISION )/.test(l)),
    ['REVISION NOT RESERVED IN 3GU (1) -- Original TDoc | Revision | Source | Report state | 3GU state:', '• ' + id(1) + ' | – | ExampleCorp | revised | available', '   → ' + RESERVE]);
  check('A. a revised TDoc counts as disposed; the counts of each revision state', lastAlert(pending)[1].split('\n').slice(2, 9),
    ['2 TDocs checked.', '1 agreed/endorsed/approved.', '1 other disposed.', '0 not yet disposed.', 'Revision not reserved in 3GU: 1.', 'Revision reserved but not uploaded in 3GU: 0.', 'Revision state could not be verified in 3GU: 0.']);
  // The report knows the revision (named in its Disposition by hand): shown, but it decides nothing.
  pending.user(() => { const table = pending.table(id(1)); for (let i = 0; i < table.getNumRows(); i++) if (table.getRow(i).getCell(0).getText() === 'Disposition') table.getRow(i).getCell(1).setText('Revised to ' + id(9) + ' (to be reserved)'); });
  check('A. a revision the report names in its Disposition is shown; the state is the same (3GU decides)', closeReport(pending).revisions.map((x) => [x.revision, x.kind]), [[id(9), 'revision-not-reserved']]);
  // A reserved original (not even uploaded itself) with no revision: not reserved either.
  const reservedOriginal = built([t(1, '4.3', 'reserved', { uploaded: false })], { 1: 'revised' });
  check('A. revised in the report, reserved in 3GU without "Revised to": not reserved', states(reservedOriginal).map((x) => [x[1], x[2]]), [['revision-not-reserved', 'reserved']]);

  // B. Reserved (Revised to 02), but 02 not uploaded: never called "not reserved".
  const notUploaded = built([t(1, '4.3', 'revised', { revisedTo: id(2) }), t(2, '4.3', 'reserved', { uploaded: false })], {});
  const nres = closeReport(notUploaded);
  check('B. revised to a revision that is reserved but not uploaded: "Revision reserved but not uploaded in 3GU.", upload it (and the revision is not yet disposed)',
    [nres.ready, nres.revisions.map((x) => [x.tdoc, x.revision, x.kind, x.label, x.action]), nres.unresolved.map((e) => e.tdoc + ' ' + e.status)],
    [false, [[id(1), id(2), 'revision-not-uploaded', 'Revision reserved but not uploaded in 3GU.', UPLOAD]], [id(2) + ' reserved']]);
  check('B. the dialog: its own list, and not the "not reserved" one', lastAlert(notUploaded)[1].split('\n').filter((l) => /^(REVISION |   → )/.test(l)),
    ['REVISION RESERVED BUT NOT UPLOADED IN 3GU (1) -- Original TDoc | Revision | Source | Report state | 3GU state:', '   → ' + UPLOAD]);
  notUploaded.tdoc(id(2)).uploaded = true;
  notUploaded.tdoc(id(2)).status = 'available';
  check('B -> C. once it is uploaded: no warning', states(notUploaded), []);

  // D. Cannot be verified: never clean.
  const noTarget = built([t(1, '4.3', 'revised')], {});
  check('D. 3GU has it as revised but names no revision: not verified', states(noTarget), [[id(1), 'revision-not-verified', 'revised, no "Revised to"', VERIFY]]);
  const otherDecision = built([t(1, '4.3', 'agreed')], { 1: 'revised' });
  check('D. 3GU has another decision for it (agreed): not verified, not "not reserved"', states(otherDecision).map((x) => [x[1], x[2]]), [['revision-not-verified', 'agreed']]);
  const lost = built([t(1, '4.3', 'revised', { revisedTo: id(2) }), t(2, '4.3')], { 2: 'agreed' });
  lost.tdocs = lost.tdocs.filter((x) => x.id !== id(2));
  check('D. its "Revised to" is not in the TDoc list (another meeting, or removed): not verified', closeReport(lost).revisions.map((x) => [x.revision, x.kind, x.reason]),
    [[id(2), 'revision-not-verified', 'the revision ' + id(2) + ' is not in the TDoc list']]);
  check('D. the dialog: its own list, with the reason', lastAlert(lost)[1].split('\n').filter((l) => /^(REVISION |   → )/.test(l)),
    ['REVISION STATE COULD NOT BE VERIFIED IN 3GU (1) -- Original TDoc | Revision | Source | Report state | 3GU state:', '   → ' + VERIFY + ' (The revision ' + id(2) + ' is not in the TDoc list.)' +
      ' It may be on the Plenary agenda instead -- Close Report did not check the Plenary agenda.']);

  // Several, of every state, and one the TDoc list does not have at all: each in its own list, in the order of the report.
  const multi = built([t(1, '4.3'), t(2, '4.3'), t(3, '4.4', 'revised', { revisedTo: id(5) }), t(4, '4.4'), t(5, '4.4', 'reserved', { uploaded: false }), t(6, '4.5')],
    { 1: 'revised', 2: 'revised', 4: 'revised', 5: 'agreed', 6: 'available' });
  multi.tdocs = multi.tdocs.filter((x) => x.id !== id(4));
  const mres = closeReport(multi);
  // 04 is not in the meeting's TDoc list any more, but the report registered it: after T-2026.10.17 it is the report's, in the
  // summary and checked -- its revision "could not be verified" (the list does not have it), never left out silently.
  check('several: every one is reported with its own state; the registered TDoc the list no longer has is "not verified"', [mres.revisions.map((x) => [x.tdoc, x.kind, x.state3gu]), mres.otherMeetings, mres.checked],
    [[[id(1), 'revision-not-reserved', 'available'], [id(2), 'revision-not-reserved', 'available'], [id(3), 'revision-not-uploaded', 'revised, revised to ' + id(5) + ' (reserved, not uploaded)'],
      [id(4), 'revision-not-verified', 'not in the TDoc list']], 0, 6]);
  const mtext = lastAlert(multi)[1].split('\n');
  check('the dialog distinguishes them: not yet disposed, not reserved, reserved but not uploaded, not verified -- counts and lists; nothing left out',
    [mtext.slice(5, 9), mtext.filter((l) => /^(NOT YET DISPOSED|REVISION )/.test(l)).map((l) => l.split(' -- ')[0]), mtext.some((l) => / left out\.$/.test(l))],
    [['1 not yet disposed.', 'Revision not reserved in 3GU: 2.', 'Revision reserved but not uploaded in 3GU: 1.', 'Revision state could not be verified in 3GU: 1.'],
      ['NOT YET DISPOSED (1)', 'REVISION NOT RESERVED IN 3GU (2)', 'REVISION RESERVED BUT NOT UPLOADED IN 3GU (1)', 'REVISION STATE COULD NOT BE VERIFIED IN 3GU (1)'], false]);

  // Nothing is changed: not the statuses, not the list, not a revision; nothing is reserved.
  const before = [shownAll(multi), JSON.stringify(multi.tdocs), multi.api.count('batchUpdate')];
  const fetchesBefore = multi.fetches.length;
  closeReport(multi);
  // 2.33.0 (resilient TDoc list): an ad-hoc report reads the meeting's TDoc list page first, then its Excel export.
  check('Close Report changes no status, nothing in the TDoc list, writes nothing through the API; it only downloads the list (its page, then its Excel export)',
    [shownAll(multi), JSON.stringify(multi.tdocs), multi.api.count('batchUpdate'), multi.fetches.slice(fetchesBefore).map((f) => (/TdocList\.aspx/.test(f) ? 'page' : /GenerateDocumentList/.test(f) ? 'list' : f))], before.concat([['page', 'list']]));

  // Pure: the same rules on rows of the list.
  const { sandbox: s } = loadCode();
  const row = (n, status, revisedTo, link) => ({ row: [id(n), status, revisedTo || ''], tdocCol: 0, statusCol: 1, revisedToCol: 2, richTextRow: [{ getLinkUrl: () => (link === false ? null : zip(id(n))) }] });
  const entry = (n, status) => Object.assign({ tdoc: id(n), title: 'T', source: 'S', status: status, revisionIds: [] }, s.classifyTdocDisposition_(status));
  const run = (entries, rows, problem) => JSON.parse(JSON.stringify(s.checkRevisionsIn3gu_(entries, rows, problem))).map((x) => [x.tdoc, x.revision, x.kind, x.state3gu, x.reason]);
  check('pure: only a TDoc the report has as revised is checked (agreed, noted, available in the report: never)',
    run([entry(1, 'agreed'), entry(2, 'noted'), entry(3, 'available')], [row(1, 'available'), row(2, 'available'), row(3, 'available')]), []);
  check('pure: C complete; A not reserved for available and reserved; D for revised without a revision, another decision, no status',
    run([entry(1, 'revised'), entry(2, 'Revised'), entry(3, 'revised'), entry(4, 'revised'), entry(5, 'revised'), entry(6, 'revised')],
      [row(1, 'revised', id(9)), row(9, 'available'), row(2, 'available'), row(3, 'reserved'), row(4, 'revised'), row(5, 'noted'), row(6, '')]),
    [[id(2), '', 'revision-not-reserved', 'available', ''], [id(3), '', 'revision-not-reserved', 'reserved', ''],
      [id(4), '', 'revision-not-verified', 'revised, no "Revised to"', 'the TDoc list has it as revised but names no revision'],
      [id(5), '', 'revision-not-verified', 'noted', 'the TDoc list has another decision for it'], [id(6), '', 'revision-not-verified', '(no status)', 'the TDoc list has no status for it']]);
  check('pure: B is the upload sign of the upload completion -- the list has no link on the revision; a link that cannot be read is D, not B',
    run([entry(1, 'revised'), entry(2, 'revised')], [row(1, 'revised', id(8)), row(8, 'available', '', false), row(2, 'revised', id(7)), Object.assign(row(7, 'reserved'), { richTextRow: null })]).map((x) => [x[0], x[1], x[2]]),
    [[id(1), id(8), 'revision-not-uploaded'], [id(2), id(7), 'revision-not-verified']]);
  check('pure: D when the list could not be read, has no "Revised to" column, lacks the TDoc or its revision, or its "Revised to" is not a TDoc number', [
    run([entry(1, 'revised')], null, 'the TDoc list could not be read: HTTP 500').map((x) => [x[2], x[4]]),
    run([entry(1, 'revised')], [Object.assign(row(1, 'available'), { revisedToCol: -1 })]).map((x) => [x[2], x[4]]),
    run([entry(1, 'revised')], [row(2, 'available')]).map((x) => [x[2], x[4]]),
    run([entry(1, 'revised')], [row(1, 'revised', id(3))]).map((x) => [x[2], x[4]]),
    run([entry(1, 'revised')], [row(1, 'revised', 'see e-mail')]).map((x) => [x[2], x[4]])],
  [[['revision-not-verified', 'the TDoc list could not be read: HTTP 500']], [['revision-not-verified', 'the TDoc list has no "Revised to" column']], [['revision-not-verified', 'the TDoc list of this report does not have it']],
    [['revision-not-verified', 'the revision ' + id(3) + ' is not in the TDoc list']], [['revision-not-verified', 'its "Revised to" is not a TDoc number']]]);
  check('pure: a TDoc with conflicting statuses is not taken for revised', run([Object.assign(entry(1, 'revised'), { conflict: true })], [row(1, 'available')]), []);
}

// ====================================================================== F
console.log('F. where the summary stands; the agenda, the close and the Attendance section stay before it');
{
  // Ad-hoc report with Attendance.
  const r = built([t(1, '4.3'), t(2, '4.4'), t(3, '5')], { 1: 'agreed', 2: 'noted', 3: 'noted' });
  r.user(() => {
    const b = r.body;
    b.appendParagraph(ATTENDANCE).setHeading('H3');
    b.appendParagraph('Statistics');
    b.appendParagraph('Attendees');
    b.appendTable([['Name', 'Company', 'Email'], ['Sam Rivera', 'ExampleCorp', 'sam.rivera@example.com']]);
    b.appendParagraph('');
  });
  updateSummary(r);
  const tail = (body) => outline(body).slice(outline(body).indexOf('# 5 Close of the meeting'));
  check('with Attendance: Close, its TDoc, Attendance, then the summary -- the end of the document', tail(r.body),
    ['# 5 Close of the meeting', id(3), '# ' + ATTENDANCE, '# ' + SUMMARY, '[summary 1]', '[summary 2]']);
  // New TDocs: of the closing item, of an item the report has no heading for, of an item before.
  r.tdocs.push(t(4, '5'), t(5, '4.6'), t(6, '4.3'));
  // Issue #28 A (2026-11-27): the update's summary is read from the report as the update started (its Docs API read), so
  // the TDocs this update adds are in the summary from the next update on (as in Undisposed Documents).
  check('an update with three new TDocs completes; its summary is the one of the report as it started (unchanged)', r.update(), { success: true, error: null, dispositionSummary: 'unchanged' });
  check('... the new TDocs are not in it yet', summaryOf(r.body).map((c) => c[0]), [TITLES[0] + ' (1)', TITLES[1] + ' (2)', TITLES[2] + ' (0)']);
  check('the next update completes and rewrites the summary', r.update(), { success: true, error: null, dispositionSummary: 'replaced' });
  check('the TDoc of the closing item is before the Attendance; the new item 4.6 before the close; nothing after the summary but the summary', [tail(r.body), afterSummary(r.body)],
    [['# 5 Close of the meeting', id(3), id(4), '# ' + ATTENDANCE, '# ' + SUMMARY, '[summary 1]', '[summary 2]', '[summary 3]'], []]);
  check('4.6 got its heading in the order of the agenda', outline(r.body).filter((x) => /^# 4\./.test(x)), ['# 4.3 Performance requirements', '# 4.4 Design constraints', '# 4.5 Other topics', '# 4.6 Synthetic item']);
  check('the summary has the new TDocs', summaryOf(r.body).map((c) => c[0]), [TITLES[0] + ' (1)', TITLES[1] + ' (2)', TITLES[2] + ' (3)']);
  // Refresh Attendance: replaced in place, before the summary.
  r.exec(() => r.s.renderAdhocAttendanceSection_(r.body, [{ statistics: [['Meeting', 'Synthetic meeting']], attendees: [{ name: 'Kim Doe', company: 'ExampleCorp', email: 'kim.doe@example.com' }] }]));
  check('Refresh Attendance replaces the section in place, before the summary', [tail(r.body), afterSummary(r.body)],
    [['# 5 Close of the meeting', id(3), id(4), '# ' + ATTENDANCE, '# ' + SUMMARY, '[summary 1]', '[summary 2]', '[summary 3]'], []]);

  // Ad-hoc report without Attendance; the Attendance is imported after the summary was written.
  const n = built([t(1, '4.3'), t(2, '5')], { 1: 'agreed', 2: 'noted' });
  updateSummary(n);
  check('without Attendance: Close, then the summary', tail(n.body), ['# 5 Close of the meeting', id(2), '# ' + SUMMARY, '[summary 1]', '[summary 1]']);
  n.exec(() => n.s.renderAdhocAttendanceSection_(n.body, [{ statistics: [['Meeting', 'Synthetic meeting']], attendees: [{ name: 'Kim Doe', company: 'ExampleCorp', email: 'kim.doe@example.com' }] }]));
  check('an Attendance section imported later goes into the closing section, before the summary', [tail(n.body), afterSummary(n.body)],
    [['# 5 Close of the meeting', id(2), '# ' + ATTENDANCE, '# ' + SUMMARY, '[summary 1]', '[summary 1]'], []]);
  n.tdocs.push(t(3, '5'));
  n.update();
  n.update(); // the summary has the new TDoc from the next update on
  check('... and a new TDoc of the closing item before both', [tail(n.body), afterSummary(n.body)], [['# 5 Close of the meeting', id(2), id(3), '# ' + ATTENDANCE, '# ' + SUMMARY, '[summary 1]', '[summary 1]', '[summary 1]'], []]);

  // A report without a close and without Attendance: the summary ends the agenda part. (A build always writes the close
  // of its agenda; here it was deleted by hand.)
  const nc = built([t(1, '4.3'), t(2, '4.5')], { 1: 'agreed', 2: 'noted' });
  // It is the last paragraph of the document, which Google Docs does not let go: emptied instead.
  nc.user(() => { const close = nc.body._children.filter((c) => isHeading(c) && /Close of the meeting/.test(c.getText()))[0]; close.clear(); close.setHeading('NORMAL'); });
  updateSummary(nc);
  check('no close, no Attendance: the summary at the end', outline(nc.body).slice(-5), ['# 4.5 Other topics', id(2), '# ' + SUMMARY, '[summary 1]', '[summary 1]']);
  nc.tdocs.push(t(3, '4.5'), t(4, '4.6'), t(5, '7'));
  nc.update();
  nc.update(); // the summary has the new TDocs from the next update on
  check('new TDocs of the last item, of a new item and of a later item all go before the summary', [outline(nc.body).slice(outline(nc.body).indexOf('# 4.5 Other topics')), afterSummary(nc.body)],
    [['# 4.5 Other topics', id(2), id(3), '# 4.6 Synthetic item', id(4), '# 7 Synthetic item', id(5), '# ' + SUMMARY, '[summary 1]', '[summary 1]', '[summary 3]'], []]);
  nc.exec(() => nc.s.renderAdhocAttendanceSection_(nc.body, [{ statistics: [['Meeting', 'M']], attendees: [{ name: 'Kim Doe', company: 'ExampleCorp', email: 'kim.doe@example.com' }] }]));
  check('no close: an Attendance section goes before the summary too', [outline(nc.body).slice(-6, -3), afterSummary(nc.body)], [[id(5), '# ' + ATTENDANCE, '# ' + SUMMARY], []]);

  // Text typed by hand at the end: under the close it stays where it is; after a heading of its own after the summary, too.
  const h = built([t(1, '4.3'), t(2, '5')], { 1: 'agreed', 2: 'noted' });
  h.user(() => h.body.appendParagraph('Closing remarks typed by hand, after the last TDoc of the close.'));
  updateSummary(h);
  const texts = (body) => body._children.filter((c) => c.getType() === 'PARAGRAPH' && /typed by hand/.test(c.getText())).map((c) => c.getText());
  const indexOf = (body, re) => body._children.findIndex((c) => c.getType() === 'PARAGRAPH' && re.test(c.getText()));
  check('text typed at the end of the close stays where it is, before the summary', [texts(h.body), indexOf(h.body, /^Closing remarks/) < indexOf(h.body, /^Disposition Summary$/)],
    [['Closing remarks typed by hand, after the last TDoc of the close.'], true]);
  h.user(() => { h.body.appendParagraph('Annex: notes').setHeading('H1'); h.body.appendParagraph('Notes typed by hand in an annex of their own.'); });
  decide(h, { 2: 'agreed' });
  updateSummary(h);
  check('a heading of its own after the summary ends the summary section: its text is kept, the summary is updated before it',
    [lastAlert(h)[1].split('\n')[0], texts(h.body), outline(h.body).slice(-3)],
    ['Disposition Summary updated.', ['Closing remarks typed by hand, after the last TDoc of the close.', 'Notes typed by hand in an annex of their own.'], ['# ' + SUMMARY, '[summary 2]', '# Annex: notes']]);
  check('... and the summary lists both as agreed, "None." for the rest', summaryOf(h.body).map((c) => [c[0], c[1] === 'None.' ? 'None.' : c[1].length]), [[TITLES[0] + ' (2)', 2], [TITLES[1] + ' (0)', 'None.'], [TITLES[2] + ' (0)', 'None.']]);

  // Prose typed BELOW the summary, without a heading of its own: not the summary's, never touched; the summary is updated above it.
  const pr = built([t(1, '4.3'), t(2, '4.4'), t(3, '5')], { 1: 'agreed', 2: 'noted', 3: 'available' });
  updateSummary(pr);
  const PROSE = ['Action items after the meeting: ExampleCorp to circulate the updated draft.', '', 'Next session: to be announced on the list.'];
  pr.user(() => PROSE.forEach((text) => pr.body.appendParagraph(text)));
  const prose = (body) => { const at = body._children.findIndex((c) => c.getType() === 'PARAGRAPH' && c.getText() === PROSE[0]); return at === -1 ? null : body._children.slice(at, at + 3).map((c) => [c.getType(), c.getHeading(), c.getText()]); };
  const proseBefore = JSON.stringify(prose(pr.body));
  const proseOutside = outsideSummary(pr);
  check('prose typed below the summary is not the summary\'s: it ends with its last table', [pr.s.findDispositionSummarySection_(pr.body).complete, pr.s.findDispositionSummarySection_(pr.body).foreign, prose(pr.body) !== null], [true, [], true]);
  decide(pr, { 3: 'agreed' });
  updateSummary(pr);
  check('Update Disposition Summary: the summary is updated, the prose below it is unchanged and still below it',
    [lastAlert(pr)[1].split('\n')[0], summaryOf(pr.body).map((c) => c[0]), JSON.stringify(prose(pr.body)) === proseBefore, outsideSummary(pr) === proseOutside,
      pr.body._children.findIndex((c) => c.getType() === 'PARAGRAPH' && c.getText() === PROSE[0]) > pr.body._children.findIndex((c) => isHeading(c) && c.getText() === SUMMARY)],
    ['Disposition Summary updated.', [TITLES[0] + ' (2)', TITLES[1] + ' (1)', TITLES[2] + ' (0)'], true, true, true]);
  decide(pr, { 2: 'available' });
  check('an update does the same', [pr.update().dispositionSummary, summaryOf(pr.body).map((c) => c[0]), JSON.stringify(prose(pr.body)) === proseBefore, outsideSummary(pr) === proseOutside],
    ['replaced', [TITLES[0] + ' (2)', TITLES[1] + ' (0)', TITLES[2] + ' (1)'], true, true]);
  for (let k = 0; k < 4; k++) { decide(pr, { 2: k % 2 ? 'available' : 'noted' }); pr.update(); updateSummary(pr); }
  check('four more changes: the prose is unchanged, nothing else changed, one summary, no empty paragraph more',
    [JSON.stringify(prose(pr.body)) === proseBefore, outsideSummary(pr) === proseOutside, summaryHeadings(pr.body)], [true, true, 1]);
  // Prose that looks like part of the summary ("None.") below it is not taken for it either: the summary ends with the table of its last class.
  pr.user(() => pr.body.appendParagraph('None.'));
  const withNone = outsideSummary(pr);
  decide(pr, { 2: 'noted' });
  updateSummary(pr);
  check('"None." typed below the summary is kept', [lastAlert(pr)[1].split('\n')[0], outsideSummary(pr) === withNone], ['Disposition Summary updated.', true]);
  // Prose typed BETWEEN two of its tables: the summary is not written, nothing is removed, the user is told.
  pr.user(() => { const tables = pr.body._children.filter(isSummaryTable); pr.body.insertParagraph(pr.body.getChildIndex(tables[0]) + 1, 'A remark typed between two tables of the summary.'); });
  decide(pr, { 2: 'available' });
  const between = snapshot(pr.body);
  updateSummary(pr);
  check('prose typed between two tables of the summary: nothing written, nothing removed, the user told what to move',
    [snapshot(pr.body) === between, /text was typed into it \("A remark typed between two tables of the summary\."\)/.test(lastAlert(pr)[1])], [true, true]);
  check('... and an update leaves it too', [pr.update().dispositionSummary, snapshot(pr.body) === between], ['refused', true]);
  // A table of the summary deleted by hand: the summary is written again whole; the prose below it is kept.
  const hd = built([t(1, '4.3'), t(2, '4.4')], { 1: 'agreed', 2: 'noted' });
  updateSummary(hd);
  hd.user(() => { hd.body.appendParagraph('Prose below the summary.'); hd.body._children.filter(isSummaryTable)[1].removeFromParent(); });
  const hdOutside = outsideSummary(hd);
  updateSummary(hd);
  check('a summary table deleted by hand: written again whole, the prose below kept', [lastAlert(hd)[1].split('\n')[0], summaryOf(hd.body).map((c) => [c[0], c[1] === 'None.' ? 'None.' : c[1].length]), outsideSummary(hd) === hdOutside],
    ['Disposition Summary updated.', [[TITLES[0] + ' (1)', 1], [TITLES[1] + ' (1)', 1], [TITLES[2] + ' (0)', 'None.']], true]);

  // A main-meeting report: the same rules (the SWG of a main meeting, its close a level-two heading).
  const { sandbox: s } = loadCode({ documentProperties: {} });
  s.styleStatusCell_ = () => {};
  s.Logger = { log: () => {} };
  s.DocumentApp.ElementType.UNSUPPORTED = 'UNSUPPORTED';
  const body = makeFakeDocumentBody(s, { tableSeparators: true });
  const tdocRow = (tdoc, agenda, status) => ({ row: [tdoc, 'Title of ' + tdoc, 'Source Co', agenda, status], richTextRow: null, tdocCol: 0, titleCol: 1, sourceCol: 2, contactCol: -1, agendaCol: 3, agendaTopicCol: -1, statusCol: 4, typeCol: -1, forCol: -1, revisedToCol: -1, agendaItem: agenda });
  [['9 Video SWG', 'H1'], ['9.1 Opening of the session', 'H2'], ['9.5 Item five', 'H2'], ['9.12 Close of the session', 'H2']].forEach(([text, heading]) => body.appendParagraph(text).setHeading(heading));
  body.appendParagraph('The session was closed.');
  const mainRows = [['S4-269001', '9.5', 'agreed'], ['S4-269002', '9.5', 'available'], ['S4-269003', '9.12', 'noted']].map(([n2, a, st]) => tdocRow(n2, a, st));
  mainRows.forEach((row) => s.insertNewTdoc_(body, row, null, null));
  // The meeting's TDocs: its list, every TDoc inserted here.
  s.writeDispositionSummary_(body, { scope: s.meetingTdocScope_(mainRows) });
  const mo = () => outline(body);
  check('main meeting: the summary after the close and its text', mo().slice(-6), ['# 9.12 Close of the session', 'S4-269003', '# ' + SUMMARY, '[summary 1]', '[summary 1]', '[summary 1]']);
  const moreRows = [['S4-269004', '9.12', 'noted'], ['S4-269005', '9.13', 'noted'], ['S4-269006', '9.6', 'noted'], ['S4-269007', '9.5', 'noted']].map(([n2, a, st]) => tdocRow(n2, a, st));
  moreRows.forEach((row) => s.insertNewTdoc_(body, row, null, null));
  s.writeDispositionSummary_(body, { scope: s.meetingTdocScope_(mainRows.concat(moreRows)) });
  check('main meeting: new TDocs of the close, of 9.13, 9.6 and 9.5 all before the summary; 9.6 and 9.13 in the order of the agenda', [mo().filter((x) => x[0] === '#'), afterSummary(body)],
    [['# 9 Video SWG', '# 9.1 Opening of the session', '# 9.5 Item five', '# 9.6', '# 9.13', '# 9.12 Close of the session', '# ' + SUMMARY], []]);
  check('main meeting: the summary counts', summaryOf(body).map((c) => c[0]), [TITLES[0] + ' (1)', TITLES[1] + ' (5)', TITLES[2] + ' (1)']);
}

// ====================================================================== G
console.log('G. the MBS report: the three tables as Close Report leaves them');
{
  const fixture = JSON.parse(fs.readFileSync(path.join(__dirname, 'fixtures', 'mbs-report-structure-damaged.json'), 'utf8')).elements;
  const tdocsOfFixture = fixture.filter((e) => e.tdoc);
  const registration = fixture.filter((e) => e.registration)[0].registration;
  const revisedTo = {};
  tdocsOfFixture.forEach((e) => { if (e.revisedTo) revisedTo[e.tdoc] = e.revisedTo; });
  revisedTo.S4aI260080 = 'S4aI260091';
  // A finished meeting: the decisions as they could stand in the minutes (synthetic). Three TDocs still open (one of them
  // postponed), and one that is revised in the minutes although 3GU still has it as available (S4aI260089).
  const decisions = { S4aI260080: 'revised', S4aI260094: 'noted', S4aI260096: 'agreed', S4aI260098: 'endorsed', S4aI260099: 'agreed', S4aI260108: 'noted', S4aI260091: 'revised', S4aI260100: 'agreed',
    S4aI260089: 'revised', S4aI260082: 'revised', S4aI260102: 'revised', S4aI260105: 'agreed', S4aI260083: 'revised', S4aI260092: 'endorsed', S4aI260084: 'agreed', S4aI260085: 'noted', S4aI260086: 'merged',
    S4aI260087: 'agreed', S4aI260088: 'noted', S4aI260093: 'withdrawn', S4aI260101: 'available', S4aI260106: 'endorsed', S4aI260107: 'noted', S4aI260095: 'agreed', S4aI260097: 'postponed',
    S4aI260081: 'revised', S4aI260090: 'agreed', S4aI260103: 'parked', S4aI260104: 'noted' };
  // The 3GU list of this scenario: revised where it names a revision, withdrawn where the scenario withdrew the TDoc, the
  // fixture's own status otherwise -- except "withdrawn": the fixture's statuses are the 2026-10-13 report's, and there
  // S4aI260100 (the revision of S4aI260091) was withdrawn; in this scenario it is agreed, so 3GU has it as available.
  const fixtureStatus = (tdoc) => (tdocsOfFixture.filter((e) => e.tdoc === tdoc)[0] || {}).status;
  const listStatus = (tdoc) => (revisedTo[tdoc] ? 'revised' : decisions[tdoc] === 'revised' ? 'available' : decisions[tdoc] === 'withdrawn' ? 'withdrawn'
    : fixtureStatus(tdoc) === 'withdrawn' ? 'available' : fixtureStatus(tdoc));
  const list = registration.map(([tdoc, agenda]) => ({ id: tdoc, agenda: tdoc === 'S4aI260081' ? '3.7' : agenda, status: listStatus(tdoc), revisedTo: revisedTo[tdoc] || '', uploaded: true }));
  const r = withDialogs(templateReport({ tdocs: list, tableSeparators: true, props: { REPORT_SUFFIX: 'MBS' } }));
  r.user(() => {
    const b = r.body;
    fixture.forEach((e) => {
      if (e.h) b.appendParagraph(e.text).setHeading(e.h);
      else if (e.p) b.appendParagraph(e.p);
      else if (e.empty) for (let i = 0; i < e.empty; i++) b.appendParagraph('');
      else if (e.tdoc) {
        b.appendTable(e.rows.map((label) => [label, label === 'TDoc' ? e.tdoc : label === 'Title' ? 'Synthetic title of ' + e.tdoc : label === 'Source' ? 'ExampleCorp' : label === 'Agenda Item' ? e.agenda
          : label === 'Status' ? decisions[e.tdoc] : label === 'Disposition' && e.revisedTo ? 'Revised to ' + e.revisedTo : label === 'Minutes' ? 'Minutes of ' + e.tdoc + ', typed by hand.' : '']));
      } else if (e.registration) b.appendTable([['TDoc', 'Title', 'Source', 'Agenda Item']].concat(e.registration.map(([tdoc, agenda]) => [tdoc, 'Synthetic title of ' + tdoc, 'ExampleCorp', agenda])));
      else if (e.reallocations) b.appendTable([['TDoc', 'Original Agenda', 'New Agenda', 'Reason']].concat(e.reallocations));
      else if (e.attendees) b.appendTable([['Name', 'Company', 'Email']].concat(Array.from({ length: e.attendees }, (x, i) => ['Person ' + (i + 1), 'ExampleCorp', 'person' + (i + 1) + '@example.com'])));
    });
  });
  const b = r.body;
  check('the MBS report after its first update (the repair of T-2026.10.13): 29 TDocs, the close and the Attendance at the end', [r.update().success, outline(b).filter((x) => x[0] === '#').slice(-4)],
    [true, ['# 2.6 Synthetic item', '# 2.7 Synthetic item', '# 2.8 Close of the session', '# ' + ATTENDANCE]]);
  const minutesBefore = r.tdocTables().map((x) => r.field(x.getRow(0).getCell(1).getText(), 'Minutes'));
  const outsideBefore = outsideSummary(r);
  updateSummary(r);
  const res = closeReport(r);
  check('the summary is the last section: after "2.8 Close of the session" and the Attendance section; nothing after it',
    [outline(b).filter((x) => x[0] === '#').slice(-3), afterSummary(b)], [['# 2.8 Close of the session', '# ' + ATTENDANCE, '# ' + SUMMARY], []]);
  check('the report outside the summary is as it was: every minute typed by hand, the registration table, the attendees',
    [outsideBefore === outsideSummary(r), r.tdocTables().map((x) => r.field(x.getRow(0).getCell(1).getText(), 'Minutes'))], [true, minutesBefore]);
  check('29 TDocs, each once: 11 agreed/endorsed/approved, 15 other disposed, 3 not yet disposed', [res.checked, summaryOf(b).map((c) => c[0]), summaryOf(b).reduce((n, c) => n + (c[1] === 'None.' ? 0 : c[1].length), 0)],
    [29, [TITLES[0] + ' (11)', TITLES[1] + ' (15)', TITLES[2] + ' (3)'], 29]);
  check('not ready: S4aI260101 available, S4aI260097 postponed, S4aI260103 parked; S4aI260089 revised in the minutes, not reserved in 3GU; the five other revisions complete',
    [res.ready, res.unresolved.map((e) => e.tdoc + ' ' + e.status), res.revisions.map((x) => [x.tdoc, x.kind, x.state3gu, x.action])],
    [false, ['S4aI260101 available', 'S4aI260097 postponed', 'S4aI260103 parked'], [['S4aI260089', 'revision-not-reserved', 'available', 'Author needs to reserve the revision in 3GU.']]]);
  check('the postponed TDoc stands in "Documents Not Yet Disposed", with its status', summaryOf(b)[2][1].map((x) => x[0] + ' ' + x[3]), ['S4aI260101 available', 'S4aI260097 postponed', 'S4aI260103 parked']);
  // The fixture output: the three tables as they stand in the report.
  console.log('\n  --- the Disposition Summary of the MBS fixture, as written ---');
  summaryOf(b).forEach((c) => {
    console.log('  ' + c[0]);
    console.log('    TDoc       | Title                         | Source      | Status');
    (c[1] === 'None.' ? [] : c[1]).forEach((x) => console.log('    ' + x[0] + ' | ' + x[1].padEnd(29) + ' | ' + x[2].padEnd(11) + ' | ' + x[3]));
  });
  console.log('\n  --- the Close Report dialog ---\n' + lastAlert(r)[1].split('\n').map((l) => '  | ' + l).join('\n') + '\n');
  // The minutes corrected: the three decisions taken, the revision reserved and uploaded in 3GU.
  const corrected = { S4aI260101: 'noted', S4aI260097: 'noted', S4aI260103: 'agreed' };
  r.user(() => Object.keys(corrected).forEach((n2) => { const table = r.table(n2); for (let i = 0; i < table.getNumRows(); i++) if (table.getRow(i).getCell(0).getText() === 'Status') table.getRow(i).getCell(1).setText(corrected[n2]); }));
  r.tdocs.filter((x) => x.id === 'S4aI260089')[0].status = 'revised';
  r.tdocs.filter((x) => x.id === 'S4aI260089')[0].revisedTo = 'S4aI260110';
  r.tdocs.push({ id: 'S4aI260110', agenda: '2.5', status: 'available', revisedTo: '', uploaded: true });
  r.update();
  r.user(() => { const table = r.table('S4aI260110'); for (let i = 0; i < table.getNumRows(); i++) if (table.getRow(i).getCell(0).getText() === 'Status') table.getRow(i).getCell(1).setText('agreed'); });
  const again = closeReport(r);
  check('corrected and run again: ready to close; the final summary has 30 TDocs, none open', [again.ready, again.checked, summaryOf(b).map((c) => c[0]), lastAlert(r)[0]],
    [true, 30, [TITLES[0] + ' (13)', TITLES[1] + ' (17)', TITLES[2] + ' (0)'], 'Report ready to close']);
  check('still one summary, still the end of the report', [summaryHeadings(b), afterSummary(b), outline(b).filter((x) => x[0] === '#').slice(-3)], [1, [], ['# 2.8 Close of the session', '# ' + ATTENDANCE, '# ' + SUMMARY]]);
}

// ====================================================================== H
console.log('H. backward safety: a report without a summary is never given one; Build Report from Scratch');
{
  const r = built([t(1, '4.3'), t(2, '5')], { 1: 'agreed' });
  const before = snapshot(r.body);
  for (let i = 0; i < 4; i++) check('update ' + (i + 1) + ' of a report without a summary: its result is what it always was', r.update(), { success: true, error: null });
  check('no summary was written, nothing was logged about one, the document is as it was', [summaryHeadings(r.body), r.logs.filter((l) => /Disposition Summary/.test(l)), snapshot(r.body) === before], [0, [], true]);
  // A summary, then Build Report from Scratch: it is cleared, the result says so, and no update writes it again.
  updateSummary(r);
  const rebuilt = r.build();
  check('Build Report from Scratch clears it and says how to write it again', [rebuilt.ok, summaryHeadings(r.body), /The Disposition Summary was cleared with the report\. Use SA4 Report > Report > Update Disposition Summary to write it again\./.test(rebuilt.phases[0].detail)],
    [true, 0, true]);
  r.update();
  check('the next update does not write it again', summaryHeadings(r.body), 0);
  const plain = built([t(1, '4.3')], {}).build();
  check('a rebuild of a report that had none says nothing about it', /Disposition Summary/.test(plain.phases[0].detail), false);
  // The update path keeps a summary only where there is no background context (pinned by the ledger in I as well).
  // After T-2026.10.29: read without Goes to Plenary, which adds its own step before it (tests/goes-to-plenary.test.js).
  const src = require('./helpers/before-structure-fix.js').codeWithoutGoesToPlenary(require('./helpers/before-structure-fix.js').codeWithoutUndisposedDocuments(fs.readFileSync(CODE_JS_PATH, 'utf8').replace(/\r/g, '')).code).code;
  check('the update keeps a summary only in a run with the document open (not in a background run), for the TDocs the report has registered', /\n    if \(!context\) \{\n      const summary = syncDispositionSummaryOnUpdate_\(body\);/.test(src), true);
}

// ====================================================================== J
console.log('J. a summary written by an earlier candidate (00a50c5, 4276161) is brought to the current form');
{
  // The 6G smoke copy, 2026-10-29: its summary was written by 00a50c5 (approved in "Other Disposed Documents", the first
  // table "Agreed and Endorsed Documents"). Update Disposition Summary of ed43e37 took that first line for text typed into
  // the summary, refused, and left the summary as it was. The fixture below is that form, literally.
  const NOTE_00A50C5 = 'Written from the Status of the TDoc tables by SA4 Report > Report > Update Disposition Summary, and kept up to date by every update. Text typed between this line and its last table stops it from being updated; text below it is kept.';
  const NOTE_4276161 = 'Written from the Status of the TDoc tables by SA4 Report > Report > Update Disposition Summary, and kept up to date by every update. Text typed into this section stops it from being updated.';
  const OLD_FIRST = 'Agreed and Endorsed Documents';
  const HEADER = ['TDoc', 'Title', 'Source', 'Status'];
  // 01 agreed, 02 approved, 03 noted, 04 available, 05 endorsed, 06 postponed (postponed: not yet disposed since 00a50c5).
  const DECISIONS = { 1: 'agreed', 2: 'approved', 3: 'noted', 4: 'available', 5: 'endorsed', 6: 'postponed' };
  const TDOCS = [t(1, '4.3'), t(2, '4.3'), t(3, '4.4'), t(4, '4.4'), t(5, '4.5'), t(6, '4.5')];
  const oldRow = (n) => [id(n), 'Synthetic title of ' + id(n), 'ExampleCorp', DECISIONS[n]];
  /**
   * Writes the summary exactly as the earlier candidate wrote it: the heading appended at the end of the document, then
   * each part inserted in its turn -- in front of the empty paragraph Google Docs keeps after a table that ends the
   * document, as renderDispositionSummary_() of that candidate did.
   */
  function writeEarlierSummary(r, note, classes) {
    r.user(() => {
      const b = r.body;
      b.appendParagraph(SUMMARY).setHeading('H1');
      let at = b.getNumChildren();
      const paragraph = (text, bold) => { const x = at >= b.getNumChildren() ? b.appendParagraph(text) : b.insertParagraph(at, text); x.setHeading('NORMAL'); x.editAsText().setBold(bold); at++; };
      paragraph(note, false);
      classes.forEach(([title, rows]) => {
        paragraph(title + ' (' + rows.length + ')', true);
        if (!rows.length) { paragraph('None.', false); return; }
        const cells = [HEADER].concat(rows);
        const table = at >= b.getNumChildren() ? b.appendTable(cells) : b.insertTable(at, cells);
        at = b.getChildIndex(table) + 1;
        rows.forEach((row, i) => table.getRow(i + 1).getCell(0).editAsText().setLinkUrl(0, row[0].length - 1, zip(row[0])));
      });
    });
  }
  const OLD_CLASSES = [[OLD_FIRST, [oldRow(1), oldRow(5)]], ['Other Disposed Documents', [oldRow(2), oldRow(3)]], ['Documents Not Yet Disposed', [oldRow(4), oldRow(6)]]];
  const fresh = () => built(TDOCS, DECISIONS);

  // The fixture is what 00a50c5 really writes (when its commit is in this checkout).
  let old = null;
  try { old = execFileSync('git', ['show', '00a50c5:Code.js'], { cwd: ROOT, maxBuffer: 64 * 1024 * 1024, stdio: ['ignore', 'pipe', 'ignore'] }).toString('utf8'); } catch (e) { old = null; }
  if (old === null) {
    console.log('  note: 00a50c5 is not available in this checkout; the fixture is not compared with its real output.');
  } else {
    const real = fresh();
    const vm = require('vm');
    const ctx = vm.createContext(Object.assign({}, real.s));
    vm.runInContext(old, ctx);
    real.exec(() => ctx.writeDispositionSummary_(real.body));
    const literal = fresh();
    writeEarlierSummary(literal, NOTE_00A50C5, OLD_CLASSES);
    // Every element from the summary heading to the end of the document: type, heading, text, bold; every cell's text and link.
    const region = (x) => { const all = JSON.parse(snapshot(x.body)); const at = all.findIndex((e) => e[0] === 'P' && e[2] === SUMMARY); return JSON.stringify(all.slice(at).map((e) => (e[0] === 'T' ? ['T', e[1].map((row) => row.map((c) => [c[0], c[2]]))] : e))); };
    check('the fixture is, element for element (empty paragraphs and bold included), the summary the real 00a50c5 code writes for this report (approved in "Other Disposed")', region(literal), region(real));
  }

  const r = fresh();
  writeEarlierSummary(r, NOTE_00A50C5, OLD_CLASSES);
  const PROSE = 'Prose typed below the summary of the earlier candidate.';
  r.user(() => r.body.appendParagraph(PROSE));
  const section = r.s.findDispositionSummarySection_(r.body);
  check('the earlier summary is recognised as the summary\'s own: complete, nothing foreign', [section.complete, section.foreign, section.count], [true, [], 1]);
  const before = outsideSummary(r);
  const count = r.body._children.length;
  updateSummary(r);
  const sum = summaryOf(r.body);
  check('Update Disposition Summary: "updated", under the normal title', lastAlert(r).slice(0, 2),
    [SUMMARY, 'Disposition Summary updated.\n\n6 TDocs: 3 agreed/endorsed/approved, 1 other disposed, 2 not yet disposed.']);
  check('the new first heading is there, the old one is gone', [sum.map((c) => c[0]), r.body._children.filter((c) => c.getType() === 'PARAGRAPH' && c.getText().indexOf(OLD_FIRST) === 0).length],
    [[TITLES[0] + ' (3)', TITLES[1] + ' (1)', TITLES[2] + ' (2)'], 0]);
  check('approved moved to the first table; it is no longer in Other Disposed', [sum[0][1].map((x) => x[0] + ' ' + x[3]), sum[1][1].some((x) => x[0] === id(2))],
    [[id(1) + ' agreed', id(2) + ' approved', id(5) + ' endorsed'], false]);
  check('every other TDoc where it belongs, each once, with its link', [sum[1][1].map((x) => x[0] + ' ' + x[3]), sum[2][1].map((x) => x[0] + ' ' + x[3]), sum.reduce((a, c) => a.concat(c[1].map((x) => x[0])), []).sort(), sum[0][1].map((x) => x[4] === zip(x[0]))],
    [[id(3) + ' noted'], [id(4) + ' available', id(6) + ' postponed'], [1, 2, 3, 4, 5, 6].map(id), [true, true, true]]);
  check('one summary, rewritten in place: the prose below kept, the rest of the report as it was, no element more', [summaryHeadings(r.body), outsideSummary(r) === before, r.body._children.length - count,
    r.body._children.findIndex((c) => c.getType() === 'PARAGRAPH' && c.getText() === PROSE) > r.body._children.findIndex((c) => isHeading(c) && c.getText() === SUMMARY)], [1, true, 0, true]);
  check('the note is the current one', r.body._children.filter((c) => c.getType() === 'PARAGRAPH' && /^Written from the Status/.test(c.getText())).map((c) => c.getText() === NOTE_00A50C5), [true]);
  const once = snapshot(r.body);
  updateSummary(r);
  check('a second update: "already up to date", the document identical', [lastAlert(r)[1].split('\n')[0], snapshot(r.body) === once], ['Disposition Summary was already up to date.', true]);
  check('an update keeps it so', [r.update().dispositionSummary, snapshot(r.body) === once], ['unchanged', true]);

  // The form of 4276161 (another note) is brought to the current form too.
  const r2 = fresh();
  writeEarlierSummary(r2, NOTE_4276161, OLD_CLASSES);
  updateSummary(r2);
  check('a summary of 4276161 (its note) is rewritten in the current form as well', [lastAlert(r2)[1].split('\n')[0], summaryOf(r2.body).map((c) => c[0]), summaryHeadings(r2.body)],
    ['Disposition Summary updated.', [TITLES[0] + ' (3)', TITLES[1] + ' (1)', TITLES[2] + ' (2)'], 1]);

  // Text typed INTO an earlier summary is still refused: the earlier lines are recognised, nothing broader.
  const r3 = fresh();
  writeEarlierSummary(r3, NOTE_00A50C5, OLD_CLASSES);
  r3.user(() => { const tables = r3.body._children.filter(isSummaryTable); r3.body.insertParagraph(r3.body.getChildIndex(tables[0]) + 1, 'A remark typed into the earlier summary.'); });
  const typed = snapshot(r3.body);
  updateSummary(r3);
  check('text typed into an earlier summary: refused, nothing changed, under a title that says so', [snapshot(r3.body) === typed, lastAlert(r3)[0], /text was typed into it \("A remark typed into the earlier summary\."\)/.test(lastAlert(r3)[1])],
    [true, 'Disposition Summary NOT updated', true]);
  check('a line only like an earlier one ("Agreed and Endorsed Documents" without its count) is not the summary\'s', ['Agreed and Endorsed Documents', 'Agreed and Endorsed Documents (x)', 'Agreed and Endorsed Documents (3) and more', OLD_FIRST + ' (3)'].map((x) => r3.s.isDispositionSummaryParagraphText_(x)),
    [false, false, false, true]);
  // A refusal of the current form, too, never shows under the title of a success.
  const r4 = fresh();
  updateSummary(r4);
  r4.user(() => { const tables = r4.body._children.filter(isSummaryTable); r4.body.insertParagraph(r4.body.getChildIndex(tables[0]) + 1, 'Typed.'); });
  updateSummary(r4);
  check('a refusal is titled "Disposition Summary NOT updated"', lastAlert(r4)[0], 'Disposition Summary NOT updated');
}

// ====================================================================== K
console.log('K. Close Report shows its result at once, in full, and the execution does not wait on it');
{
  // The 6G smoke copy (c723b62, 2026-10-30): 114 TDocs, 15 not yet disposed, 1 + 7 + 1 revision findings. The result was
  // computed and logged at 00:01:29; the execution then waited on ui.alert() and ended at 00:06:12 in "Exceeded maximum
  // execution time". The same shape here: 30 TDocs, every list long, long titles.
  const N = 30;
  const tdocs = Array.from({ length: N }, (x, i) => t(i + 1, i < 10 ? '4.3' : i < 20 ? '4.4' : '4.5', 'available', { title: 'A long title ' + 'x'.repeat(80) }));
  // 1-10 available, 11-12 reserved, 13 parked, 14 postponed, 15 Plenary; 16 revised (not reserved); 17-18 revised to 19-20 (not uploaded);
  // 21 revised to 29, which the list does not have (not verified); the rest agreed.
  tdocs[16].status = 'revised'; tdocs[16].revisedTo = id(19); tdocs[18].status = 'reserved'; tdocs[18].uploaded = false;
  tdocs[17].status = 'revised'; tdocs[17].revisedTo = id(20); tdocs[19].status = 'reserved'; tdocs[19].uploaded = false;
  tdocs[20].status = 'revised'; tdocs[20].revisedTo = id(29);
  const decisions = { 11: 'reserved', 12: 'reserved', 13: 'parked', 14: 'postponed', 15: 'Plenary', 16: 'revised' };
  for (let n = 22; n <= N; n++) decisions[n] = 'agreed';
  const r = built(tdocs, decisions);
  r.tdocs = r.tdocs.filter((x) => x.id !== id(29));
  const alertsBefore = r.ui.alerts.filter((a) => a[2] !== 'dialog').length;
  const res = closeReport(r);
  const [title, html] = r.ui.dialogs[r.ui.dialogs.length - 1] || ['(no dialog)', ''];
  check('Close Report waits on no alert: its result is one modal HTML dialog, shown after the lock is released', [r.ui.alerts.filter((a) => a[2] !== 'dialog').length - alertsBefore, r.ui.dialogs.length, title],
    [0, 1, 'Report NOT ready to close']);
  check('the counts of the real shape: not yet disposed, and each revision state', [res.unresolved.length, res.counts['revision-not-reserved'], res.counts['revision-not-uploaded'], res.counts['revision-not-verified']],
    [16, 1, 2, 1]);
  // T-2026.10.33: 15 (Status "Plenary") is under Information; each list under its kind (blocking issues, warnings, information).
  const rowsOf = (heading) => { const at = html.indexOf('<h4>' + heading); if (at === -1) return null; const tableEnd = html.indexOf('</table>', at); return (html.slice(at, tableEnd).match(/<tr>/g) || []).length - 1; };
  check('the dialog lists every TDoc of every list in full -- no cap', [rowsOf('Not yet disposed (16)'), rowsOf('Revision not reserved in 3GU (1)'), rowsOf('Revision reserved but not uploaded in 3GU (2)'),
    rowsOf('Revision state could not be verified in 3GU (1)'), rowsOf('Handed to Plenary (1)')], [16, 1, 2, 1, 1]);
  check('the three kinds, in this order, each with its count', [html.indexOf('Blocking issues (17)'), html.indexOf('Warnings (3)'), html.indexOf('Information (1)')].every((at, i, all) => at !== -1 && (i === 0 || at > all[i - 1])), true);
  check('every finding is in it, with its action and reason', [res.unresolved.every((e) => html.indexOf('<td>' + e.tdoc + '</td>') !== -1), res.revisions.every((x) => html.indexOf(x.action) !== -1),
    html.indexOf('(The revision ' + id(29) + ' is not in the TDoc list.)') !== -1], [true, true, true]);
  // 29 is not in the meeting's TDoc list any more, but the report registered it (after T-2026.10.17 it is the report's): 30 TDocs
  // checked, nothing left out -- and 21 is still "could not be verified" for its revision 29.
  check('the dialog has the counts, the external check, nothing left out, and a Close button', [html.indexOf('Report NOT READY TO CLOSE.') !== -1, html.indexOf('30 TDocs checked.') !== -1, html.indexOf('Revision reserved but not uploaded in 3GU: 2.') !== -1,
    html.indexOf(' left out.') === -1, html.indexOf('External verification (TDoc list of this meeting, 3GU): completed.') !== -1, html.indexOf('google.script.host.close()') !== -1], [true, true, true, true, true, true]);
  check('the whole result is in the execution log as text too', /^Report NOT READY TO CLOSE\.\n\n30 TDocs checked\./.test(r.logs.filter((l) => /^Report (NOT READY TO CLOSE|ready to close)\./.test(l)).slice(-1)[0] || ''), true);
  // Text from the report is escaped: a title with markup is shown as text.
  const { sandbox: s } = loadCode();
  const page = s.closeReportResultHtml_({ ready: false, checked: 1, counts: { UNRESOLVED: 1 }, summaryState: 'unchanged', problems: ['<b>x</b>'], revisions: [],
    unresolved: [{ tdoc: id(1), title: '<script>alert(1)</script> & "q"', source: 'A<B', status: 'available', known: true }] });
  check('text of the report is escaped in the dialog', [page.indexOf('<script>alert(1)') === -1, page.indexOf('&lt;script&gt;alert(1)&lt;/script&gt; &amp; &quot;q&quot;') !== -1, page.indexOf('A&lt;B') !== -1, page.indexOf('&lt;b&gt;x&lt;/b&gt;') !== -1],
    [true, true, true, true]);
  // Large: 300 open TDocs and 60 revision findings -- every row is there, and the page is built at once.
  const many = { ready: false, checked: 360, counts: { UNRESOLVED: 300 }, summaryState: 'unchanged', problems: [],
    unresolved: Array.from({ length: 300 }, (x, i) => ({ tdoc: 'S4aP26' + String(1000 + i).slice(-4), title: 'T'.repeat(120), source: 'ExampleCorp', status: 'available', known: true })),
    revisions: Array.from({ length: 60 }, (x, i) => ({ tdoc: 'S4aP26' + String(2000 + i).slice(-4), revision: '', source: 'S', reportStatus: 'revised', state3gu: 'available', kind: 'revision-not-reserved', action: 'Author needs to reserve the revision in 3GU.', reason: '' })) };
  const t0 = Date.now();
  const big = s.closeReportResultHtml_(many);
  const ms = Date.now() - t0;
  check('300 open TDocs and 60 revision findings: all 360 rows in the page, built in well under a second (' + ms + ' ms, ' + Math.round(big.length / 1024) + ' KB)',
    [(big.match(/<tr>/g) || []).length - 2, ms < 1000, big.length < 512 * 1024], [360, true, true]);
  // The source: closeReport() releases the lock before the dialog, and never calls ui.alert().
  const src = fs.readFileSync(CODE_JS_PATH, 'utf8').replace(/\r/g, '');
  // Without its comments (which name the alert it no longer uses).
  const body = src.slice(src.indexOf('\nfunction closeReport() {'), src.indexOf('\n}\n', src.indexOf('\nfunction closeReport() {'))).replace(/^\s*\/\/.*$/gm, '');
  check('closeReport(): the lock around the work only, then the dialog; no ui.alert()', [/withDispositionLock_\('Close Report', closeReportCore_\)[\s\S]*showModalDialog/.test(body), /\.alert\(/.test(body)], [true, false]);
}

// ====================================================================== L
console.log('L. partially agreed, and every revision 3GU names in "Revised to" (the real 6G shapes)');
{
  // partially agreed: in the first table with its own Status, and it does not block.
  const pa = built([t(1, '4.3'), t(2, '4.3'), t(3, '4.4')], { 1: 'agreed', 3: 'noted' });
  pa.user(() => { const table = pa.table(id(2)); for (let i = 0; i < table.getNumRows(); i++) if (table.getRow(i).getCell(0).getText() === 'Status') table.getRow(i).getCell(1).setText('partially agreed'); });
  const pres = closeReport(pa);
  check('partially agreed (typed): in the first table, shown as "partially agreed", distinct from agreed; not a blocker',
    [summaryOf(pa.body)[0][1].map((x) => x[0] + ' ' + x[3]), summaryOf(pa.body)[2][0], pres.ready, pres.unresolved.length],
    [[id(1) + ' agreed', id(2) + ' partially agreed'], TITLES[2] + ' (0)', true, 0]);
  check('the first heading is unchanged', summaryOf(pa.body)[0][0], TITLES[0] + ' (2)');

  // The real 6G shapes, on the real update and Close Report (the numbers are this harness's).
  //   A. 83 -> 172 withdrawn                          => not reserved, 172 named as withdrawn
  //   B. 40 -> 174 withdrawn, 175 reserved             => reserved but not uploaded, 175 (not 174)
  //   C. 74 -> 99 withdrawn, 148 agreed and uploaded   => complete
  const r = built([t(1, '4.3', 'revised', { revisedTo: id(2) }), t(2, '4.3', 'withdrawn', { uploaded: false }),
    t(3, '4.4', 'revised', { revisedTo: id(4) + ', ' + id(5) }), t(4, '4.4', 'withdrawn', { uploaded: false }), t(5, '4.4', 'reserved', { uploaded: false }),
    t(6, '4.5', 'revised', { revisedTo: id(7) + ', ' + id(8) }), t(7, '4.5', 'withdrawn', { uploaded: false }), t(8, '4.5', 'agreed')], { 8: 'agreed', 5: 'agreed' });
  const res = closeReport(r);
  const by = (n) => res.revisions.filter((x) => x.tdoc === id(n)).map((x) => [x.kind, x.revision, x.state3gu, x.reason, x.action]);
  check('A. the only revision withdrawn: NOT RESERVED, saying the revision is withdrawn; reserve it', by(1),
    [['revision-not-reserved', id(2), 'revised, revised to ' + id(2) + ' (withdrawn)', 'No live revision is reserved in 3GU; revision ' + id(2) + ' is withdrawn', 'Author needs to reserve the revision in 3GU.']]);
  check('B. a withdrawn and a reserved revision: RESERVED BUT NOT UPLOADED, naming the live one only', by(3),
    [['revision-not-uploaded', id(5), 'revised, revised to ' + id(4) + ' (withdrawn), ' + id(5) + ' (reserved, not uploaded)', '', 'Author needs to upload the reserved revision in 3GU.']]);
  check('C. a withdrawn and an uploaded revision: complete -- the withdrawn one is no blocker', by(6), []);
  check('a withdrawn revision is never reported as "reserved but not uploaded"', res.revisions.filter((x) => x.kind === 'revision-not-uploaded' && [id(2), id(4), id(7)].indexOf(x.revision) !== -1), []);
  check('the dialog says it', [lastAlert(r)[1].indexOf('(No live revision is reserved in 3GU; revision ' + id(2) + ' is withdrawn.)') !== -1, (r.ui.dialogs.slice(-1)[0] || ['', ''])[1].indexOf('<td>' + id(5) + '</td>') !== -1],
    [true, true]);

  // The same rules, pure: the real numbers of the 6G list.
  const { sandbox: s } = loadCode();
  const P = (n) => 'S4aP26' + String(n).padStart(4, '0');
  const row = (n, status, revisedTo, link) => ({ row: [P(n), status, revisedTo || ''], tdocCol: 0, statusCol: 1, revisedToCol: 2, richTextRow: [{ getLinkUrl: () => (link === false ? null : 'https://example.org/' + P(n)) }] });
  const unreadable = (x) => Object.assign(x, { richTextRow: null });
  const entry = (n) => Object.assign({ tdoc: P(n), title: 'T', source: 'S', status: 'revised', revisionIds: [] }, s.classifyTdocDisposition_('revised'));
  const run = (n, rows) => JSON.parse(JSON.stringify(s.checkRevisionsIn3gu_([entry(n)], rows))).map((x) => [x.kind, x.revision, x.reason]);
  const list = (to, revs) => [row(1, 'revised', to)].concat(revs);
  check('pure, 6G: S4aP260083 -> 172 withdrawn: not reserved', run(83, [row(83, 'revised', P(172)), row(172, 'withdrawn', '', false)]),
    [['revision-not-reserved', P(172), 'No live revision is reserved in 3GU; revision ' + P(172) + ' is withdrawn']]);
  check('pure, 6G: S4aP260140 -> 174 withdrawn, 175 reserved: not uploaded, 175', run(140, [row(140, 'revised', P(174) + ', ' + P(175)), row(174, 'withdrawn', '', false), row(175, 'reserved', '', false)]),
    [['revision-not-uploaded', P(175), '']]);
  check('pure, 6G: S4aP260074 -> 099 withdrawn, 148 agreed and uploaded: complete', run(74, [row(74, 'revised', P(99) + ', ' + P(148)), row(99, 'withdrawn', '', false), row(148, 'agreed')]), []);
  check('pure: two live revisions, both uploaded: complete', run(1, list(P(2) + ', ' + P(3), [row(2, 'available'), row(3, 'agreed')])), []);
  check('pure: two live revisions, one not uploaded: not uploaded, naming that one', run(1, list(P(2) + ', ' + P(3), [row(2, 'available'), row(3, 'reserved', '', false)])), [['revision-not-uploaded', P(3), '']]);
  check('pure: two live revisions, neither uploaded: not uploaded, naming both', run(1, list(P(2) + '; ' + P(3), [row(2, 'reserved', '', false), row(3, 'reserved', '', false)])), [['revision-not-uploaded', P(2) + ', ' + P(3), '']]);
  check('pure: only withdrawn revisions: not reserved, naming them', run(1, list(P(2) + ', ' + P(3), [row(2, 'withdrawn', '', false), row(3, 'Withdrawn', '', false)])),
    [['revision-not-reserved', P(2) + ', ' + P(3), 'No live revision is reserved in 3GU; revisions ' + P(2) + ', ' + P(3) + ' are withdrawn']]);
  check('pure: one number among several not in the list: not verified, never ignored (also when another is uploaded)', [
    run(1, list(P(2) + ', ' + P(3), [row(2, 'agreed')])), run(1, list(P(2) + ', ' + P(3) + ', ' + P(4), [row(2, 'withdrawn', '', false)]))],
  [[['revision-not-verified', P(2) + ', ' + P(3), 'the revision ' + P(3) + ' is not in the TDoc list']],
    [['revision-not-verified', P(2) + ', ' + P(3) + ', ' + P(4), 'the revisions ' + P(3) + ', ' + P(4) + ' are not in the TDoc list']]]);
  check('pure: the links of a live revision cannot be read: not verified', run(1, list(P(2) + ', ' + P(3), [row(2, 'withdrawn', '', false), unreadable(row(3, 'reserved'))])),
    [['revision-not-verified', P(3), 'the links of the TDoc list could not be read']]);
  check('pure: a withdrawn revision whose links cannot be read is still only withdrawn', run(1, list(P(2), [unreadable(row(2, 'withdrawn'))])),
    [['revision-not-reserved', P(2), 'No live revision is reserved in 3GU; revision ' + P(2) + ' is withdrawn']]);
  check('pure: the original itself in its own "Revised to" is not a revision of it', run(1, list(P(1) + ', ' + P(2), [row(2, 'agreed')])), []);

  // A number the report's list does not have (6G, f7d735b smoke: S4aP260074 -> 099, 148; 099 withdrawn in 3GU, removed from
  // the report by a reallocation, so not in the list the report reads): set aside only when a later live revision is
  // positively uploaded and every live revision is.
  check('pure, 6G: S4aP260074 -> 099 not in the list, 148 agreed and uploaded: complete', run(74, [row(74, 'revised', P(99) + ', ' + P(148)), row(148, 'agreed')]), []);
  check('pure: two earlier numbers not in the list, a later uploaded revision: complete', run(1, list(P(2) + ', ' + P(3) + ', ' + P(4), [row(4, 'available')])), []);
  check('pure: a number not in the list and nothing else: not verified', run(1, list(P(2), [])), [['revision-not-verified', P(2), 'the revision ' + P(2) + ' is not in the TDoc list']]);
  check('pure: not in the list + a live revision not uploaded: blocking (not verified), never complete',
    run(1, list(P(2) + ', ' + P(3), [row(3, 'reserved', '', false)])), [['revision-not-verified', P(2) + ', ' + P(3), 'the revision ' + P(2) + ' is not in the TDoc list']]);
  check('pure: not in the list + a live revision whose links cannot be read: not verified',
    run(1, list(P(2) + ', ' + P(3), [unreadable(row(3, 'agreed'))])), [['revision-not-verified', P(2) + ', ' + P(3), 'the revision ' + P(2) + ' is not in the TDoc list']]);
  check('pure: not in the list + one live uploaded and one live not uploaded: blocking, never complete',
    run(1, list(P(2) + ', ' + P(3) + ', ' + P(4), [row(3, 'reserved', '', false), row(4, 'agreed')])).map((x) => x[0]), ['revision-not-verified']);
  check('pure: not in the list + only withdrawn revisions: not verified (nothing live is proven)',
    run(1, list(P(2) + ', ' + P(3), [row(3, 'withdrawn', '', false)])).map((x) => x[0]), ['revision-not-verified']);
  check('pure: a number not in the list AFTER the uploaded revision (a newer reservation?): not verified',
    run(1, list(P(2) + ', ' + P(3), [row(2, 'agreed')])), [['revision-not-verified', P(2) + ', ' + P(3), 'the revision ' + P(3) + ' is not in the TDoc list']]);
  // The same, on the real update: 074's shape with 099 not in the list.
  const r74 = built([t(1, '4.3', 'revised', { revisedTo: id(2) + ', ' + id(3) }), t(2, '4.3', 'withdrawn', { uploaded: false }), t(3, '4.3', 'agreed')], { 3: 'agreed' });
  r74.tdocs = r74.tdocs.filter((x) => x.id !== id(2));
  const res74 = closeReport(r74);
  check('real update, 074 shape (earlier revision not in the list, later one agreed and uploaded): no revision finding', res74.revisions.filter((x) => x.tdoc === id(1)), []);
  // 083 and 140 unchanged.
  check('083 and 140 are unchanged: not reserved (withdrawn); not uploaded, naming the live revision', [
    run(83, [row(83, 'revised', P(172)), row(172, 'withdrawn', '', false)]).map((x) => [x[0], x[1]]),
    run(140, [row(140, 'revised', P(174) + ', ' + P(175)), row(174, 'withdrawn', '', false), row(175, 'reserved', '', false)]).map((x) => [x[0], x[1]])],
  [[['revision-not-reserved', P(172)]], [['revision-not-uploaded', P(175)]]]);
}

// ====================================================================== M
console.log('M. the TDocs the report has registered (after T-2026.10.17): a continuing report with two calls');
{
  // Live 6G: a continuing report holds the TDocs of more than one call of its meeting (the call of S4aP260098 and the later one of
  // S4aP260149), every one registered by the report when an update inserted it. After T-2026.10.17 the scope of the summary is
  // the report's own Registration of Documents table, less what its Document Reallocations remove (reportTdocScope_()); no TDoc
  // list is read for it. Tables the report never registered -- pasted by hand from another report -- are left out and counted.
  //
  // FIRST CALL: 01 agreed, 02 partially agreed (typed), 03 noted, 04 available, 05 parked, 06 revised to 07 (07 reserved, not
  // uploaded), 08 revised in the minutes (3GU: available), 09 reallocated to Removed.
  // SECOND CALL (registered by a later update): 21 available, 22 reserved, 23 parked, 24 postponed, 25 revised (3GU: available),
  // 26 agreed.
  // PASTED BY HAND (never registered): 31 agreed, 32 available.
  const first = [t(1, '4.3'), t(2, '4.3'), t(3, '4.3'), t(4, '4.4'), t(5, '4.4'), t(6, '4.4', 'revised', { revisedTo: id(7) }), t(7, '4.4', 'reserved', { uploaded: false }),
    t(8, '4.5'), t(9, '4.5')];
  const r = built(first, { 1: 'agreed', 3: 'noted', 5: 'parked', 8: 'revised', 9: 'agreed' });
  const setStatus = (n, text) => r.user(() => { const table = r.table(id(n)); for (let i = 0; i < table.getNumRows(); i++) if (table.getRow(i).getCell(0).getText() === 'Status') table.getRow(i).getCell(1).setText(text); });
  setStatus(2, 'partially agreed');
  // The second call: its TDocs come into the meeting's list; an update inserts and registers them.
  r.tdocs.push(t(21, '4.3'), t(22, '4.3', 'reserved', { uploaded: false }), t(23, '4.4'), t(24, '4.4'), t(25, '4.5'), t(26, '4.5'));
  const second = r.update();
  if (!second.success) throw new Error('update failed: ' + second.error);
  decide(r, { 23: 'parked', 24: 'postponed', 25: 'revised', 26: 'agreed' });
  // Two tables pasted by hand from another report: TDoc tables the report never registered.
  const paste = (n, from, status) => {
    r.user(() => { const copy = r.table(id(from)).copy(); copy.getRow(0).getCell(1).setText(id(n)); r.body.insertTable(r.body.getChildIndex(r.table(id(from))) + 1, copy); });
    setStatus(n, status);
  };
  paste(31, 3, 'agreed');
  paste(32, 4, 'available');
  // 09 is reallocated to Removed in the report's Document Reallocations table.
  r.user(() => { r.body.appendParagraph('Document Reallocations'); r.body.appendTable([['TDoc', 'Original Agenda', 'New Agenda', 'Reason'], [id(9), '4.5', 'Removed', 'Synthetic: removed for the test']]); });
  const LEFT_OUT = [9, 31, 32];
  const leftOutTables = () => JSON.stringify(LEFT_OUT.map((n) => { const x = r.table(id(n)); return x ? Array.from({ length: x.getNumRows() }, (y, i) => [x.getRow(i).getCell(0).getText(), x.getRow(i).getCell(1).getText(), x.getRow(i).getCell(1)._dropdown && x.getRow(i).getCell(1)._dropdown.optionId]) : null; }));
  const before = leftOutTables();
  const allTables = r.order().length;
  const registered = r.exec(() => r.s.reportTdocScope_(r.body));
  check('the scope: the registration table (both calls), less the TDoc reallocated to Removed; the pasted tables are not in it',
    [registered.ok, Object.keys(registered.numbers).sort()], [true, [1, 2, 3, 4, 5, 6, 7, 8, 21, 22, 23, 24, 25, 26].map(id)]);

  updateSummary(r);
  const sum = summaryOf(r.body);
  const listed = sum.reduce((a, c) => a.concat(c[1] === 'None.' ? [] : c[1].map((x) => x[0])), []);
  check('the summary lists the TDocs of both calls, each once (not the pasted tables, not the TDoc reallocated to Removed)', [listed.slice().sort(), listed.length, allTables],
    [[1, 2, 3, 4, 5, 6, 7, 8, 21, 22, 23, 24, 25, 26].map(id), 14, 17]);
  check('the three tables, in the order of the report; partially agreed in the first table, as itself', sum.map((c) => [c[0], c[1] === 'None.' ? [] : c[1].map((x) => x[0] + ' ' + x[3])]),
    [[TITLES[0] + ' (3)', [id(1) + ' agreed', id(2) + ' partially agreed', id(26) + ' agreed']], [TITLES[1] + ' (4)', [id(3) + ' noted', id(6) + ' revised', id(8) + ' revised', id(25) + ' revised']],
      [TITLES[2] + ' (7)', [id(21) + ' available', id(22) + ' reserved', id(4) + ' available', id(5) + ' parked', id(7) + ' reserved', id(23) + ' parked', id(24) + ' postponed']]]);
  check('the dialog names the tables left out (two pasted, one removed)', lastAlert(r)[1].split('\n').slice(-1)[0],
    '3 TDoc tables not registered in this report (not in its Registration of Documents table, or reallocated to Removed) left out.');
  check('the tables left out are untouched, still in the report', [leftOutTables() === before, r.order().length], [true, 17]);

  const res = closeReport(r);
  check('Close Report: the registered TDocs -- 14 checked, 3 left out; the external check done', [res.checked, res.otherMeetings, res.externalVerified], [14, 3, true]);
  check('the TDocs of both calls not yet disposed block; the pasted available 32 does not', res.unresolved.map((e) => e.tdoc + ' ' + e.status),
    [id(21) + ' available', id(22) + ' reserved', id(4) + ' available', id(5) + ' parked', id(7) + ' reserved', id(23) + ' parked', id(24) + ' postponed']);
  check('revision check: the revised TDocs of both calls (06: not uploaded, 07; 08 and 25: not reserved)',
    res.revisions.map((x) => [x.tdoc, x.kind, x.revision]), [[id(6), 'revision-not-uploaded', id(7)], [id(8), 'revision-not-reserved', ''], [id(25), 'revision-not-reserved', '']]);
  check('the summary is unchanged by Close Report (already up to date), and the tables left out still untouched', [res.summaryState, leftOutTables() === before], ['unchanged', true]);
  const once = snapshot(r.body);
  check('the update keeps the summary for the same scope and changes nothing', [r.update().dispositionSummary, snapshot(r.body) === once], ['unchanged', true]);
  check('... and a second update too', [r.update().dispositionSummary, snapshot(r.body) === once], ['unchanged', true]);

  // A TDoc added to the list is registered by the next update and is in the summary; a TDoc the list no longer has stays: the
  // report registered it.
  r.tdocs.push(t(10, '4.5'));
  r.tdocs = r.tdocs.filter((x) => x.id !== id(3));
  const listedNow = () => summaryOf(r.body).reduce((a, c) => a.concat(c[1] === 'None.' ? [] : c[1].map((x) => x[0])), []).sort();
  // Issue #28 A (2026-11-27): registered by this update, in the summary from the next update on (its read of the report as it started).
  check('the next update registers 10; its summary is the one of the report as it started (10 not in it yet, 03 kept)', [r.update().dispositionSummary, listedNow()],
    ['unchanged', [1, 2, 3, 4, 5, 6, 7, 8, 21, 22, 23, 24, 25, 26].map(id)]);
  check('the update after it: 10 added; 03 kept', [r.update().dispositionSummary, listedNow()],
    ['replaced', [1, 2, 3, 4, 5, 6, 7, 8, 10, 21, 22, 23, 24, 25, 26].map(id)]);

  // The TDoc list cannot be read, or has no TDoc: the summary is the report's all the same; Close Report is not ready.
  const f = built([t(1, '4.3'), t(2, '4.3')], { 1: 'agreed', 2: 'noted' });
  updateSummary(f);
  const kept = snapshot(f.body);
  f.s.SpreadsheetApp = { open: () => { throw new Error('Spreadsheet conversion failed'); } };
  decide(f, { 2: 'endorsed' });
  updateSummary(f);
  check('Update Disposition Summary, the list cannot be read: written from the report, under the normal title', [lastAlert(f)[0], lastAlert(f)[1].split('\n')[0], summaryOf(f.body).map((c) => c[0])],
    [SUMMARY, 'Disposition Summary updated.', [TITLES[0] + ' (2)', TITLES[1] + ' (0)', TITLES[2] + ' (0)']]);
  const kept2 = snapshot(f.body);
  const u1 = f.update();
  check('the update, the list cannot be read: fails before anything, the summary as it was', [u1.success, snapshot(f.body) === kept2, kept2 !== kept], [false, true, true]);
  const c1 = closeReport(f);
  check('Close Report, the list cannot be read: NOT READY, external verification not completed, the summary the report\'s', [c1.ready, c1.externalVerified, c1.summaryState, c1.checked, snapshot(f.body) === kept2],
    [false, false, 'unchanged', 2, true]);
  const g = built([t(1, '4.3'), t(2, '4.3')], { 1: 'agreed', 2: 'noted' });
  updateSummary(g);
  const gk = snapshot(g.body);
  g.tdocs = [];
  updateSummary(g);
  check('Update Disposition Summary, a list without TDocs: the summary the report\'s, already up to date', [snapshot(g.body) === gk, lastAlert(g)[0], lastAlert(g)[1].split('\n')[0]],
    [true, SUMMARY, 'Disposition Summary was already up to date.']);
  const u2 = g.update();
  check('the update, a list without TDocs: the summary kept for the registered TDocs ("unchanged")', [u2.dispositionSummary, snapshot(g.body) === gk], ['unchanged', true]);
  const c2 = closeReport(g);
  check('Close Report, a list without TDocs: NOT READY (not verified), the summary unchanged', [c2.ready, c2.externalVerified, c2.summaryState, /the TDoc list of this meeting has no TDoc/.test(c2.problems.join(' ')), snapshot(g.body) === gk],
    [false, false, 'unchanged', true, true]);
  // The writer itself refuses without a scope: no caller can fall back to every table.
  check('writeDispositionSummary_() without a scope writes nothing ("no-scope")', [g.exec(() => g.s.writeDispositionSummary_(g.body)).state, snapshot(g.body) === gk], ['no-scope', true]);

  // Pure: the scope of the TDoc list (Close Report's external check).
  const { sandbox: s } = loadCode();
  const row = (n) => ({ row: [n], tdocCol: 0 });
  const sc = s.meetingTdocScope_([row('S4aP260082'), row(' S4aP260083 '), row('S4aP260082'), row('')]);
  check('pure: the scope of a list is the canonical numbers of the list, each once; empty -> not ok', [sc.ok, Object.keys(sc.numbers).sort(), s.meetingTdocScope_([]).ok, s.meetingTdocScope_(null).ok],
    [true, ['S4aP260082', 'S4aP260083'], false, false]);
}

// ====================================================================== N
console.log('N. the scope, as downloadAndGroupTdocs_() returns it, against the report; a list that does not describe the report');
{
  // 6G smoke copy, 2026-10-30, candidate 3e820ea: the summary of 114 TDocs became 0/0/0. The Portal list of the meeting ID
  // (GenerateDocumentList.aspx?meetingId=86178) gave 36 TDocs of another call (S4aP260008..043, 4 agenda items) instead of the
  // 116 of this one (S4aP260067..182, read at 06:09); none of them had a table in the report. The scope was "not empty", so
  // the summary was written for the intersection: nothing.
  const r = built([t(1, '4.3'), t(2, '4.3'), t(3, '4.4', 'revised', { revisedTo: id(4) }), t(4, '4.4')], { 1: 'agreed', 2: 'noted' });
  // The real path: readMeetingTdocScope_() -> downloadAndGroupTdocs_(getReportConfig_()) -> { '<agenda item>': { tdocs: [{ row, tdocCol, ... }] } }.
  const groups = r.exec(() => r.s.downloadAndGroupTdocs_(r.s.getReportConfig_()));
  check('downloadAndGroupTdocs_(): an object of agenda items, each { tdocs: [records] }; the number is row[tdocCol]',
    [Object.keys(groups).sort(), Object.keys(groups).map((k) => groups[k].tdocs.map((td) => td.row[td.tdocCol]))], [['4.3', '4.4'], [[id(1), id(2)], [id(3), id(4)]]]);
  const scope = r.exec(() => r.s.readMeetingTdocScope_());
  check('readMeetingTdocScope_(): ok, the canonical numbers of every record of every group', [scope.ok, Object.keys(scope.numbers).sort(), scope.allTdocs.length], [true, [1, 2, 3, 4].map(id), 4]);
  const read = r.exec(() => r.s.readReportDispositions_(r.body, { scope }));
  check('the scope meets the report: the list has TDocs, the report has their tables, the intersection is exactly the meeting\'s set',
    [Object.keys(scope.numbers).length > 0, r.order().length > 0, read.entries.map((e) => e.tdoc), read.otherMeetings], [true, true, [1, 2, 3, 4].map(id), []]);

  updateSummary(r);
  const populated = snapshot(r.body);
  check('a summary of the meeting\'s 4 TDocs', summaryOf(r.body).map((c) => c[0]), [TITLES[0] + ' (1)', TITLES[1] + ' (2)', TITLES[2] + ' (1)']);

  // The list now gives TDocs of another call, none with a table in the report. After T-2026.10.17 the summary does not read it:
  // it stays the summary of the report's 4 registered TDocs, never 0/0/0.
  r.tdocs = [t(31, '5.5'), t(32, '5.1'), t(33, '4.7', 'withdrawn')];
  updateSummary(r);
  check('Update Disposition Summary, a list with none of the report\'s TDocs: the summary of the report, unchanged, not 0/0/0',
    [snapshot(r.body) === populated, lastAlert(r)[0], lastAlert(r)[1].split('\n')[0]], [true, SUMMARY, 'Disposition Summary was already up to date.']);
  const c = closeReport(r);
  check('Close Report, the same: the report\'s 4 TDocs checked, the summary unchanged; NOT READY (03 revised, its revision not verified in that list)',
    [c.ready, c.summaryState, c.checked, c.otherMeetings, snapshot(r.body) === populated, c.revisions.map((x) => [x.tdoc, x.kind])], [false, 'unchanged', 4, 0, true, [[id(3), 'revision-not-verified']]]);
  check('the automatic sync: the summary of the report, unchanged', [r.exec(() => r.s.syncDispositionSummaryOnUpdate_(r.body)).state, snapshot(r.body) === populated], ['unchanged', true]);
  // Not every zero is a failure: a report without TDoc tables has nothing to summarise.
  const { sandbox: s } = loadCode();
  const empty = { getTables: () => [] };
  check('pure: a report without a TDoc table leaves nothing out, so a list with TDocs is no failure there', s.readReportDispositions_(empty, { scope: s.meetingTdocScope_([{ row: [id(1)], tdocCol: 0 }]) }).otherMeetings, []);
}

// ====================================================================== I
console.log('I. what changed in Code.js and template/ReportCreator.js');
{
  // The TDoc list identity (after T-2026.10.16) came later: it has its own ledger (tests/tdoc-list-identity.test.js); this one
  // is about Code.js without it.
  const FULL = fs.readFileSync(CODE_JS_PATH, 'utf8').replace(/\r/g, '');
  const withoutIdentity = codeWithoutListIdentity(FULL);
  check('the TDoc list identity is in Code.js exactly once, and can be taken out', withoutIdentity.problems, []);
  const CODE = withoutIdentity.code;
  const CREATOR = fs.readFileSync(path.join(ROOT, 'template', 'ReportCreator.js'), 'utf8').replace(/\r/g, '');
  const functionNames = (src) => (src.match(/^function\s+[A-Za-z0-9_$]+\s*\(/gm) || []).map((m) => m.replace(/^function\s+|\s*\($/g, ''));
  const functionSource = (src, name) => { const start = src.indexOf('\nfunction ' + name + '('); return start === -1 ? null : src.slice(start + 1, src.indexOf('\n}\n', start) + 2); };
  const view = codeWithoutDispositionSummary(FULL);
  const creatorView = creatorWithoutDispositionSummary(CREATOR);
  // Later changes (the meeting time zones, after T-2026.10.22) taken out, as for every earlier layer.
  const CREATOR_THEN = creatorWithoutMeetingTimeZones(CREATOR).code;
  check('every change is in Code.js and ReportCreator.js exactly once', view.problems.concat(creatorView.problems), []);
  const section = CODE.slice(CODE.indexOf(DISPOSITION_SECTION_START), CODE.indexOf(DISPOSITION_SECTION_END) + DISPOSITION_SECTION_END.length);
  check('the new functions are one section, in this order', functionNames(section), DISPOSITION_SECTION_FUNCTIONS);
  check('the section stands directly after the configuration guard', CODE.indexOf('// END OF CONFIGURATION GUARD\n// =========================================================\n\n' + DISPOSITION_SECTION_START) !== -1, true);
  check('it declares its constants and nothing else at top level', section.match(/^(?:const|let|var) [A-Za-z0-9_$]+/gm) || [],
    ['const DISPOSITION_SUMMARY_HEADING_', 'const DISPOSITION_SUMMARY_NOTE_', 'const DISPOSITION_SUMMARY_NONE_', 'const DISPOSITION_SUMMARY_TABLE_HEADER_', 'const DISPOSITION_SUMMARY_TABLE_WIDTHS_', 'const DISPOSITION_SUMMARY_MENU_HINT_',
      'const DISPOSITION_CLASSES_', 'const DISPOSITION_OF_STATUS_', 'const DISPOSITION_SUMMARY_EARLIER_NOTES_', 'const DISPOSITION_SUMMARY_EARLIER_TITLES_', 'const CLOSE_REPORT_LIST_LIMIT_',
      'const REVISION_CHECK_STATES_']);
  check('Code.js is version 2.26.0: the release of this feature, T-2026.10.16 (tests/helpers/before-structure-fix.js takes its header out with it)', (CODE.match(/^ \* Version: (\d+\.\d+\.\d+)/m) || [])[1], '2.26.0');
  let released = null;
  let releasedCreator = null;
  try {
    const show = (file) => execFileSync('git', ['show', 'template-release/T-2026.10.15:' + file], { cwd: ROOT, maxBuffer: 64 * 1024 * 1024, stdio: ['ignore', 'pipe', 'ignore'] }).toString('utf8').replace(/\r/g, '');
    released = show('Code.js');
    releasedCreator = show('template/ReportCreator.js');
  } catch (e) {
    released = null;
  }
  if (released === null) {
    console.log('  note: template-release/T-2026.10.15 is not available in this checkout; the comparison with it is skipped.');
  } else {
    check('without it, Code.js is the Code.js of T-2026.10.15, byte for byte', view.code === released, true);
    check('without its two menu items, ReportCreator.js is the one of T-2026.10.15, byte for byte', creatorView.code === releasedCreator, true);
    check('the released functions of Code.js that changed are these six', functionNames(released).filter((name, i, list) => list.indexOf(name) === i).filter((name) => functionSource(CODE, name) !== functionSource(released, name)),
      DISPOSITION_CHANGED_FUNCTIONS.slice().sort((a, b) => CODE.indexOf('\nfunction ' + a + '(') - CODE.indexOf('\nfunction ' + b + '(')));
    check('the new functions are those of the section; none was removed', [functionNames(CODE).filter((name) => functionNames(released).indexOf(name) === -1).sort(), functionNames(released).filter((name) => functionNames(CODE).indexOf(name) === -1)],
      [DISPOSITION_SECTION_FUNCTIONS.slice().sort(), []]);
    check('the one function of ReportCreator.js that changed is the report menu', functionNames(releasedCreator).filter((name) => functionSource(CREATOR_THEN, name) !== functionSource(releasedCreator, name)), DISPOSITION_CREATOR_CHANGED_FUNCTIONS);
    check('HyperLink.js and the manifest are the released files', ['HyperLink.js', 'appsscript.json'].filter((file) => fs.readFileSync(path.join(ROOT, file), 'utf8').replace(/\r/g, '') !==
      execFileSync('git', ['show', 'template-release/T-2026.10.15:' + file], { cwd: ROOT, maxBuffer: 64 * 1024 * 1024, stdio: ['ignore', 'pipe', 'ignore'] }).toString('utf8').replace(/\r/g, '')), []);
  }
  // T-2026.10.17 candidate: the TDocs of the configured meeting only. Against T-2026.10.16, the one released function outside the
  // section that changed is continuousUpdateCore_ (it hands the TDoc list it has read to the summary); the rest is in the section.
  let released16 = null;
  try {
    released16 = execFileSync('git', ['show', 'template-release/T-2026.10.16:Code.js'], { cwd: ROOT, maxBuffer: 64 * 1024 * 1024, stdio: ['ignore', 'pipe', 'ignore'] }).toString('utf8').replace(/\r/g, '');
  } catch (e) {
    released16 = null;
  }
  if (released16 === null) {
    console.log('  note: template-release/T-2026.10.16 is not available in this checkout; the comparison with it is skipped.');
  } else {
    const section16 = released16.slice(released16.indexOf(DISPOSITION_SECTION_START), released16.indexOf(DISPOSITION_SECTION_END) + DISPOSITION_SECTION_END.length);
    check('against T-2026.10.16: outside the section only continuousUpdateCore_ changed; meetingTdocScope_, readMeetingTdocScope_ and otherMeetingsText_ are new; none removed',
      [functionNames(released16).filter((name, i, list) => list.indexOf(name) === i && functionNames(section16).indexOf(name) === -1).filter((name) => functionSource(CODE, name) !== functionSource(released16, name)),
        functionNames(CODE).filter((name) => functionNames(released16).indexOf(name) === -1).sort(), functionNames(released16).filter((name) => functionNames(CODE).indexOf(name) === -1)],
      [['continuousUpdateCore_'], ['meetingTdocScope_', 'otherMeetingsText_', 'readMeetingTdocScope_'], []]);
    check('against T-2026.10.16: outside the section and continuousUpdateCore_, Code.js is byte for byte the release',
      CODE.replace(section, '').replace(functionSource(CODE, 'continuousUpdateCore_'), '') === released16.replace(section16, '').replace(functionSource(released16, 'continuousUpdateCore_'), ''), true);
  }
}

// ====================================================================== V
console.log('V. T-2026.10.33: blocking issues, warnings and information (docs/CLOSE_REPORT_VALIDATION.md)');
{
  const ledger = require('./helpers/before-structure-fix.js');
  // Issue #28 A came after: this part is about T-2026.10.33 and .34, so it reads the Code.js of T-2026.10.34 (the newer layer taken out).
  const FULL = ledger.codeWithoutIssue28A(fs.readFileSync(CODE_JS_PATH, 'utf8').replace(/\r/g, '')).code;
  const PREVIOUS = ledger.codeWithoutCloseReportValidation(FULL).code;
  const dialog = (r) => r.ui.dialogs[r.ui.dialogs.length - 1] || ['', ''];
  // The lines of one part of the dialog's text: from its heading to the next part (or the closing note).
  const part = (text, name) => { const lines = text.split('\n'); const at = lines.findIndex((l) => l.indexOf(name + ' (') === 0); if (at === -1) return null;
    const end = lines.findIndex((l, i) => i > at && /^(BLOCKING ISSUES|WARNINGS|INFORMATION) \(|^Nothing was changed/.test(l)); return lines.slice(at, end === -1 ? lines.length : end); };
  const tdocsIn = (lines) => (lines || []).filter((l) => /^• /.test(l)).map((l) => l.split(' | ')[0].slice(2));
  const NOTE_READY = 'Nothing was changed but the Disposition Summary. The report can be closed: the warnings above need no correction in the report; follow them up in 3GU.';
  const NOTE_NOT_READY = 'Nothing was changed but the Disposition Summary. Correct the TDocs above and run Close Report again.';
  // The scenarios, each on its own report (code: another Code.js, to compare with T-2026.10.32).
  const undisposed = (code) => built([t(1, '4.3'), t(2, '4.3')], { 1: 'agreed', 2: 'available' }, code ? { code: code } : {});
  const notUploaded = (code) => built([t(1, '4.3', 'revised', { revisedTo: id(2) }), t(2, '4.3', 'reserved', { uploaded: false })], { 1: 'revised', 2: 'noted' }, code ? { code: code } : {});
  const notVerified = (code) => { const r = built([t(1, '4.3', 'revised', { revisedTo: id(2) }), t(2, '4.3')], { 1: 'revised', 2: 'agreed' }, code ? { code: code } : {}); r.tdocs = r.tdocs.filter((x) => x.id !== id(2)); return r; };
  const plenary = (code) => built([t(1, '4.3'), t(2, '4.3')], { 1: 'agreed', 2: 'Plenary' }, code ? { code: code } : {});
  const mixed = (code) => {
    const r = built([t(1, '4.3'), t(2, '4.3', 'revised', { revisedTo: id(3) }), t(3, '4.3', 'reserved', { uploaded: false }), t(4, '4.4'), t(5, '4.4', 'revised', { revisedTo: id(6) }), t(6, '4.4')],
      { 1: 'available', 2: 'revised', 3: 'noted', 4: 'Plenary', 5: 'revised', 6: 'agreed' }, code ? { code: code } : {});
    r.tdocs = r.tdocs.filter((x) => x.id !== id(6));
    return r;
  };

  // 1. A TDoc not yet disposed blocks.
  const u = undisposed();
  const ur = closeReport(u);
  const ut = lastAlert(u)[1];
  check('a TDoc not yet disposed blocks: NOT ready, one blocking issue, listed under Blocking issues, no warnings',
    [ur.ready, dialog(u)[0], ur.blocking, ur.warnings, ur.information, tdocsIn(part(ut, 'BLOCKING ISSUES')), part(ut, 'WARNINGS'), ut.split('\n').slice(-1)[0]],
    [false, 'Report NOT ready to close', 1, 0, 0, [id(2)], null, NOTE_NOT_READY]);

  // 2. A reserved revision not uploaded alone does not block.
  const nu = notUploaded();
  const nur = closeReport(nu);
  const nut = lastAlert(nu)[1];
  check('a reserved revision not yet uploaded alone: ready, a warning, nothing blocking', [nur.ready, dialog(nu)[0], nur.blocking, nur.warnings, nur.warningRevisions.map((x) => [x.tdoc, x.revision, x.kind])],
    [true, 'Report ready to close', 0, 1, [[id(1), id(2), 'revision-not-uploaded']]]);
  check('the warning keeps its table: the TDoc, its revision, the 3GU state and the action', [part(nut, 'WARNINGS')[0], part(nut, 'WARNINGS').filter((l) => /^(REVISION|• |   → )/.test(l)),
    nut.split('\n').slice(-1)[0]],
    ['WARNINGS (1) -- they do not keep the report from closing:', ['REVISION RESERVED BUT NOT UPLOADED IN 3GU (1) -- Original TDoc | Revision | Source | Report state | 3GU state:',
      '• ' + id(1) + ' | ' + id(2) + ' | ExampleCorp | revised | revised, revised to ' + id(2) + ' (reserved, not uploaded)', '   → Author needs to upload the reserved revision in 3GU.'], NOTE_READY]);
  check('(before T-2026.10.33 the same report was NOT ready)', closeReport(notUploaded(PREVIOUS)).ready, false);

  // 3. A revision not verified alone does not block; the Plenary agenda is named, never claimed as checked.
  const nv = notVerified();
  const nvr = closeReport(nv);
  const nvt = lastAlert(nv)[1];
  const nvh = dialog(nv)[1];
  check('a revision that cannot be verified alone: ready, a warning, nothing blocking', [nvr.ready, nvr.blocking, nvr.warnings, nvr.warningRevisions.map((x) => [x.tdoc, x.revision, x.kind])],
    [true, 0, 1, [[id(1), id(2), 'revision-not-verified']]]);
  check('it says the revision may be on the Plenary agenda and that the agenda was not checked -- never that it was verified there',
    [/It may be on the Plenary agenda instead -- Close Report did not check the Plenary agenda\./.test(nvt), /It may be on the Plenary agenda instead -- Close Report did not check the Plenary agenda\./.test(nvh),
      /(verified|found|confirmed) (on|in) the Plenary agenda/i.test(nvt + nvh)], [true, true, false]);
  check('(before T-2026.10.33 the same report was NOT ready)', closeReport(notVerified(PREVIOUS)).ready, false);

  // 4. Routing to the plenary alone does not block.
  const p = plenary();
  const pr = closeReport(p);
  const pt = lastAlert(p)[1];
  check('a TDoc routed to the plenary (Status "Plenary") alone: ready, information, nothing blocking', [pr.ready, dialog(p)[0], pr.blocking, pr.information, pr.plenaryRouted.map((x) => [x.tdoc, x.status, x.routing, x.undisposed])],
    [true, 'Report ready to close', 0, 1, [[id(2), 'Plenary', 'Status "Plenary"', false]]]);
  check('listed under Information, with title, source and status', part(pt, 'INFORMATION').filter((l) => /^(HANDED|• )/.test(l)),
    ['HANDED TO PLENARY (1) -- TDoc | Title | Source | Status | Routing:', '• ' + id(2) + ' | Synthetic title of ' + id(2) + ' | ExampleCorp | Plenary | Status "Plenary"']);
  check('the Disposition Summary is as before: it still lists it under "Documents Not Yet Disposed"; its status is not changed', [summaryOf(p.body)[2][0], p.shown(id(2))], [TITLES[2] + ' (1)', 'dropdown:Plenary']);
  check('(before T-2026.10.33 the same report was NOT ready)', closeReport(plenary(PREVIOUS)).ready, false);

  // 5. Mixed: each finding in its own part, and only the blocking one decides.
  const m = mixed();
  const mr = closeReport(m);
  const mt = lastAlert(m)[1];
  const mh = dialog(m)[1];
  check('mixed: NOT ready; 1 blocking, 2 warnings, 1 information', [mr.ready, mr.blocking, mr.warnings, mr.information, mt.split('\n').filter((l) => /^Blocking issues: /.test(l))],
    [false, 1, 2, 1, ['Blocking issues: 1. Warnings: 2. Information: 1.']]);
  check('each TDoc in its own part only: blocking ' + id(1) + ', warnings ' + id(2) + ' and ' + id(5) + ', information ' + id(4),
    [tdocsIn(part(mt, 'BLOCKING ISSUES')), tdocsIn(part(mt, 'WARNINGS')), tdocsIn(part(mt, 'INFORMATION'))], [[id(1)], [id(2), id(5)], [id(4)]]);
  check('the page: Blocking issues, Warnings, Information, in this order, each with its count', ['Blocking issues (1)', 'Warnings (2)', 'Information (1)'].map((x) => mh.indexOf(x))
    .every((at, i, all) => at !== -1 && (i === 0 || at > all[i - 1])), true);
  check('"NOT ready to close" only with a blocking issue: title and first line', [dialog(m)[0], mt.split('\n')[0], dialog(nv)[0], nvt.split('\n')[0]],
    ['Report NOT ready to close', 'Report NOT READY TO CLOSE.', 'Report ready to close', 'Report ready to close.']);

  // 5b. The counts: the Disposition Summary's "not yet disposed" against what blocks.
  const countLine = (text) => text.split('\n').find((l) => / not yet disposed/.test(l) && !/^NOT YET/.test(l));
  check('counts, mixed: the summary\'s 2 not yet disposed, of which 1 blocks and 1 has Status "Plenary"; the result says both',
    [countLine(mt), mr.counts.UNRESOLVED, mr.undisposedTotal, mr.unresolved.length, mr.undisposedPlenaryStatus, summaryOf(m.body)[2][0]],
    ['2 not yet disposed in the Disposition Summary: 1 blocking, 1 handed to the plenary (1 with Status "Plenary"): information, not blocking.', 2, 2, 1, 1, TITLES[2] + ' (2)']);
  check('counts, the same line on the page', mh.indexOf('<li>2 not yet disposed in the Disposition Summary: 1 blocking, 1 handed to the plenary (1 with Status &quot;Plenary&quot;): information, not blocking.</li>') !== -1, true);
  check('counts, Status "Plenary" only: the summary\'s 1 not yet disposed, 0 blocking -- and ready', [countLine(pt), pr.ready, summaryOf(p.body)[2][0]],
    ['1 not yet disposed in the Disposition Summary: 0 blocking, 1 handed to the plenary (1 with Status "Plenary"): information, not blocking.', true, TITLES[2] + ' (1)']);
  check('counts, no Status "Plenary": the line reads as before (every one of them blocks)', [countLine(ut), ur.undisposedTotal, ur.unresolved.length, ur.undisposedPlenaryStatus], ['1 not yet disposed.', 1, 1, 0]);
  {
    const { sandbox: s } = loadCode();
    const e = (n, status) => ({ tdoc: id(n), title: 'T' + n, source: 'ExampleCorp', status: status, label: status.toLowerCase(), conflict: false, known: true });
    const yesUndisposed = s.classifyCloseReportFindings_({ ready: false, checked: 1, counts: { UNRESOLVED: 1 }, unresolved: [e(1, 'available')], revisions: [], problems: [], summaryState: 'unchanged', externalVerified: true },
      { read: { entries: [e(1, 'available')] } }, { enabled: true, ok: true, yes: { [id(1)]: true } });
    check('counts, Plenary "☑ Yes" and not disposed: it blocks and is counted as blocking (routing is not subtracted)',
      [s.formatCloseReportResult_(yesUndisposed).split('\n').find((l) => / not yet disposed/.test(l)), yesUndisposed.undisposedPlenaryStatus, yesUndisposed.ready], ['1 not yet disposed.', 0, false]);
  }

  // 6. Closing with warnings: they stay, and nothing in the report needs correcting.
  const w = notVerified();
  const w1 = closeReport(w);
  const docAfter1 = snapshot(w.body);
  const shown1 = shownAll(w);
  const w2 = closeReport(w);
  check('closing with warnings: the second run gives the same result, the warnings kept in it and in the dialog, the document unchanged',
    [w2.ready, JSON.stringify(w2.warningRevisions) === JSON.stringify(w1.warningRevisions), dialog(w)[1].indexOf('<td>' + id(1) + '</td>') !== -1, snapshot(w.body) === docAfter1, shownAll(w).join() === shown1.join()],
    [true, true, true, true, true]);
  check('the closing note says the warnings need no correction in the report', lastAlert(w)[1].split('\n').slice(-1)[0], NOTE_READY);

  // 7. Everything else as before: the summary, the statuses, the document, the counts, the findings themselves, the log.
  const now = mixed(FULL); // Issue #28 A: the T-2026.10.34 code (this part is about T-2026.10.33 and .34)
  const before = mixed(PREVIOUS);
  const rn = closeReport(now);
  const rb = closeReport(before);
  check('the same report, with T-2026.10.32: the same Disposition Summary, document, statuses, counts and findings -- only blocking/warning/information is new',
    [JSON.stringify(summaryOf(now.body)) === JSON.stringify(summaryOf(before.body)), snapshot(now.body) === snapshot(before.body), shownAll(now).join() === shownAll(before).join(),
      JSON.stringify(rn.counts) === JSON.stringify(rb.counts), JSON.stringify(rn.revisions) === JSON.stringify(rb.revisions), rn.summaryState === rb.summaryState, rn.externalVerified === rb.externalVerified],
    [true, true, true, true, true, true, true]);
  // The log line keeps its text: its count of TDocs not yet disposed is the summary's (2 here), as with T-2026.10.32.
  const logLine = (r) => r.logs.filter((l) => /^Close Report: /.test(l)).slice(-1)[0] || '';
  check('the log line of Close Report: the same text as with T-2026.10.32 (the summary\'s 2 not yet disposed)',
    [/^Close Report: NOT ready to close -- 6 TDocs, 2 not yet disposed, /.test(logLine(now)), logLine(now) === logLine(before)], [true, true]);
  const noList = undisposed();
  noList.tdocs = [];
  const nl = closeReport(noList);
  check('a check that could not be made still blocks: the TDoc list not read -- NOT ready, under Blocking issues', [nl.ready, nl.externalVerified, /^⚠️ External verification could not be completed/m.test(part(lastAlert(noList)[1], 'BLOCKING ISSUES').join('\n'))],
    [false, false, true]);

  // 8. Goes to Plenary: "☑ Yes" is information; a TDoc with it and no disposition blocks for that alone.
  {
    const { sandbox: s } = loadCode();
    const e = (n, status, label) => ({ tdoc: id(n), title: 'T' + n, source: 'ExampleCorp', status: status, label: label || status.toLowerCase(), conflict: false, known: true });
    const base = () => ({ ready: false, checked: 3, counts: {}, unresolved: [e(2, 'available')], revisions: [], problems: [], summaryState: 'unchanged', otherMeetings: 0, externalVerified: true });
    // The summary's read of a report with Goes to Plenary has each TDoc's choice (plenary: true for "☑ Yes").
    const yes = (x) => Object.assign(x, { plenary: true });
    const summary = { read: { entries: [yes(e(1, 'agreed')), yes(e(2, 'available')), e(3, 'noted')] } };
    const c1 = s.classifyCloseReportFindings_(base(), summary);
    check('Goes to Plenary "☑ Yes": information for both; the one not yet disposed blocks for its status alone',
      [c1.ready, c1.unresolved.map((x) => x.tdoc), c1.plenaryRouted.map((x) => [x.tdoc, x.routing, x.undisposed])],
      [false, [id(2)], [[id(1), 'Goes to Plenary: ☑ Yes', false], [id(2), 'Goes to Plenary: ☑ Yes', true]]]);
    const c2 = s.classifyCloseReportFindings_(Object.assign(base(), { unresolved: [] }), { read: { entries: [yes(e(1, 'agreed')), e(3, 'noted')] } });
    check('routed by "☑ Yes" and disposed: ready', [c2.ready, c2.blocking, c2.information], [true, 0, 1]);
    const both = Object.assign(e(4, 'Plenary'), { plenary: true });
    const c3 = s.classifyCloseReportFindings_(Object.assign(base(), { unresolved: [both] }), { read: { entries: [both] } });
    check('Status "Plenary" and "☑ Yes" on one TDoc: listed once, with both routings, not blocking', [c3.ready, c3.plenaryRouted.map((x) => [x.tdoc, x.routing, x.undisposed])],
      [true, [[id(4), 'Status "Plenary"; Goes to Plenary: ☑ Yes', false]]]);
    let reads = 0;
    s.plenarySnapshot_ = () => { reads++; return null; };
    s.statusDocsGet_ = () => { reads++; return null; };
    s.classifyCloseReportFindings_(base(), summary);
    check('no read of its own: the choices come from the summary\'s read only', reads, 0);
    // A result classified only for its dialog (no summary): a TDoc with Status "Plenary" is still shown, under Information.
    const view = s.formatCloseReportResult_({ ready: true, checked: 1, counts: { UNRESOLVED: 1 }, unresolved: [e(5, 'Plenary')], revisions: [], problems: [], summaryState: 'unchanged', externalVerified: true });
    check('a result without its summary: the TDoc with Status "Plenary" is under Information, not lost', [/^HANDED TO PLENARY \(1\)/m.test(view), view.indexOf('• ' + id(5) + ' |') !== -1], [true, true]);
  }

  // 8b. Revision findings at the level of the TDoc list; escaping in the new parts.
  {
    const { sandbox: s } = loadCode();
    const rev = (n, kind, reason, extra) => Object.assign({ tdoc: id(n), title: 'T' + n, source: 'ExampleCorp', revision: id(n + 50), reportStatus: 'revised', kind: kind,
      label: kind, action: 'Check the TDoc and its revision in 3GU.', state3gu: 'x', reason: reason }, extra || {});
    const base = (revisions, extra) => Object.assign({ ready: false, checked: 2, counts: {}, unresolved: [], revisions: revisions, problems: [], summaryState: 'unchanged', externalVerified: true }, extra || {});
    const noColumn = s.classifyCloseReportFindings_(base([rev(1, 'revision-not-verified', 'the TDoc list has no "Revised to" column')]), null);
    const noColumnText = s.formatCloseReportResult_(noColumn);
    check('a TDoc list without "Revised to": a blocking issue (no revision could be checked), the revision listed under Warnings, without the Plenary agenda note',
      [noColumn.ready, noColumn.blocking, /^⚠️ External verification incomplete: the TDoc list of this meeting has no "Revised to" column/m.test(noColumnText),
        /1 of these revisions was not checked at all, because of the TDoc list itself \(see Blocking issues\)\./.test(noColumnText), /Plenary agenda/.test(noColumnText)], [false, 1, true, true, false]);
    // End to end: the real 3GU check on a list without "Revised to" (its reason text and the classification stay in step).
    const listRow = (n, status) => ({ row: [id(n), status, ''], tdocCol: 0, statusCol: 1, revisedToCol: -1 });
    const realFindings = s.checkRevisionsIn3gu_([{ tdoc: id(1), title: 'T1', source: 'ExampleCorp', status: 'revised', label: 'revised', conflict: false, revisionIds: [] }], [listRow(1, 'available')], '');
    const real = s.classifyCloseReportFindings_(base(realFindings), null);
    check('end to end: checkRevisionsIn3gu_ on a list without "Revised to", then the classification: NOT ready, the list problem blocking',
      [realFindings.map((x) => [x.kind, x.reason]), real.ready, real.blocking, real.problems.length], [[['revision-not-verified', 'the TDoc list has no "Revised to" column']], false, 1, 1]);
    const links = s.classifyCloseReportFindings_(base([rev(1, 'revision-not-verified', 'the links of the TDoc list could not be read')]), null);
    const linksText = s.formatCloseReportResult_(links);
    check('links of the list not readable (reserved, upload unknown): a warning, ready; no "not checked at all", no Blocking issues, no Plenary agenda note',
      [links.ready, links.blocking, /not checked at all|see Blocking issues/.test(linksText), /^BLOCKING ISSUES/m.test(linksText), /Plenary agenda/.test(linksText), /The links of the TDoc list could not be read\./.test(linksText)],
      [true, 0, false, false, false, true]);
    const notRead = s.classifyCloseReportFindings_(base([rev(1, 'revision-not-verified', 'the TDoc list could not be read')], { externalVerified: false, problems: ['External verification could not be completed: x.'] }), null);
    check('the TDoc list not read: blocking; its revisions "not checked at all", no Plenary agenda note', [notRead.ready, /not checked at all/.test(s.formatCloseReportResult_(notRead)), /Plenary agenda/.test(s.formatCloseReportResult_(notRead))], [false, true, false]);
    const one = s.classifyCloseReportFindings_(base([rev(1, 'revision-not-verified', 'the revision ' + id(51) + ' is not in the TDoc list')]), null);
    check('one revision not in the list (the list itself fine): a warning with the Plenary agenda note, ready', [one.ready, /It may be on the Plenary agenda instead/.test(s.formatCloseReportResult_(one)), /not checked at all/.test(s.formatCloseReportResult_(one))], [true, true, false]);
    const reserved = s.classifyCloseReportFindings_(base([rev(2, 'revision-not-reserved', '')]), null);
    const reservedText = s.formatCloseReportResult_(reserved);
    check('a revision not reserved: under Blocking issues, NOT ready', [reserved.ready, reserved.blocking, reservedText.indexOf('BLOCKING ISSUES (1)') !== -1 && reservedText.indexOf('BLOCKING ISSUES (1)') < reservedText.indexOf('• ' + id(2) + ' |'), /^WARNINGS/m.test(reservedText)],
      [false, 1, true, false]);
    const hostile = '<script>alert(1)</script>';
    const page = s.closeReportResultHtml_(s.classifyCloseReportFindings_(base([rev(3, 'revision-not-uploaded', hostile, { source: hostile })], { unresolved: [] }),
      { read: { entries: [{ tdoc: id(4), title: hostile, source: hostile, status: 'Plenary', label: 'plenary', conflict: false, known: true }] } }));
    check('text of the report is escaped in the Warnings and Information tables', [page.indexOf(hostile) === -1, page.indexOf('&lt;script&gt;alert(1)&lt;/script&gt;') !== -1], [true, true]);
  }

  // 9. What changed in Code.js, and nothing else.
  const view = ledger.codeWithoutCloseReportValidation(FULL);
  check('every change is in Code.js exactly once', view.problems, []);
  const names = (src) => (src.match(/^function ([A-Za-z0-9_$]+)\(/gm) || []).map((l) => l.slice(9, -1));
  const bodyOf = (src, name) => { const at = src.indexOf('\nfunction ' + name + '('); return at === -1 ? null : src.slice(at, src.indexOf('\n}\n', at)); };
  // T-2026.10.34 came after: the section as T-2026.10.33 had it.
  const L33 = ledger.codeWithoutHandedToPlenary(FULL).code;
  const sectionText = L33.slice(L33.indexOf(ledger.CLOSE_VALIDATION_SECTION_START), L33.indexOf(ledger.CLOSE_VALIDATION_SECTION_END) + ledger.CLOSE_VALIDATION_SECTION_END.length);
  check('the section: these functions, in this order', names(sectionText), ledger.CLOSE_VALIDATION_SECTION_FUNCTIONS);
  check('the released functions it changed: closeReportCore_ (one line) and the two formatters (delegating)', names(view.code).filter((n) => bodyOf(FULL, n) !== bodyOf(view.code, n)).sort(), ledger.CLOSE_VALIDATION_CHANGED_FUNCTIONS.slice().sort());
  check('closeReport() itself -- the lock, the summary, the landscape step, the log, the dialog -- is unchanged', bodyOf(FULL, 'closeReport'), bodyOf(view.code, 'closeReport'));
  let released = null;
  try { released = execFileSync('git', ['show', '144b6f8:Code.js'], { cwd: ROOT, maxBuffer: 64 * 1024 * 1024, stdio: ['ignore', 'pipe', 'ignore'] }).toString('utf8').replace(/\r/g, ''); } catch (err) { released = null; }
  if (released === null) console.log('  note: commit 144b6f8 (T-2026.10.32) is not available; the byte-for-byte comparison is skipped.');
  else check('without it, Code.js is that of T-2026.10.32 (144b6f8), byte for byte', view.code === released, true);
}

// ====================================================================== W
console.log('W. T-2026.10.34: a TDoc handed to the plenary by "☑ Yes" does not block (docs/CLOSE_REPORT_VALIDATION.md)');
{
  const { sandbox: s } = loadCode();
  // Entries as the summary's read of a report with Goes to Plenary gives them (plenary: true for "☑ Yes", false for "☐ No").
  const e = (n, status, plenary, extra) => Object.assign({ tdoc: id(n), title: 'T' + n, source: 'ExampleCorp', status: status, label: s.classifyTdocDisposition_(status).label,
    conflict: false, known: s.classifyTdocDisposition_(status).known, disposition: s.classifyTdocDisposition_(status).disposition, plenary: plenary }, extra || {});
  const run = (entries) => {
    const unresolved = entries.filter((x) => x.conflict || x.disposition === 'UNRESOLVED');
    const result = { ready: false, checked: entries.length, counts: { UNRESOLVED: unresolved.length }, unresolved: unresolved.slice(), revisions: [], problems: [], summaryState: 'unchanged', otherMeetings: 0, externalVerified: true };
    const before = JSON.stringify(entries);
    const c = s.classifyCloseReportFindings_(result, { read: { entries: entries } });
    c.entriesUnchanged = JSON.stringify(entries) === before;
    return c;
  };
  const handed = (c) => c.plenaryRouted.map((p) => [p.tdoc, p.routing, p.undisposed]);

  // Routed Available, Parked and Reserved: Information (Handed to Plenary), not blocking.
  ['available', 'parked', 'reserved'].forEach((status, k) => {
    const c = run([e(1, 'agreed', false), e(2 + k, status, true)]);
    check('"☑ Yes" and Status ' + status + ': not blocking, handed to the plenary, ready', [c.ready, c.blocking, c.unresolved.length, handed(c), c.undisposedHanded, c.undisposedPlenaryYes],
      [true, 0, 0, [[id(2 + k), 'Goes to Plenary: ☑ Yes', false]], 1, 1]);
  });
  // "☑ Yes" with another open status still blocks, for that status.
  [['postponed', {}], ['other', {}], ['agreed, see minutes', {}], ['available', { conflict: true, label: '', status: 'available / agreed' }]].forEach(([status, extra], k) => {
    const c = run([e(10 + k, status, true, extra)]);
    check('"☑ Yes" and Status ' + (extra.conflict ? 'that the tables disagree on' : status) + ': still blocking (for its status), and listed under Handed to Plenary as also not yet disposed',
      [c.ready, c.unresolved.map((x) => x.tdoc), handed(c)], [false, [id(10 + k)], [[id(10 + k), 'Goes to Plenary: ☑ Yes', true]]]);
  });
  // Not routed: blocking, whatever the report.
  ['available', 'parked', 'reserved'].forEach((status) => {
    const c = run([e(20, status, false)]);
    check('"☐ No" and Status ' + status + ': blocking', [c.ready, c.unresolved.map((x) => x.tdoc), c.plenaryRouted.length], [false, [id(20)], 0]);
  });
  // Mixed: the count line, the three kinds, nothing changed.
  const mixedEntries = [e(30, 'agreed', true), e(31, 'available', true), e(32, 'parked', true), e(33, 'Plenary', false), e(34, 'reserved', false), e(35, 'postponed', true), e(36, 'noted', false)];
  const m = run(mixedEntries);
  const mt = s.formatCloseReportResult_(m);
  check('mixed: blocking only the unrouted Reserved and the routed Postponed; five handed to the plenary (one also not yet disposed: Postponed)',
    [m.ready, m.unresolved.map((x) => x.tdoc), handed(m).map((x) => x[0]), handed(m).filter((x) => x[2]).map((x) => x[0]), m.undisposedTotal, m.undisposedHanded, m.undisposedPlenaryStatus, m.undisposedPlenaryYes],
    [false, [id(34), id(35)], [id(30), id(31), id(32), id(33), id(35)], [id(35)], 5, 3, 1, 2]);
  check('mixed: the count line says how many block and how the others were handed',
    mt.split('\n').find((l) => / not yet disposed/.test(l) && !/^NOT YET/.test(l)),
    '5 not yet disposed in the Disposition Summary: 2 blocking, 3 handed to the plenary (1 with Status "Plenary", 2 with Goes to Plenary "☑ Yes"): information, not blocking.');
  check('mixed: the parts -- NOT YET DISPOSED lists only the blocking ones; HANDED TO PLENARY under Information', [/^NOT YET DISPOSED \(2\)/m.test(mt), /^HANDED TO PLENARY \(5\)/m.test(mt), mt.split('\n')[0]],
    [true, true, 'Report NOT READY TO CLOSE.']);
  check('never changes what it reads: the entries (statuses, Plenary choices) are as they were', m.entriesUnchanged, true);
  const page = s.closeReportResultHtml_(m);
  check('the page: "Handed to Plenary (5)" under Information', page.indexOf('<h4>Handed to Plenary (5)</h4>') > page.indexOf('Information ('), true);

  // A legacy report (no Goes to Plenary): its entries have no Plenary choice -- Available blocks, Status "Plenary" is information.
  const legacy = run([e(40, 'available', undefined), e(41, 'Plenary', undefined)]);
  check('a report without Goes to Plenary: Available blocks; Status "Plenary" handed', [legacy.ready, legacy.unresolved.map((x) => x.tdoc), handed(legacy)], [false, [id(40)], [[id(41), 'Status "Plenary"', false]]]);
  const real = built([t(1, '4.3'), t(2, '4.3'), t(3, '4.3')], { 1: 'available', 2: 'parked', 3: 'reserved' });
  const rr = closeReport(real);
  check('the same with a real report without Goes to Plenary: Available, Parked and Reserved all block (there is no "☑ Yes")', [rr.ready, rr.unresolved.map((x) => x.tdoc), rr.plenaryRouted.length], [false, [id(1), id(2), id(3)], 0]);

  // The Undisposed Documents section keeps its own rule: Plenary No or blank only (a TDoc with "☑ Yes" is not in it), unchanged.
  check('the Undisposed Documents section is unchanged: "☑ Yes" and Available is not in it, "☐ No" and Available is', [s.isUndisposedEntry_(e(50, 'available', true)), s.isUndisposedEntry_(e(51, 'available', false))], [false, true]);

  // The ledger: what T-2026.10.34 changed, and nothing else.
  const ledger = require('./helpers/before-structure-fix.js');
  // Issue #28 A came after: this part is about T-2026.10.34, so it reads its Code.js (the newer layer taken out).
  const FULL = ledger.codeWithoutIssue28A(fs.readFileSync(CODE_JS_PATH, 'utf8').replace(/\r/g, '')).code;
  const view = ledger.codeWithoutHandedToPlenary(FULL);
  const names = (src) => (src.match(/^function ([A-Za-z0-9_$]+)\(/gm) || []).map((l) => l.slice(9, -1));
  const bodyOf = (src, name) => { const at = src.indexOf('\nfunction ' + name + '('); return at === -1 ? null : src.slice(at, src.indexOf('\n}\n', at)); };
  check('every change is in Code.js exactly once', view.problems, []);
  check('the functions it added and changed: all in the Close Report validation section', [names(FULL).filter((n) => names(view.code).indexOf(n) === -1).sort(), names(view.code).filter((n) => bodyOf(FULL, n) !== bodyOf(view.code, n)).sort()],
    [ledger.HANDED_TO_PLENARY_NEW_FUNCTIONS.slice().sort(), ledger.HANDED_TO_PLENARY_CHANGED_FUNCTIONS.slice().sort()]);
  let released = null;
  try { released = execFileSync('git', ['show', 'b7299c1:Code.js'], { cwd: ROOT, maxBuffer: 64 * 1024 * 1024, stdio: ['ignore', 'pipe', 'ignore'] }).toString('utf8').replace(/\r/g, ''); } catch (err) { released = null; }
  if (released === null) console.log('  note: commit b7299c1 (T-2026.10.33) is not available; the byte-for-byte comparison is skipped.');
  else check('without it, Code.js is that of T-2026.10.33 (b7299c1), byte for byte', view.code === released, true);
}

// ====================================================================== X
console.log('X. issue #28 A, after the seventh real-document run (2026-11-27): the summary within the update\'s time');
{
  const tdocs = [t(1, '4.3'), t(2, '4.3'), t(3, '4.4'), t(4, '4.5'), t(5, '5')];
  const r = built(tdocs, { 1: 'agreed', 2: 'noted', 3: 'parked', 5: 'endorsed' });
  // Typed by hand: Minutes and a Disposition in a TDoc table.
  r.user(() => {
    const table = r.table(id(2));
    for (let i = 0; i < table.getNumRows(); i++) {
      if (table.getRow(i).getCell(0).getText() === 'Minutes') table.getRow(i).getCell(1).setText('Presented by ExampleCorp; noted.');
      if (table.getRow(i).getCell(0).getText() === 'Disposition') table.getRow(i).getCell(1).setText('Discussed on Tuesday');
    }
  });
  updateSummary(r);
  // The update's clock (updateBudgetNow_): 0 at its start; after the collector (the last stage before the late ones) it is `at`.
  let clock = 0;
  let at = 0;
  r.s.updateBudgetNow_ = () => clock;
  const realCollector = r.s.collectorUpdate_;
  r.s.collectorUpdate_ = function () { const out = realCollector.apply(this, arguments); clock = at; return out; };
  let reads = 0;
  const realRead = r.s.readReportDispositions_;
  r.s.readReportDispositions_ = function () { reads++; return realRead.apply(this, arguments); };
  const updateAt = (ms) => { clock = 0; at = ms; reads = 0; return r.update(); };
  const typedOf = () => [r.field(id(2), 'Minutes'), r.field(id(2), 'Disposition')];
  const typed = typedOf();
  const tdocLinks = () => JSON.parse(snapshot(r.body)).filter((e) => e[0] === 'T' && e[1][0].length === 2 && e[1][0][0][0] === 'TDoc').map((e) => e[1].map((row) => row.map((cell) => cell[2])));
  const linksBefore = tdocLinks();
  check('(the report has links in its TDoc tables)', linksBefore.length === 5 && linksBefore.every((rows) => rows.some((row) => row.some((l) => l !== ''))), true);

  // A decision changes; the next update has run past 170 s when it reaches the summary.
  decide(r, { 3: 'agreed' });
  const before = snapshot(r.body);
  const summaryBefore = JSON.stringify(summaryOf(r.body));
  const statuses = shownAll(r);
  const late = updateAt(170001);
  check('170.001 s into the update: the summary is left to the next update; the update says it is in part, not failed',
    [late.success, late.dispositionSummary, late.incomplete], [true, 'deferred', ['Disposition Summary']]);
  check('... nothing of the report changed: the summary as it was (03 still parked in it), the document identical element for element, no read of the TDoc tables for it',
    [JSON.stringify(summaryOf(r.body)) === summaryBefore, snapshot(r.body) === before, reads], [true, true, 0]);
  check('... logged as left to the next update', r.logs.some((l) => /^\[PERF\] left to the next update: Disposition Summary \(the update has run \d+ s\)\.$/.test(String(l))), true);

  // The next update, within the time: the summary is written, for the decision made before the late update.
  const next = updateAt(100000);
  check('the next update (100 s at the summary, as in Run 7): the summary written, the update complete', [next.success, next.dispositionSummary, next.incomplete], [true, 'replaced', undefined]);
  check('... 03 now in the agreed table', summaryOf(r.body).map((c) => c[0]), [TITLES[0] + ' (3)', TITLES[1] + ' (1)', TITLES[2] + ' (1)']);
  const settled = snapshot(r.body);
  updateSummary(r);
  check('... it is what Update Disposition Summary writes ("already up to date", identical)', [lastAlert(r)[1].split('\n')[0], snapshot(r.body) === settled], ['Disposition Summary was already up to date.', true]);

  // The limit itself: at 170 s the summary still runs.
  check('exactly 170 s into the update: the summary runs (unchanged), the update complete', [updateAt(170000)].map((x) => [x.dispositionSummary, x.incomplete]), [['unchanged', undefined]]);

  // Repeated updates: stable and idempotent; under normal times (62 s, 100 s, 169 s) never left to the next update.
  const results = [62000, 100000, 169000, 62000, 100000].map((ms) => updateAt(ms));
  check('five more updates under normal times: complete, the summary unchanged, never left to the next update', results.map((x) => [x.success, x.dispositionSummary, x.incomplete]),
    Array(5).fill([true, 'unchanged', undefined]));
  check('... the document identical after all of them', snapshot(r.body) === settled, true);

  // Late again and again (no starvation under normal times): each late update leaves it, the first one in time writes it.
  decide(r, { 4: 'noted' });
  const lateTwice = [updateAt(200000), updateAt(250000)].map((x) => [x.dispositionSummary, x.incomplete]);
  const recovered = updateAt(80000);
  check('two late updates in a row leave it; the next one in time writes it, complete', [lateTwice, recovered.dispositionSummary, recovered.incomplete],
    [[['deferred', ['Disposition Summary']], ['deferred', ['Disposition Summary']]], 'replaced', undefined]);
  check('... 04 in the other disposed table', summaryOf(r.body).map((c) => c[0]), [TITLES[0] + ' (3)', TITLES[1] + ' (2)', TITLES[2] + ' (0)']);

  // Typed text, Status and links: untouched by all of it.
  check('typed Minutes and Disposition kept through all of it', typedOf(), typed);
  check('no Status changed by any of it (only the picks of the test)', shownAll(r), statuses.map((x) => x.replace(id(4) + '=dropdown:available', id(4) + '=dropdown:noted')));
  check('the links of the TDoc tables as they were', tdocLinks(), linksBefore);
  check('... every TDoc of the summary linked', summaryOf(r.body).every((c) => c[1] === 'None.' || c[1].every((row) => row[4] !== '')), true);

  // Past 255 s the earlier limit leaves all the late stages (unchanged): the summary is not named twice.
  const veryLate = updateAt(256000);
  check('256 s: the earlier limit of the late stages as before; the summary not named a second time', [veryLate.dispositionSummary, veryLate.incomplete],
    [undefined, ['the Goes to Plenary data, the Disposition Summary and Undisposed Documents']]);
  r.s.updateBudgetNow_ = () => Date.now();
  r.s.collectorUpdate_ = realCollector;
  r.s.readReportDispositions_ = realRead;
}
{
  // A report with Goes to Plenary: its summary is written at the end of the update, with its own limit -- the new limit
  // does not touch it. Outside an update nothing is left, however long the execution has run.
  const r = built([t(1, '4.3'), t(2, '4.4')], { 1: 'agreed' });
  let clock = 0;
  r.s.updateBudgetNow_ = () => clock;
  const out = r.exec(() => {
    const s = r.s;
    clock = 10 * 60 * 1000;
    const outside = s.dispositionSummaryLeftForTime_();
    clock = 0;
    s.markReportUpdateStart_(); s.updateJournalStart_(null);
    clock = 200000;
    const realPlenary = s.plenarySelectionEnabled_;
    s.plenarySelectionEnabled_ = () => true;
    const plenary = s.syncDispositionSummaryOnUpdate_(r.body);
    const deferredPlenary = s.reportUpdateDeferred_().slice();
    s.plenarySelectionEnabled_ = realPlenary;
    const plain = s.syncDispositionSummaryOnUpdate_(r.body);
    const deferredPlain = s.reportUpdateDeferred_().slice();
    s.updateJournalEnd_({ success: true }); s.endReportUpdate_();
    return { outside: outside, plenary: plenary, deferredPlenary: deferredPlenary, plain: plain, deferredPlain: deferredPlain };
  });
  check('outside an update (the clock 10 minutes on): never left to the next update', out.outside, false);
  check('Goes to Plenary, 200 s into the update: returns before the new limit, as before ("deferred" to its own place at the end), nothing left', [out.plenary, out.deferredPlenary], [{ state: 'deferred' }, []]);
  check('... the same report without Goes to Plenary has no summary: "absent", nothing left either', [out.plain, out.deferredPlain], [{ state: 'absent' }, []]);
  r.s.updateBudgetNow_ = () => Date.now();
}

// ====================================================================== Y
console.log('Y. issue #28 A, after the final real-document run (2026-11-27): the summary from the update\'s Docs API read, against DocumentApp');
{
  // Twins: the same report twice; `slow` reads through DocumentApp as before (no use of the update's read), `fast` as now.
  const twins = (tdocs, picks, options) => {
    const fast = built(tdocs, picks, options);
    const slow = built(tdocs, picks, options);
    slow.s.dispositionSummaryRunRead_ = () => null;
    return [fast, slow];
  };
  // The heading of each class line of the summary ('H2' or 'NORMAL').
  const summaryHeadingsOf = (r) => r.body._children.filter((c) => c.getType() === 'PARAGRAPH' && TITLES.some((x) => c.getText().indexOf(x + ' (') === 0)).map((c) => c.getHeading());
{
  // What the summary of an update reads through DocumentApp (counted only while the summary runs).
  const spy = (r) => {
    const counts = { tables: 0, scope: 0, section: 0, content: 0 };
    let inside = false;
    const wrap = (name, key) => { const real = r.s[name]; r.s[name] = function () { if (inside) counts[key]++; return real.apply(this, arguments); }; };
    wrap('detectTdocTablesInDocument_', 'tables'); wrap('reportTdocScope_', 'scope'); wrap('findDispositionSummarySection_', 'section'); wrap('readDispositionSummaryContent_', 'content');
    const real = r.s.syncDispositionSummaryOnUpdate_;
    r.s.syncDispositionSummaryOnUpdate_ = function () { inside = true; try { return real.apply(this, arguments); } finally { inside = false; } };
    return () => { const out = Object.assign({}, counts); Object.keys(counts).forEach((k) => { counts[k] = 0; }); return out; };
  };
  const both = (pair, fn) => pair.map((r) => fn(r));
  const same = (pair) => snapshot(pair[0].body) === snapshot(pair[1].body);
  const tdocs = [t(1, '4.3'), t(2, '4.3'), t(3, '4.4'), t(4, '4.5'), t(5, '5')];
  const pair = twins(tdocs, { 1: 'agreed', 2: 'noted', 3: 'parked', 5: 'endorsed' });
  const [fast, slow] = pair;
  both(pair, (r) => r.user(() => { const tb = r.table(id(2)); for (let i = 0; i < tb.getNumRows(); i++) if (tb.getRow(i).getCell(0).getText() === 'Minutes') tb.getRow(i).getCell(1).setText('Typed minutes, kept.'); }));
  both(pair, updateSummary);
  const reads = spy(fast);
  const states = () => both(pair, (r) => r.update().dispositionSummary);

  check('unchanged: both "unchanged", the same document', [states(), same(pair)], [['unchanged', 'unchanged'], true]);
  check('... the update\'s read only: no TDoc table, no scope, no section and no summary content read through DocumentApp', reads(), { tables: 0, scope: 0, section: 0, content: 0 });
  check('... a second update the same', [states(), same(pair), reads()], [['unchanged', 'unchanged'], true, { tables: 0, scope: 0, section: 0, content: 0 }]);
  const docsReads = () => fast.api.calls.filter((c) => c.call === 'get').length;
  const before = docsReads();
  fast.update();
  check('the read is made again by every update (never kept from an execution to the next); outside an update there is none',
    [docsReads() > before, fast.exec(() => fast.s.reportRunSnapshot_())], [true, null]);
  reads();

  // A decision changed by hand before the update: both write it, the same summary (DocumentApp writes, as before).
  both(pair, (r) => decide(r, { 3: 'agreed' }));
  check('a changed decision: both "replaced", the same document', [states(), same(pair)], [['replaced', 'replaced'], true]);
  check('... written by DocumentApp: the section found in the body, nothing of the TDoc tables read', (({ tables, scope, section }) => [tables, scope, section > 0])(reads()), [0, 0, true]);
  check('... then idempotent', [states(), same(pair)], [['unchanged', 'unchanged'], true]);
  check('typed Minutes kept', both(pair, (r) => r.field(id(2), 'Minutes')), ['Typed minutes, kept.', 'Typed minutes, kept.']);

  // Text typed into the summary: both refuse, nothing written; text kept.
  both(pair, (r) => r.user(() => { const at = r.body._children.findIndex((c) => isHeading(c) && c.getText() === SUMMARY); r.body.insertParagraph(at + 2, 'Note of the chair.'); }));
  both(pair, (r) => decide(r, { 4: 'noted' }));
  check('text typed into the summary: both "refused", the same document, the text kept', [states(), same(pair), fast.body._children.some((c) => c.getText && c.getText() === 'Note of the chair.')], [['refused', 'refused'], true, true]);
  both(pair, (r) => r.user(() => { const p = r.body._children.filter((c) => c.getType() === 'PARAGRAPH' && c.getText() === 'Note of the chair.')[0]; p.removeFromParent(); }));
  check('... moved out: both write it again', [states(), same(pair)], [['replaced', 'replaced'], true]);

  // Heading 2 on and off: both restyle the class lines only, the same document.
  both(pair, (r) => r.user(() => r.docProps.setProperty('DISPOSITION_CLASS_HEADINGS', 'heading2')));
  reads();
  check('Heading 2 on: both "unchanged" (the class lines restyled), the same document, class lines Heading 2', [states(), same(pair), summaryHeadingsOf(fast)], [['unchanged', 'unchanged'], true, ['H2', 'H2', 'H2']]);
  check('... the section found in the body only because the read shows the class lines need it', reads().section > 0, true);
  check('... then nothing more: no DocumentApp read at all', [states(), reads()], [['unchanged', 'unchanged'], { tables: 0, scope: 0, section: 0, content: 0 }]);
  both(pair, (r) => r.user(() => r.docProps.deleteProperty('DISPOSITION_CLASS_HEADINGS')));
  check('Heading 2 off again: both restyle back, the same document', [states(), same(pair), summaryHeadingsOf(fast)], [['unchanged', 'unchanged'], true, ['NORMAL', 'NORMAL', 'NORMAL']]);

  // The scope: a TDoc reallocated to Removed and a pasted table of another meeting are left out by both.
  both(pair, (r) => r.user(() => { r.body.insertParagraph(r.body.getChildIndex(r.body._children.find((c) => isHeading(c) && c.getText() === SUMMARY)), 'Document Reallocations'); }));
  both(pair, (r) => r.user(() => {
    const at = r.body.getChildIndex(r.body._children.find((c) => c.getType() === 'PARAGRAPH' && c.getText() === 'Document Reallocations')) + 1;
    r.body.insertTable(at, [['TDoc', 'Original Agenda', 'New Agenda', 'Reason'], [id(4), '4.5', 'Removed', 'Synthetic: removed for the test']]);
    const copy = r.table(id(1)).copy(); copy.getRow(0).getCell(1).setText(id(31)); r.body.insertTable(at + 1, copy);
  }));
  check('a TDoc reallocated to Removed and a pasted table of another meeting: both leave them out, the same document', [states(), same(pair), summaryOf(fast.body).reduce((a, c) => a.concat(c[1] === 'None.' ? [] : c[1].map((x) => x[0])), []).sort()],
    [['replaced', 'replaced'], true, [1, 2, 3, 5].map(id)]);

  // The one-update delay (decision of 2026-11-27): a TDoc this update adds is in the summary from the next update on.
  both(pair, (r) => r.tdocs.push(t(6, '4.4')));
  check('a TDoc added by the update: DocumentApp has it at once ("replaced"), the update\'s read from the next update on ("unchanged")', states(), ['unchanged', 'replaced']);
  check('the next update catches up: "replaced" and "unchanged", the same document', [states(), same(pair)], [['replaced', 'unchanged'], true]);
  check('... then idempotent', [states(), same(pair)], [['unchanged', 'unchanged'], true]);

  // A decision by hand and a new TDoc table inserted BEFORE the summary in the same update: the summary is written where
  // it is in the body (found there), not at a position of the read; one summary, the TDoc tables before it.
  both(pair, (r) => decide(r, { 6: 'agreed' }));
  both(pair, (r) => r.tdocs.push(t(7, '4.3')));
  const moved = states();
  check('a decision and a new table before the summary in one update: both write the summary', moved, ['replaced', 'replaced']);
  check('... one summary, at the end, every TDoc table before it, nothing after it but the summary', [summaryHeadings(fast.body), afterSummary(fast.body), fast.order().indexOf(id(7)) !== -1], [1, [], true]);
  check('... the next update catches up (07 in the summary): the same document as DocumentApp\'s, then idempotent', [states(), same(pair), states(), same(pair)], [['replaced', 'unchanged'], true, ['unchanged', 'unchanged'], true]);
  check('no Status changed by any of it (only the picks of the test)', shownAll(fast), shownAll(slow));

  // The menu item does not use the update's read.
  let menuReads = 0;
  const realRun = fast.s.dispositionSummaryRunRead_;
  fast.s.dispositionSummaryRunRead_ = function () { menuReads++; return realRun.apply(this, arguments); };
  updateSummary(fast);
  check('Update Disposition Summary (the menu) as before: not from the update\'s read', menuReads, 0);
  fast.s.dispositionSummaryRunRead_ = realRun;
}
{
  // A TDoc in two tables whose Status dropdowns differ: a conflict (decision of 2026-11-27), never one value silently.
  const pair = twins([t(1, '4.3'), t(2, '4.3'), t(3, '4.4')], { 1: 'agreed', 3: 'noted' });
  pair.forEach((r) => r.user(() => { const tb = r.table(id(3)); r.body.insertTable(r.body.getChildIndex(tb) + 1, tb.copy()); }));
  // The first table's dropdown changed by hand; the copy keeps "noted".
  pair.forEach((r) => decide(r, { 3: 'agreed' }));
  pair.forEach(updateSummary);
  pair.forEach((r) => r.update());
  const row = (r) => summaryOf(r.body).reduce((a, c) => a.concat(c[1] === 'None.' ? [] : c[1]), []).filter((x) => x[0] === id(3)).map((x) => x[3]);
  check('a TDoc in two tables, its dropdowns "agreed" and "noted": the update\'s read lists it once, as conflicting', row(pair[0]), ['conflicting: agreed / noted']);
  check('... (DocumentApp cannot read the second dropdown and gave both tables the first value)', row(pair[1]), ['agreed']);
}
{
  // Cells as DocumentApp reads them (the review of 2026-11-27): a Title of two paragraphs, a Status typed over two
  // paragraphs in a row labelled "Status:", the link of a "X (revision of Y)" cell -- the same summary both ways.
  const pair = twins([t(1, '4.3'), t(2, '4.3'), t(3, '4.4')], { 1: 'agreed', 3: 'noted' });
  const setRow = (r, n, label, text, newLabel) => r.user(() => { const tb = r.table(id(n)); for (let i = 0; i < tb.getNumRows(); i++) if (tb.getRow(i).getCell(0).getText() === label) { tb.getRow(i).getCell(1).setText(text); if (newLabel) tb.getRow(i).getCell(0).setText(newLabel); } });
  pair.forEach((r) => {
    setRow(r, 1, 'Title', 'First line of the title\nSecond line');
    setRow(r, 2, 'Status', 'agreed\n(with changes)', 'Status:');
  });
  pair.forEach(updateSummary);
  const states = pair.map((r) => r.update().dispositionSummary);
  check('a Title of two paragraphs, a Status typed over two paragraphs under "Status:": both "unchanged" after the menu wrote it, the same document',
    [states, snapshot(pair[0].body) === snapshot(pair[1].body)], [['unchanged', 'unchanged'], true]);
  const cells = summaryOf(pair[0].body).reduce((a, c) => a.concat(c[1] === 'None.' ? [] : c[1]), []);
  check('... read as getText() reads them (line ends, then one line in the summary)', [cells.filter((x) => x[0] === id(1)).map((x) => x[1]), cells.filter((x) => x[0] === id(2)).map((x) => x[3])],
    [['First line of the title Second line'], ['agreed (with changes) (not a known status)']]);
}
{
  // Without the update's read -- text statuses, no Docs API -- the summary is read through DocumentApp as before.
  const r = withDialogs(templateReport({ tdocs: [t(1, '4.3'), t(2, '4.3'), t(3, '4.4')], tableSeparators: true, release: false, docs: false }));
  r.build(); r.update();
  updateSummary(r);
  const count = (() => { let n = 0; const real = r.s.detectTdocTablesInDocument_; r.s.detectTdocTablesInDocument_ = function () { n++; return real.apply(this, arguments); }; return () => n; })();
  const res = r.update();
  check('no Docs API (text statuses): no read of the update, the summary through DocumentApp as before ("unchanged")', [r.exec(() => r.s.dispositionSummaryRunRead_()), res.dispositionSummary, count() > 0], [null, 'unchanged', true]);
}
{
  // The pure parts: the Status and the link as DocumentApp reads them.
  const { sandbox: s } = loadCode();
  const run = (text, url) => ({ textRun: { content: text, textStyle: url ? { link: { url: url } } : {} } });
  const cell = (...els) => ({ content: [{ paragraph: { elements: els.concat([{ textRun: { content: '\n' } }]) } }] });
  check('the link on the TDoc number, not the first link of the cell ("X (revision of Y)" links Y only)', [
    s.docsCellLinkAtText_(cell(run('S4aA269107'), run(' (revision of '), run('S4aA269106', 'https://example.org/106'), run(')')), 'S4aA269107'),
    s.docsCellLinkAtText_(cell(run('S4aA269107', 'https://example.org/107'), run(' (revision of '), run('S4aA269106', 'https://example.org/106'), run(')')), 'S4aA269107'),
    s.docsCellLinkAtText_(cell(run('S4AA269107', 'https://example.org/x')), 'S4aA269107')], ['', 'https://example.org/107', 'https://example.org/x']);
  const table = (statusEntry, statusText) => ({ number: id(1), rows: [{ tableCells: [cell(run('TDoc')), cell(run(id(1)))] }, { tableCells: [cell(run('Status')), cell(run(statusText || ''))] }], values: {}, statusEntry: statusEntry, link: 'first-link' });
  const status = (t0) => s.dispositionSummaryTablesOfRead_([t0])[0].statusEntry;
  check('the Status: text typed in the cell first, else the dropdown\'s value, else nothing (readTdocStatus_())', [
    status(table({ kind: 'dropdown', displayValue: 'available', text: 'partially agreed' }, 'partially agreed')),
    status(table({ kind: 'dropdown', displayValue: 'agreed', text: '' }, '')),
    status(table({ kind: 'text', text: 'noted' }, 'noted')),
    status(table(null, ''))], [{ kind: 'text', text: 'partially agreed' }, { kind: 'text', text: 'agreed' }, { kind: 'text', text: 'noted' }, { kind: 'text', text: '' }]);
  const original = table({ kind: 'dropdown', displayValue: 'agreed', text: '' }, '');
  s.dispositionSummaryTablesOfRead_([original]);
  check('... copies: the read itself is not changed (Undisposed Documents and Goes to Plenary read it as before)', [original.statusEntry.kind, original.link], ['dropdown', 'first-link']);
}
}

console.log(failures ? `\n${failures} check(s) FAILED` : '\nAll disposition-summary and close-report checks passed.');
process.exitCode = failures ? 1 : 0;
