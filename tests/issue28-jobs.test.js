/**
 * Issue #28: the jobs of the runner (tools/integration-test/issue28-jobs.js): their steps, the rules a result is
 * checked against (identical, manual rows kept, only the summary changed), and the assembly of a result from the
 * description chunks of its Drive files.
 */
const J = require('../tools/integration-test/issue28-jobs.js');

let failures = 0;
function check(name, actual, expected) {
  const ok = JSON.stringify(actual) === JSON.stringify(expected);
  if (!ok) failures++;
  console.log((ok ? '  ok   ' : '  FAIL ') + name + (ok ? '' : '\n         expected ' + JSON.stringify(expected) + '\n         actual   ' + JSON.stringify(actual)));
}

console.log('jobs');
const stage = J.makeJob('main', 'stage', '20261125T120000');
check('a job: unique id, its steps, its checks pointing at real steps', [stage.id, stage.steps.map((s) => s.do).join(','), stage.expect.every((e) => e.step < stage.steps.length)],
  ['main-stage-20261125T120000', 'sourceList,snap,update,snap,compare,update,snap,compare,compare,sourceList', true]);
check('every job has checks pointing at its steps', Object.keys(J.JOBS).every((n) => { const j = J.makeJob('x', n, 's'); return j.expect.length && j.expect.every((e) => e.step < j.steps.length); }), true);
check('an unknown job: refused', (() => { try { J.makeJob('main', 'nothing', 's'); return 'made'; } catch (e) { return /unknown job/.test(e.message); } })(), true);
check('the plans: known stages and jobs; both end with the uninstall at T-2026.10.33', [Object.values(J.PLAN).every((p) => p.every(([s, n]) => ['base', 't33', 'A', 'B', 'C'].includes(s) && J.JOBS[n])), J.PLAN.main[J.PLAN.main.length - 1], J.PLAN.ahg[J.PLAN.ahg.length - 1]], [true, ['t33', 'uninstall'], ['t33', 'uninstall']]);
check('the meetings: main = SA4#138 Calgary (portal 60780, main, 6G Media); ahg = FS_6G_MED (portal 86178, ad-hoc, 6G Media), never SA4#138', [J.MAIN_MEETING.meetingId, J.MAIN_MEETING.expectType, J.MAIN_MEETING.reportType, J.MAIN_MEETING.overrides.meetingFolder, J.AHG_MEETING.meetingId, J.AHG_MEETING.expectType, J.AHG_MEETING.reportType, J.AHG_MEETING.overrides.agendaTdoc], [60780, 'main', '6G', 'TSGS4_138_Calgary', 86178, 'adhoc', '6G', 'S4aP260149']);
check('the AHG sessions: the two calls in the meeting agendas (22 Sep; 26-28 Oct), 15:00-18:00', J.AHG_SESSIONS.map((s) => s.date + (s.endDate ? '..' + s.endDate : '') + ' ' + s.start + '-' + s.end), ['2026-09-22 15:00-18:00', '2026-10-26..2026-10-28 15:00-18:00']);
check('Run 7 (diagnosis only): inspect against s5, the configuration, the same a-validate as Run 6 at stage A, then the uninstall -- no B, no C, no rollback, no Meeting Control',
  [J.PLAN['main2:diagnosis'].map(([s, n]) => s + ':' + n), J.makeJob('main2', 'a-validate', 's').steps.filter((s) => s.do === 'update').length, J.makeJob('main2', 'inspect', 's').steps.map((s) => s.do + (s.from ? ' ' + s.from : ''))],
  [['base:inventory', 'base:inspect', 'base:configure-main', 'A:a-validate', 'A:uninstall'], 3, ['snap', 'compare s5']]);
check('the main copies: the clean one (main2) is planned; its configuration marks Status dropdowns as the report has them', [J.PLAN.main2.length - 1, J.makeJob('main2', 'configure-main', 's').steps.map((s) => s.do)], [12, ['configureMeeting', 'markStatusDropdowns', 'props']]);
check('the Meeting Control benchmark: no Portal -- the AHG settings saved as resolved (86178, ad-hoc, 6G, agenda S4aP260149), the sessions, the Status mark as the copy is, then Meeting Control twice', (() => { const st = J.makeJob('ahg', 'mc-benchmark', 's').steps; return [st.map((s) => s.do), st[0].config.meetingId, st[0].config.meetingType, st[0].config.reportType, st[0].config.agendaTdoc, st[1].rows.length, st.some((s) => s.do === 'configureMeeting')]; })(), [['configure', 'saveSessions', 'markStatusDropdowns', 'props', 'meetingControl', 'meetingControl'], '86178', 'adhoc', '6G', 'S4aP260149', 2, false]);
check('the steps that write settings stop the job when they fail (configure, markStatusDropdowns among them)', (() => { const src = require('fs').readFileSync(require('path').join(__dirname, '..', 'tools', 'integration-test', 'Issue28Check.js'), 'utf8'); const l = src.match(/var IT28_CHANGING_STEPS_ = (\[[^\]]*\])/)[1]; return ['configure', 'configureMeeting', 'markStatusDropdowns', 'setProps', 'saveSessions'].every((s) => l.includes("'" + s + "'")); })(), true);
check('settled-check (kept): the settled T-2026.10.33 snapshot of run 1 (s5) checked unchanged, then marked; the rollback retries a killed update once', [J.makeJob('main2', 'settled-check', 's').steps.map((s) => s.do + (s.from ? ' ' + s.from : '')), J.PLAN.main2[J.PLAN.main2.length - 2]], [['snap', 'compare s5', 'markSettled'], ['t33', 'rollback']]);
check('settle (kept, no plan uses it since 2026-12-02): updates until nothing changes, then marks', J.makeJob('main2', 'settle', 's').steps.map((s) => s.do + (s.from ? ' ' + s.from : '')), ['snap', 'update', 'snap', 'compare previous', 'update', 'snap', 'compare previous', 'markSettled']);
check('since 2026-12-02 both plans make their reference with T-2026.10.33 (main2 at the base stage after the anchor, ahg at t33); the stages and the rollback compare with it',
  [J.PLAN.main2[4], J.PLAN.ahg[3], J.makeJob('main2', 'stage', 's').steps[8].from, J.makeJob('main2', 'rollback', 's').steps[8].from], [['base', 'reference'], ['t33', 'reference-ahg'], 'reference', 'reference']);
{
  const job = J.makeJob('main2', 'settle', 's');
  const okStep = { ok: true };
  const res = (rows, extra) => ({ steps: [okStep, okStep, okStep, Object.assign({ ok: true, counters: Object.assign({ rows: rows, tdocsAdded: 2, tdocsRemoved: 0, other: { removed: 0 } }, extra || {}) }), okStep, okStep, { ok: true, identical: true }, okStep] });
  check('settle: the release reformatting a Minutes paragraph in its first update is shown, not failed', J.evaluate(job, res({ 'Minutes / formatting': 2, 'E-mail Discussion / text (with its styles)': 54 })), []);
  check('settle: typed Minutes text changed, or a TDoc table removed: failed', [J.evaluate(job, res({ 'Minutes / text (with its styles)': 1 })).length, J.evaluate(job, res({}, { tdocsRemoved: 1 })).length], [1, 1]);
  check('settle: a second update that still changes something: failed', J.evaluate(job, Object.assign(res({}), { steps: res({}).steps.map((s, i) => i === 6 ? { ok: true, identical: false, lines: 3, first: ['x'] } : s) })).length, 1);
}
{
  // The candidate stages and the rollback: no field of a typed or decision row, no TDoc table, no link lost.
  const job = J.makeJob('main2', 'stage', 's');
  const okStep = { ok: true };
  const src = { ok: true, sameAsReference: true };
  const res = (c3) => ({ steps: [src, okStep, okStep, okStep, Object.assign({ ok: true }, { counters: Object.assign({ rows: {}, tdocsAdded: 0, tdocsRemoved: 0, other: { removed: 0 }, counts: { links: '666 -> 666' } }, c3) }), okStep, okStep, { ok: true, identical: true }, { ok: true, counters: { rows: {}, tdocsAdded: 0, tdocsRemoved: 0, other: { removed: 0 }, counts: { links: '666 -> 666' } } }, src] });
  check('stage: nothing protected touched: passes', J.evaluate(job, res({})), []);
  check('stage: a Minutes paragraph setting, a Status, a Disposition format, a lost link: each fails (stop and clean up)', [
    J.evaluate(job, res({ rows: { 'Minutes / formatting': 1 } })).length, J.evaluate(job, res({ rows: { 'Status / text': 1 } })).length,
    J.evaluate(job, res({ rows: { 'Disposition / formatting': 1 } })).length, J.evaluate(job, res({ counts: { links: '840 -> 666' } })).length,
    J.evaluate(job, res({ rows: { 'Title / text': 1 }, tdocsAdded: 1, counts: { links: '666 -> 670' } })).length], [1, 1, 1, 1, 0]);
  check('the rollback has the same strict rule; phase B keeps its minutes and its links', [J.makeJob('main2', 'rollback', 's').expect.filter((e) => e.rule === 'protectedKept').length, J.makeJob('main2', 'phase-b', 's').expect.filter((e) => e.rule === 'linksKept').length], [2, 2]);
  const bd = J.makeJob('main2', 'baseline-diff', 's');
  check('baseline-diff (run 4, kept): reads only; untouched -> before the first update the same, the second update nothing, untouched -> settled every line', bd.steps.map((s) => s.do + ' ' + s.from + '>' + s.to + (s.all ? ' all' : '')), ['compare s1>s3', 'compare s3>s4', 'compare s4>s5', 'compare s1>s5 all']);
}
{
  const plan = J.PLAN.main2.map(([s, n]) => s + ':' + n);
  check('main2: inspect (read only) before anything; Phase A validated before B and C; the rollback and the cleanup at the end', plan,
    ['base:inventory', 'base:inspect', 'base:configure-main', 'base:tdoc-list-anchor', 'base:reference', 'A:a-validate', 'A:headings', 'B:stage', 'B:phase-b', 'C:stage', 'C:meeting-control', 't33:rollback', 't33:uninstall']);
  const iv = J.makeJob('main2', 'inspect', 's');
  check('inspect: a snapshot and every line against s5 (the historical baseline, kept); nothing written; only the explained Undisposed difference allowed', [iv.steps.map((s) => s.do + (s.from ? ' ' + s.from : '') + (s.all ? ' all' : '')), iv.expect[2]], [['snap', 'compare s5 all'], { step: 1, rule: 'onlyUnder', section: '11.0.5 Undisposed Documents', counts: ['tables', 'paragraphs'] }]);
  const av = J.makeJob('main2', 'a-validate', 's');
  check('a-validate: between two list checks; the stopped update recorded (no harness key), three updates, compared with the reference (not s5), nothing marked',
    [av.steps[0].do, av.steps[1].do, Object.keys(av.steps[1].props), av.steps.filter((s) => s.do === 'update').length, av.steps.filter((s) => s.do === 'compare').map((s) => s.from), av.steps.some((s) => /^mark/.test(s.do)), av.steps[av.steps.length - 1].do],
    ['sourceList', 'setProps', ['UPDATE_RUN'], 3, ['reference', 'reference', 'previous'], false, 'sourceList']);
  const okS = { ok: true };
  const upd = (ms, extra) => Object.assign({ ok: true, updateMs: ms, result: Object.assign({ success: true, incomplete: null, interrupted: null }, extra || {}) });
  const cmp0 = { ok: true, identical: true, counters: { rows: {}, tdocsAdded: 0, tdocsRemoved: 0, other: { removed: 0 }, counts: { links: '666 -> 666' } } };
  const srcOk = { ok: true, sameAsReference: true };
  const good = { steps: [srcOk, okS, upd(240000, { interrupted: { stage: 'x' }, incomplete: ['the report after the repair'] }), okS, cmp0, upd(200000), okS, cmp0, upd(190000), okS, cmp0, srcOk] };
  check('a-validate: a good run passes (the first update finds the stopped one; any update may be in part, within 300 s)', J.evaluate(av, good), []);
  const slow = JSON.parse(JSON.stringify(good)); slow.steps[5].updateMs = 301000;
  const lost = JSON.parse(JSON.stringify(good)); lost.steps[2].result.interrupted = null;
  const part = JSON.parse(JSON.stringify(good)); part.steps[8].result.incomplete = ['revision placement'];
  const diff = JSON.parse(JSON.stringify(good)); diff.steps[7] = { ok: true, identical: false, lines: 2, first: ['x'] };
  const moved = JSON.parse(JSON.stringify(good)); moved.steps[11] = { ok: false, error: 'the TDoc list changed since the reference' };
  check('a-validate: the list changed by the end of the job: fails (the plan stops and cleans up)', J.evaluate(av, moved).length, 1);
  check('a-validate: over 300 s, the stopped update not found, not the reference again: each fails; the third in part (deferred safely) passes', [J.evaluate(av, slow).length, J.evaluate(av, lost).length, J.evaluate(av, diff).length, J.evaluate(av, part).length], [1, 1, 1, 0]);
}
check('the static AHG settings are never SA4#138 (no meeting folder or number)', [J.AHG_CONFIG.meetingFolder, J.AHG_CONFIG.meetingNumber], ['', '']);
check('the configure jobs use exactly those meetings; every job step is of the fixed list', [J.makeJob('main', 'configure-main', 's').steps[0].meetingId, J.makeJob('ahg', 'configure-ahg', 's').steps[0].meetingId, J.makeJob('ahg', 'configure-ahg', 's').steps[1].rows.length, Object.keys(J.JOBS).every((n) => J.makeJob('x', n, 's').steps.every((st) => ['probe','props','tableHeaders','markSettled','markReference','sourceList','snap','compare','update','configure','configureMeeting','markStatusDropdowns','saveSessions','setProps','candidates','expectRevision','resolveRevision','closeReportCheck','meetingControl','sessionRulePreview','sessionRuleSet','carryPreview','carrySet','tdocListAnchor','uninstall'].includes(st.do)))], [60780, 86178, 2, true]);

console.log('checking a result');
const ok = (o) => Object.assign({ ok: true }, o);
const cmp = (o) => ok(Object.assign({ do: 'compare', identical: false, lines: 2, first: ['release x', 'y'], counters: { rows: {}, tdocsAdded: 0, tdocsRemoved: 0, other: { changed: 0, added: 0, removed: 0, moved: 0 }, tabs: null } }, o));
const src = ok({ do: 'sourceList', sameAsReference: true });
const good = { steps: [src, ok({ do: 'snap' }), ok({ do: 'update' }), ok({ do: 'snap' }), cmp({ counters: { rows: { 'Title / text': 1 }, tdocsAdded: 2, tdocsRemoved: 0, other: { changed: 0, added: 1, removed: 0, moved: 0 }, tabs: null } }),
  ok({ do: 'update' }), ok({ do: 'snap' }), cmp({ identical: true, lines: 1 }), cmp({}), src] };
check('a good stage: passes (a Title and added TDocs may change; typed and decision rows kept; the second update changes nothing)', J.evaluate(stage, good), []);
const bad = JSON.parse(JSON.stringify(good));
bad.steps[4].counters.rows['Discussion / text'] = 1;
bad.steps[4].counters.other.removed = 2;
bad.steps[7].identical = false; bad.steps[7].lines = 3;
bad.steps[5] = { do: 'update', ok: false, error: 'The report was not updated: not configured' };
const f = J.evaluate(stage, bad);
check('manual minutes changed, text removed, a second update that changes things, an update refused: each a failure', [f.length, f.some((x) => /protected rows changed: Discussion \/ text x1/.test(x)), f.some((x) => /2 paragraph\(s\) outside the TDoc tables removed/.test(x)), f.some((x) => /expected no difference, got 3/.test(x)), f.some((x) => /step 6 \(update\): The report was not updated/.test(x))], [4, true, true, true, true]);
const h = J.makeJob('main', 'headings', 's');
const hr = { steps: h.steps.map((s) => (s.do === 'sourceList' ? ok({ do: s.do, sameAsReference: true }) : s.do === 'compare' ? cmp({ counters: { rows: {}, tdocsAdded: 0, tdocsRemoved: 0, other: { changed: 0, added: 0, removed: 0, moved: 0 }, summary: { changed: 3 }, tabs: null } }) : ok({ do: s.do }))) };
check('Heading 2 on and off: only the summary changed: passes', J.evaluate(h, hr), []);
hr.steps[5].counters.rows['Title / formatting'] = 1;
check('... a TDoc row changed as well: a failure', J.evaluate(h, hr).filter((x) => /outside the Disposition Summary/.test(x)).length, 1);
check('no result, or a short one: a failure', [J.evaluate(stage, null), J.evaluate(stage, { steps: [] }).length > 0], [['no result'], true]);

console.log('assembling a result from Drive file descriptions');
const text = JSON.stringify({ job: 'main-x-1', steps: [{ do: 'snap', ok: true }] });
const parts = [text.slice(0, 10), text.slice(10, 25), text.slice(25)];
const files = parts.map((p, i) => ({ name: 'IT28 result main-x-1 ' + (i + 1) + '/3.txt', description: p })).reverse().concat([{ name: 'IT28 result main-x-10 1/1.txt', description: '{}' }]);
check('the parts in any order: the result; another job with a longer id is not mixed in', J.assemble('main-x-1', files), JSON.parse(text));
check('a part missing: not yet (null)', J.assemble('main-x-1', files.filter((x) => !/ 2\/3/.test(x.name))), null);
check('no part: null', J.assemble('main-x-1', []), null);
// After the final run (2026-11-29): the poll saw the file before its description was set; the orchestrator stopped.
check('a part listed before its description is set, or a part cut short: not yet (null), no exception',
  [J.assemble('main-x-1', files.map((x) => (/ 3\/3/.test(x.name) ? { name: x.name } : x))), J.assemble('main-x-1', files.map((x) => (/ 3\/3/.test(x.name) ? { name: x.name, description: '' } : x))),
    J.assemble('main-x-1', files.map((x) => (/ 3\/3/.test(x.name) ? { name: x.name, description: x.description.slice(0, -1) } : x))), J.assemble('main-x-2', [{ name: 'IT28 result main-x-2 1/1.txt' }])],
  [null, null, null, null]);

// After the final run (2026-11-27): inspect stops the plan when the copy is not identical to s5.
{
  const job = J.makeJob('main2', 'inspect', 's');
  const result = (identical) => ({ steps: [{ do: 'snap', ok: true }, { do: 'compare', ok: true, identical: identical, lines: identical ? 1 : 3, first: identical ? [] : ['a difference'] }] });
  check('inspect: identical to s5 passes; a difference without its lines fails (the plan stops before anything is written)', [J.evaluate(job, result(true)), J.evaluate(job, result(false)).length], [[], 1]);
  // Final run 3 (2026-12-02): the difference A's update made from the list of 2026-12-01 -- the lines as the runner wrote them.
  const run3 = ['release T-2026.10.33 / 2.27.1 -> T-2026.10.33 / 2.28.0 (issue #28 phase A candidate, NOT RELEASED)', 'count tables: 146 -> 145', 'count paragraphs: 203 -> 204',
    'outside the TDoc tables: "11.0.5 Undisposed Documents" (p 171) -- text (with its styles): "«Not yet disposed, not going to plenary (2)»{bold}" -> "«Not yet disposed, not going to plenary (0)»{bold}"',
    'outside the TDoc tables: removed under "11.0.5 Undisposed Documents": "Document || Title || Source || Status || Agenda Item"',
    'outside the TDoc tables: removed under "11.0.5 Undisposed Documents": "S4-262424 || [FS_6G_MED] Progressing the Study: Key Issues, Solutions and Conclusions || Qualcomm Korea || available || 11.1"',
    'outside the TDoc tables: removed under "11.0.5 Undisposed Documents": "S4-262018 || Draft TR 26.870 FS_6G_MED v0.7.0 || VODAFONE Group Plc || reserved || 11.1"',
    'outside the TDoc tables: added under "11.0.5 Undisposed Documents": "None."'];
  const withLines = (extra) => ({ steps: [{ do: 'snap', ok: true }, { do: 'compare', ok: true, identical: false, lines: run3.length + extra.length, first: run3.slice(0, 5), all: run3.concat(extra) }] });
  check('inspect: the explained Undisposed difference of final run 3 passes; anything else besides it fails -- a TDoc row, another section, a TDoc table, another count, a heading',
    [J.evaluate(job, withLines([])), J.evaluate(job, withLines(['TDoc S4-262424 / row "Status" -- text (with its styles): "a" -> "b"'])).length,
      J.evaluate(job, withLines(['outside the TDoc tables: removed under "11.0.4 Other": "x"'])).length, J.evaluate(job, withLines(['TDoc table removed: S4-262018'])).length,
      J.evaluate(job, withLines(['count links: 666 -> 665'])).length, J.evaluate(job, withLines(['heading removed: 11.0.5 Undisposed Documents'])).length],
    [[], 1, 1, 1, 1, 1]);
}

// After the final run (2026-11-27): one Drive 403 stopped the wait after hours of polling. A rate limit is retried;
// any other 4xx still stops the poll.
{
  const body = (...reasons) => JSON.stringify({ error: { code: 403, errors: reasons.map((r) => ({ domain: 'usageLimits', reason: r })) } });
  check('the poll retries 5xx, 429 and a 403 rate limit; a 403 for a permission, 401, 404 or an unreadable 403 stays final',
    [J.driveRetryable(500, ''), J.driveRetryable(503, ''), J.driveRetryable(429, ''), J.driveRetryable(403, body('userRateLimitExceeded')), J.driveRetryable(403, body('rateLimitExceeded')),
      J.driveRetryable(403, body('insufficientPermissions')), J.driveRetryable(403, body('rateLimitExceeded', 'forbidden')), J.driveRetryable(403, body()), J.driveRetryable(403, 'not json'), J.driveRetryable(403, ''),
      J.driveRetryable(401, body('userRateLimitExceeded')), J.driveRetryable(404, '')],
    [true, true, true, true, true, false, false, false, false, false, false, false]);
}

// After the final run (2026-11-29): the TDoc-list anchor a production main report has, established by the report's own
// identity check before Phase A (no value given), then the copy still s5.
{
  const tj = J.makeJob('main2', 'tdoc-list-anchor', 's');
  check('tdoc-list-anchor: the identity check (fresh, retried once at the limit), the copy unchanged by it, the settings; at the base stage after configure-main, before the reference and Phase A',
    [tj.steps.map((s) => s.do + (s.from ? ' ' + s.from : '')), tj.steps[1].retryOnLimit, J.PLAN.main2.findIndex(([s, n]) => n === 'tdoc-list-anchor') === J.PLAN.main2.findIndex(([s, n]) => n === 'configure-main') + 1, J.PLAN.main2[3][0]],
    [['snap', 'tdocListAnchor', 'snap', 'compare previous', 'props'], 1, true, 'base']);
  const good = { tdoc: 'S4-261990', meetingId: '60780', sameListUrl: true, acceptedAt: 'x' };
  const res = (step0) => ({ steps: [{ do: 'snap', ok: true }, Object.assign({ do: 'tdocListAnchor', ok: true }, step0), { do: 'snap', ok: true }, { do: 'compare', ok: true, identical: true, lines: 1 }, { do: 'props', ok: true }] });
  check('anchorEstablished: an anchor of meeting 60780 and its list URL, taken by the second check, the list without it refused -> passes; any of them missing -> fails',
    [J.evaluate(tj, res({ anchor: good, anchoredVia: 'anchor', listWithoutAnchorRefused: true })),
      J.evaluate(tj, res({ anchor: Object.assign({}, good, { meetingId: '86178' }), anchoredVia: 'anchor', listWithoutAnchorRefused: true })).length,
      J.evaluate(tj, res({ anchor: Object.assign({}, good, { sameListUrl: false }), anchoredVia: 'anchor', listWithoutAnchorRefused: true })).length,
      J.evaluate(tj, res({ anchor: good, anchoredVia: 'report', listWithoutAnchorRefused: true })).length,
      J.evaluate(tj, res({ anchor: good, anchoredVia: 'anchor', listWithoutAnchorRefused: false })).length,
      J.evaluate(tj, res({ anchoredVia: 'anchor', listWithoutAnchorRefused: true })).length],
    [[], 1, 1, 1, 1, 1]);
}

// After final run 3 (2026-12-02): the reference of the stages, made by T-2026.10.33 from the list of the same day.
{
  const rj = J.makeJob('main2', 'reference', 's');
  check('reference: list recorded; two T-2026.10.33 updates (each retried once at the limit) until nothing changes; the list unchanged; marked; s5 -> reference every line',
    rj.steps.map((s) => s.do + (s.record ? ' record' : '') + (s.retryOnLimit ? ' retry' : '') + (s.from ? ' ' + s.from : '') + (s.to ? '>' + s.to : '') + (s.all ? ' all' : '')),
    ['snap', 'compare s5 all', 'sourceList record', 'snap', 'update retry', 'snap', 'compare previous all', 'update retry', 'snap', 'compare previous', 'sourceList', 'markReference', 'compare s5>reference all']);
  check('reference-ahg (the AHG copy has no s5 of main2): the same without the baseline compares',
    J.makeJob('ahg', 'reference-ahg', 's').steps.map((s) => s.do + (s.record ? ' record' : '') + (s.from ? ' ' + s.from : '')),
    ['sourceList record', 'snap', 'update', 'snap', 'compare previous', 'update', 'snap', 'compare previous', 'sourceList', 'markReference']);
  check('reference: right after the anchor, before every candidate stage, at the base stage (T-2026.10.33)', [J.PLAN.main2.findIndex(([, n]) => n === 'reference') === J.PLAN.main2.findIndex(([, n]) => n === 'tdoc-list-anchor') + 1,
    J.PLAN.main2.findIndex(([, n]) => n === 'reference') < J.PLAN.main2.findIndex(([s]) => s === 'A'), J.PLAN.main2.find(([, n]) => n === 'reference')[0]], [true, true, 'base']);
  const c = (o) => Object.assign({ do: 'compare', ok: true, identical: false, lines: 3, first: ['x'], counters: { rows: {}, tdocsAdded: 0, tdocsRemoved: 0, duplicates: 0, other: { changed: 0, added: 0, removed: 0, moved: 0 }, counts: { links: '666 -> 666' } } }, o);
  const start = (lines, extra) => Object.assign(c({ all: lines, allLines: lines.length, allComplete: true }), extra || {});
  const u5 = ['release a -> a', 'count tables: 146 -> 145', 'outside the TDoc tables: removed under "11.0.5 Undisposed Documents": "S4-262018 || x"'];
  const good = () => ({ steps: [{ ok: true }, start(u5), { ok: true, recorded: true, contentSha: 'abc' }, { ok: true }, { ok: true, updateMs: 200000 }, { ok: true }, c({}), { ok: true, updateMs: 190000 }, { ok: true }, c({ identical: true, lines: 1 }),
    { ok: true, sameAsReference: true, contentSha: 'abc', referenceSha: 'abc' }, { ok: true, reference: 's40' }, c({})] });
  // the core steps of the job are 2 later than in the list: s[i + 2]
  const w = (f) => { const r = good(); const core = r.steps.slice(2); f(core); r.steps = r.steps.slice(0, 2).concat(core); return J.evaluate(rj, r).length; };
  const ws = (f) => { const r = good(); f(r.steps); return J.evaluate(rj, r).length; };
  check('reference: the copy it starts from not s5 with the explained difference (a resumed plan after a candidate wrote to it: a TDoc table added, a Status), or its lines incomplete: fails before anything is recorded or updated',
    [ws((s) => { s[1] = start(u5.concat(['TDoc table added: S4-262470'])); }), ws((s) => { s[1] = start(u5.concat(['TDoc S4-261001, row "Status" -- text: "a" -> "b"'])); }),
      ws((s) => { s[1] = start(u5, { allComplete: false, allLines: 90, allFile: 'diff-2' }); })], [1, 1, 1]);
  check('reference: a good run passes (a first update that brings the copy to the list of today: a Status, a TDoc added -- shown, not failed)', [J.evaluate(rj, good()), w((s) => { s[4].counters.rows['Status / text (with its styles)'] = 1; s[4].counters.tdocsAdded = 1; })], [[], 0]);
  check('reference: typed Minutes text, a lost link, a TDoc table twice, a TDoc table removed, a second update that still changes, the list changed, not recorded, the mark refused: each fails',
    [w((s) => { s[4].counters.rows['Minutes / text (with its styles)'] = 1; }), w((s) => { s[4].counters.counts.links = '666 -> 600'; }), w((s) => { s[4].counters.duplicates = 1; }),
      w((s) => { s[4].counters.tdocsRemoved = 1; }), w((s) => { s[7] = c({}); }), w((s) => { s[8] = { ok: false, error: 'the TDoc list changed since the reference' }; }),
      w((s) => { s[0] = { ok: true }; }), w((s) => { s[9] = { ok: false, error: 'the reference is made by T-2026.10.33 only' }; })], [1, 1, 1, 1, 1, 1, 1, 1]);
  check('every job that updates the copy after the reference checks the list before its first and after its last step (sameSource)',
    ['a-validate', 'headings', 'stage', 'phase-b', 'rollback'].map((n) => { const j = J.makeJob('main2', n, 's'); return [j.steps[0].do, j.steps[j.steps.length - 1].do, j.expect.filter((e) => e.rule === 'sameSource').map((e) => e.step).join(',') === '0,' + (j.steps.length - 1)].join(' '); }),
    Array(5).fill('sourceList sourceList true'));
  const pcj = J.makeJob('ahg', 'phase-c', 's');
  check('phase-c (AHG) is checked the same way', [pcj.steps[0].do, pcj.steps[pcj.steps.length - 1].do], ['sourceList', 'sourceList']);
  check('a list check without its evidence (no digest compared) fails', J.evaluate(J.makeJob('main2', 'stage', 's'), { steps: J.makeJob('main2', 'stage', 's').steps.map((s) => (s.do === 'compare' ? c({ identical: true }) : { ok: true })) }).length, 2);
}

if (failures) { console.log(`\n${failures} check(s) FAILED`); process.exit(1); }
console.log('\nAll checks passed.');
