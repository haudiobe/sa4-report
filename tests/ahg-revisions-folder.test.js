/**
 * The revisions folder of an AHG report (2026-12-16): <series>/Inbox/Drafts/, never <series>/Docs/.
 *
 * Root cause (observed live, read-only, 2026-12-16; fixtures/ahg-revisions-folders-2026-12-16.json):
 *   - The Portal's MtgDocURL of every SA4 ad-hoc series names the host ftp.3gpp.org. That host answers every
 *     folder with HTTP 301 to the same path under https://www.3gpp.org/ftp/. The derived drafts folder was on
 *     ftp.3gpp.org, and its check (validateRevisionsUrlCandidate_(), no redirect followed, on purpose) could
 *     never confirm it: no AHG report got its drafts folder automatically, for any SWG.
 *   - <series>/Docs/ holds the ORIGINAL TDocs. Read as the revisions folder, every TDoc of a meeting shows its
 *     own original "<TDoc>.zip" as a revision, and the cache REVIS_<tdoc> keeps it for good.
 *
 * Checked here, on the real Portal answers and the real listings of SA4_MBS (86172, 87018), SA4_RTC (86173, 87020),
 * SA4_Audio (87022), SA4_Plenary (87027), samples of SA4_VIDEO (S4aV) and SA4_RTC (A4aR) drafts and of a main
 * meeting's drafts (TSGS4_138_Calgary/Inbox/Drafts/RTC), compared with the release before where it matters:
 *   1. every series: FTP_BASE stays the Portal's Docs/ folder; the drafts folder is derived on the served host;
 *   2. the derived folder is confirmed by the REAL check against the server's real behaviour (301 / 200), and
 *      a new report stores it with the meeting ID alone -- no folder typed;
 *   3. an original (a bare TDoc file name, any extension, any family) is never a revision of itself -- in Docs/
 *      or in Inbox/Drafts/ (where copies of originals lie); suffixed drafts and successors are as before;
 *   4. the REAL updateRevisions_(): never reads Docs/; drops what an earlier run cached from it or from a folder
 *      no longer read; mixed cells keep their drafts and typed text; a second update changes nothing;
 *   5. a refused folder does not stop the rest of the update, nor the rest of a Save;
 *   6. configuration: Docs/ is never stored; a stored one goes; a cleared folder is found again; a manual one
 *      stays -- in the REAL dialog; one Save and one update repair an affected report, without a rebuild;
 *   7. typed minutes, dispositions and e-mail cells are never touched;
 *   8. main meetings: the folder formula, its drafts and its cache are as before;
 *   9. the fixture holds what was observed;
 *  10. what changed in Code.js and ReportCreator.js (ledger).
 *
 * Run: node tests/ahg-revisions-folder.test.js
 */
const fs = require('fs');
const path = require('path');
const { loadCode, CODE_JS_PATH } = require('./helpers/load-code.js');
const { REPORT_CREATOR_PATH } = require('./helpers/load-template.js');
const { createReport, firstRunFor, plain } = require('./helpers/template-creator.js');
const { configurableReport } = require('./helpers/config-dialog.js');
const { codeWithoutResilientList, creatorWithoutResilientList, codeWithoutAhgRevisionsFolder, creatorWithoutAhgRevisionsFolder, AHG_REVISIONS_SECTION_FUNCTIONS, AHG_REVISIONS_CHANGED_FUNCTIONS, AHG_REVISIONS_CREATOR_CHANGED_FUNCTIONS } = require('./helpers/before-structure-fix.js');

let failures = 0;
function check(name, actual, expected) {
  const a = JSON.stringify(actual), e = JSON.stringify(expected);
  if (a === e) console.log(`  ok   ${name}`); else { failures++; console.log(`  FAIL ${name}\n         expected ${e}\n         actual   ${a}`); }
}

const FX = JSON.parse(fs.readFileSync(path.join(__dirname, 'fixtures', 'ahg-revisions-folders-2026-12-16.json'), 'utf8'));
const WWW = 'https://www.3gpp.org/ftp/';
const SERIES = { 86172: 'SA4_MBS', 87018: 'SA4_MBS', 86173: 'SA4_RTC', 87020: 'SA4_RTC', 85916: 'SA4_Audio', 86174: 'SA4_Audio', 87022: 'SA4_Audio', 87024: 'SA4_VIDEO', 86178: 'SA4_Plenary', 87027: 'SA4_Plenary', 87028: 'SA4_Plenary' };
// The page of www.3gpp.org/ftp/ as served: title "Directory Listing", breadcrumb links <a href=...>, file links <a class="file" href=...>.
// (validateRevisionsUrlCandidateResponse_() accepts it through the breadcrumb links only: it has no "Index of" and no file link starts "<a href=".)
const BREADCRUMB = ['https://www.3gpp.org/', 'https://www.3gpp.org/ftp/', 'https://www.3gpp.org/ftp/TSG_SA/', 'https://www.3gpp.org/ftp/TSG_SA/WG4_CODEC/', 'https://www.3gpp.org/ftp/TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/']
  .map((u) => '<a href="' + u + '">' + u.replace(/\/$/, '').split('/').pop() + '</a>').join(' / ');
const listingOf = (anchors, title) => '<html><head><title>Directory Listing ' + title + '</title></head><body>' + BREADCRUMB + '\n' +
  anchors.map(([href, text]) => '<a class="file" href="' + href + '">' + text + '</a>').join('\n') + '</body></html>';

/** The 3GPP server as observed: ftp.3gpp.org redirects (301), www.3gpp.org/ftp/ serves any letter case of a series folder. */
function server(requests) {
  return { fetch: (url, options) => {
    requests.push([url, plain(options || {})]);
    if (/^https?:\/\/ftp\.3gpp\.org\//i.test(url)) return { getResponseCode: () => 301, getContentText: () => '<html><head><title>301 Moved Permanently</title></head></html>' };
    const m = String(url).match(/3GPP_SA4_AHOC_MTGs\/([^/]+)\/(inbox\/drafts|docs)\/?$/i);
    const lists = m ? Object.keys(FX.lists).map((id) => FX.lists[id]).filter((l) => l.series.toLowerCase() === m[1].toLowerCase()) : [];
    if (!lists.length) return { getResponseCode: () => 404, getContentText: () => 'Not Found' };
    // The meetings of one series share its folders: the listing is all their files (each file once).
    const seen = {};
    const files = [].concat(...lists.map((l) => (/docs/i.test(m[2]) ? l.docs : l.drafts))).filter((a) => !seen[a[0]] && (seen[a[0]] = true));
    return { getResponseCode: () => 200, getContentText: () => listingOf(files, url) };
  } };
}

const s = loadCode().sandbox;
// The release before this change (the ledger take-out of tests/helpers/before-structure-fix.js), to compare with.
const BEFORE_CODE = codeWithoutAhgRevisionsFolder(fs.readFileSync(CODE_JS_PATH, 'utf8').replace(/\r/g, '')).code;
const before = loadCode({ code: BEFORE_CODE }).sandbox;

// ====================================================================
console.log('1. every AHG series: Docs/ from the Portal, the drafts folder derived next to it, on the served host');
Object.keys(FX.getMeetings).forEach((id) => {
  const g = FX.getMeetings[id];
  const ftp = s.normalizeMtgDocUrlToFtpBase_(g.MtgDocURL).ftpBase;
  const drafts = s.deriveRevisionsUrlCandidate_(ftp).revisionsUrlCandidate;
  const series = SERIES[id];
  check(id + ' (' + series + '): FTP_BASE is the series Docs/ folder of the Portal, the drafts folder is ' + series + '/inbox/drafts/ on www.3gpp.org/ftp/',
    [g.Type, new RegExp('/3GPP_SA4_AHOC_MTGs/' + series + '/Docs/$').test(ftp), drafts.indexOf(WWW) === 0, new RegExp('/3GPP_SA4_AHOC_MTGs/' + series + '/inbox/drafts/$').test(drafts)],
    ['AH', true, true, true]);
  check(id + ': the two are told apart (Docs/ is a document folder, the drafts folder is not)',
    [s.revisionsUrlIsDocumentFolder_(ftp, ftp), s.revisionsUrlIsDocumentFolder_(drafts, ftp)], [true, false]);
});
check('the Portal gives SA4_Plenary with and without Docs/ (87027 / 87028): the same folders', [87027, 87028].map((id) => s.deriveRevisionsUrlCandidate_(s.normalizeMtgDocUrlToFtpBase_(FX.getMeetings[id].MtgDocURL).ftpBase).revisionsUrlCandidate),
  [WWW + 'tsg_sa/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_Plenary/inbox/drafts/', WWW + 'tsg_sa/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_Plenary/inbox/drafts/']);
check('the series folders and their drafts folders, as observed (SA4_Plenary in lower case; the server serves any case)', FX._meta.inboxFolders,
  { SA4_MBS: 'Inbox/Drafts', SA4_RTC: 'Inbox/Drafts', SA4_Audio: 'Inbox/Drafts', SA4_VIDEO: 'Inbox/Drafts', SA4_Plenary: 'inbox/drafts' });
check('Docs/ in every spelling is a document folder: ftp or www host, any case, no trailing slash, the meeting\'s own FTP_BASE',
  ['https://ftp.3gpp.org/TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_RTC/Docs/', WWW + 'TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_RTC/Docs', WWW + 'tsg_sa/wg4_codec/3gpp_sa4_ahoc_mtgs/sa4_rtc/docs/',
    'https://ftp.3gpp.org//TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_RTC//Docs/'].map((u) => s.revisionsUrlIsDocumentFolder_(u, FX.getMeetings[87020].MtgDocURL)), [true, true, true, true]);
check('not a document folder: the drafts folders, a main meeting\'s Inbox/Drafts/<SWG>, nothing',
  [WWW + 'TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_RTC/Inbox/Drafts/', 'https://ftp.3gpp.org/TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_RTC/inbox/drafts/',
    WWW + 'tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Inbox/Drafts/RTC', '', null].map((u) => s.revisionsUrlIsDocumentFolder_(u, 'https://www.3gpp.org/ftp/tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Docs/')),
  [false, false, false, false, false]);
check('only https://ftp.3gpp.org/ is mapped; http and other hosts stay what they are',
  ['https://ftp.3gpp.org/a/b/', 'http://ftp.3gpp.org/a/b/', 'https://ftp.example.org/a/', WWW + 'a/'].map((u) => s.servedThreeGppFtpUrl_(u)),
  [WWW + 'a/b/', 'http://ftp.3gpp.org/a/b/', 'https://ftp.example.org/a/', WWW + 'a/']);

// ====================================================================
console.log('2. the derived folder is confirmed by the real check, and a new report gets it from the meeting ID alone');
{
  const requests = [];
  s.UrlFetchApp = server(requests);
  const ftp = s.normalizeMtgDocUrlToFtpBase_(FX.getMeetings[87020].MtgDocURL).ftpBase;
  const before = 'https://ftp.3gpp.org/TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_RTC/inbox/drafts/';
  check('the folder derived before (ftp.3gpp.org): the server redirects, so it was never confirmed', plain(s.validateRevisionsUrlCandidate_(before)), { ok: false, revisionsUrl: null, reason: 'HTTP 301' });
  const now = s.deriveRevisionsUrlCandidate_(ftp).revisionsUrlCandidate;
  check('the folder derived now: confirmed, without following a redirect', [plain(s.validateRevisionsUrlCandidate_(now)), requests[1][1]], [{ ok: true, revisionsUrl: now, reason: null }, { muteHttpExceptions: true, followRedirects: false }]);
}
[['86172', 'SA4_MBS'], ['87018', 'SA4_MBS'], ['86173', 'SA4_RTC'], ['87020', 'SA4_RTC'], ['87022', 'SA4_Audio'], ['87027', 'SA4_Plenary']].forEach(([id, series]) => {
  const g = FX.getMeetings[id];
  const rows = FX.lists[id].tdocs.slice(0, 1).map((t) => ({ id: t, type: 'discussion', revisionOf: null, agendaItem: '1' }));
  const created = createReport([g], rows, id, {});
  const run = firstRunFor(created.description);
  const requests = [];
  run.s.UrlFetchApp = server(requests);
  run.deps.validateRevisionsCandidate = (url) => run.s.validateRevisionsUrlCandidate_(url);
  const setup = run.run();
  const stored = run.docProps.getProperty('REVISIONS_URL');
  check(id + ' (' + series + '), a new report from the meeting ID only: its drafts folder is found and stored, nothing typed',
    [setup.status, setup.revisionsFolder && setup.revisionsFolder.status, new RegExp('^https://www\\.3gpp\\.org/ftp/.*/' + series + '/inbox/drafts/$').test(stored || ''), requests.length,
      run.docProps.getProperty('SA4_REVISIONS_URL_CANDIDATE')],
    ['configured', 'stored', true, 1, null]);
  check(id + ': the report reads it, and its document folder stays the Portal\'s Docs/', [run.s.getMeetingContext_().sources.revisionsUrl === stored, run.docProps.getProperty('FTP_BASE') === s.normalizeMtgDocUrlToFtpBase_(g.MtgDocURL).ftpBase], [true, true]);
});

// ====================================================================
console.log('3. an original is never a revision of itself -- every extension, every family; suffixes and successors stay');
const indexOf = (sandbox, anchors, folder) => sandbox.buildRevisionAnchorIndex_(sandbox.parseAnchors_(listingOf(anchors, folder)), folder);
const filesOf = (ix) => { const out = {}; ix.forEach((drafts, t) => { out[t] = drafts.map((d) => d.fileName).sort(); }); return out; };
const bareIn = (anchors) => anchors.filter(([, f]) => { const p = s.parseDraftAnchor_({ href: WWW + f, text: f }, WWW); return p && s.isBareOriginalTdocFile_(f, p.tdocId); }).map(([, f]) => f);
check('a bare original: one TDoc number of a registered family and one extension -- any extension',
  ['S4aI260126.zip', 'S4aI260126.docx', 'S4aI260126.pdf', 'S4aI260126.doc', 'S4aR260159.zip', 'A4aR260040.docx', 'S4aA260218.zip', 'S4aP260183.pptx', 'S4aV200551.doc', 'S4-261234.zip', 'S4-261234.xlsx', ' S4aR260159.zip ']
    .map((f) => s.isBareOriginalTdocFile_(f)), new Array(12).fill(true));
check('not a bare original: a suffix of any kind, a title, no extension, an unknown family, two extensions',
  ['S4aI260126r01.docx', 'S4aR260158_NOK.docx', 'A4aR260037_NOK_QCOM.docx', 'S4aP260213_R1_MTK.docx', 'S4-261898r01.docx', 'S4-261897_BBC.docx', 'S4-261234-rev2.docx',
    'S4aV200551 VIDEO SWG telco report on Video studies 29th September 2020.doc', 'S4aR260159', 'S4bR260159.zip', 'S4aR260159.docx.zip', 'notes.zip', '', null]
    .map((f) => s.isBareOriginalTdocFile_(f)), new Array(14).fill(false));
check('a revision marker after a dot is no extension (independent review): kept as a draft',
  ['S4-261234.r01', 'S4aR260168.rev2', 'S4aR260168.v2', 'S4aR260168.1'].map((f) => s.isBareOriginalTdocFile_(f)), [false, false, false, false]);
check('with a TDoc: only its OWN original -- the bare file of another TDoc (a successor) is not taken for it',
  [s.isBareOriginalTdocFile_('S4aR260168.zip', 'S4aR260168'), s.isBareOriginalTdocFile_('S4aR260170.zip', 'S4aR260168'), s.isOwnOriginalLine_('S4aR260168.zip', ''), s.isOwnOriginalLine_('S4aR260168.zip', 'S4aR260168')],
  [true, false, false, true]);
check('the index: originals out, drafts and successors each under their own number (parent 260168, successor 260170)',
  filesOf(indexOf(s, [[WWW + 'd/S4aR260168.zip', 'S4aR260168.zip'], [WWW + 'd/S4aR260168r01.docx', 'S4aR260168r01.docx'], [WWW + 'd/S4aR260170.docx', 'S4aR260170.docx'],
    [WWW + 'd/S4aR260170r01.docx', 'S4aR260170r01.docx'], [WWW + 'd/S4aR260168_NOK.pdf', 'S4aR260168_NOK.pdf']], WWW + 'd/')),
  { S4aR260168: ['S4aR260168_NOK.pdf', 'S4aR260168r01.docx'], S4aR260170: ['S4aR260170r01.docx'] });
Object.keys(FX.lists).forEach((id) => {
  const l = FX.lists[id];
  const base = WWW + 'TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/' + l.series + '/';
  const docsNow = filesOf(indexOf(s, l.docs, base + 'Docs/'));
  const docsBefore = filesOf(indexOf(before, l.docs, base + 'Docs/'));
  const docsBeforeCount = Object.keys(docsBefore).reduce((n, t) => n + docsBefore[t].length, 0);
  check(id + ' (' + l.series + '): every file of Docs/ is a bare original of its own TDoc -- read as drafts, it gave ' + docsBeforeCount + ' "revisions" before, none now',
    [l.docs.length > 0, l.docs.every(([, f]) => s.isBareOriginalTdocFile_(f)), docsBeforeCount === l.docs.length, Object.keys(docsNow).length], [true, true, true, 0]);
  const draftsNow = filesOf(indexOf(s, l.drafts, base + 'Inbox/Drafts/'));
  const draftsBefore = filesOf(indexOf(before, l.drafts, base + 'Inbox/Drafts/'));
  const bare = bareIn(l.drafts);
  const expected = {};
  Object.keys(draftsBefore).forEach((t) => { const kept = draftsBefore[t].filter((f) => bare.indexOf(f) === -1); if (kept.length) expected[t] = kept; });
  check(id + ': Inbox/Drafts/ -- every draft as before, only the ' + bare.length + ' bare original(s) left out (' + bare.join(', ') + ')', draftsNow, expected);
});
check('87020 (RTC post 138/1): S4aR260159.zip in Inbox/Drafts/ is a copy of the original (same SHA-256 as Docs/) and is not its revision',
  (() => { const ix = indexOf(s, FX.lists[87020].drafts, WWW + 'x/'); return ['S4aR260168', 'S4aR260158', 'S4aR260159'].map((t) => (ix.get(t) || []).map((d) => d.fileName)); })(),
  [['S4aR260168r01.docx'], ['S4aR260158_NOK.docx'], []]);
check('87022 (Audio post 138/1): no drafts yet -- Docs/ would have shown 19 "revisions"', [FX.lists[87022].drafts.length, FX.lists[87022].docs.length], [0, 19]);
[['videoDrafts', 'SA4_VIDEO/Inbox/Drafts (S4aV)'], ['rtcA4aRDrafts', 'SA4_RTC/Inbox/Drafts (A4aR)'], ['mainCalgaryRtcDrafts', 'TSGS4_138_Calgary/Inbox/Drafts/RTC (main meeting, S4-)']].forEach(([k, label]) => {
  const anchors = FX.samples[k];
  const now = filesOf(indexOf(s, anchors, WWW + 'x/'));
  const was = filesOf(indexOf(before, anchors, WWW + 'x/'));
  const bare = bareIn(anchors);
  const expected = {};
  Object.keys(was).forEach((t) => { const kept = was[t].filter((f) => bare.indexOf(f) === -1); if (kept.length) expected[t] = kept; });
  check(label + ': ' + anchors.length + ' real files, ' + bare.length + ' bare original(s) left out, every other draft as before', [now, bare], [expected, k === 'videoDrafts' ? ['S4aV200610.zip'] : []]);
});

// ====================================================================
console.log('4. the REAL updateRevisions_(): Docs/ is never read; what an earlier run wrote from it goes; typed text stays');
function adhocReport(series, tdocs, props, cellTexts) {
  const ftp = 'https://ftp.3gpp.org/TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/' + series + '/Docs/';
  const l = loadCode({ documentProperties: Object.assign({ MEETING_TYPE: 'adhoc', MEETING_NAME: 'x', REPORT_SUFFIX: 'RTC', FTP_BASE: ftp }, props) });
  const st = l.sandbox;
  const cells = tdocs.map((t, i) => ({ text: (cellTexts || [])[i] || '', links: [] }));
  const others = tdocs.map(() => ({ minutes: { text: 'Presented by the source. Agreed to revise.', links: [] }, disposition: { text: 'revised', links: [] }, email: { text: '[RTC] thread', links: [] } }));
  const cellOf = (c) => ({ getText: () => c.text, setText: (t) => { c.text = String(t); c.links = []; }, editAsText: () => ({ setLinkUrl: (a, b, u) => c.links.push(u), setBold() {}, setForegroundColor() {} }) });
  const tables = tdocs.map((t, i) => {
    const rows = [['TDoc', t], ['Title', 't'], ['Source', ''], ['Contact', ''], ['Agenda Item', '1'], ['E-mail Discussion', others[i].email], ['Revisions', cells[i]], ['Minutes', others[i].minutes], ['Disposition', others[i].disposition], ['Status', 'available']]
      .map((r) => r.map((v) => cellOf(typeof v === 'string' ? { text: v, links: [] } : v)));
    return { getType: () => 'TABLE', getNumRows: () => rows.length, getRow: (k) => ({ getNumCells: () => 2, getCell: (j) => rows[k][j] }), getCell: (a, b) => rows[a][b], appendTableRow() {}, removeRow() {} };
  });
  const body = { getTables: () => tables, getNumChildren: () => tables.length, getChild: (i) => tables[i], getChildIndex: (t) => tables.indexOf(t), insertTable() { throw new Error('no table may be inserted'); } };
  st.DocumentApp.getActiveDocument = () => ({ getBody: () => body, getId: () => 'doc' });
  const requests = [];
  const warnings = [];
  st.UrlFetchApp = { fetch: (u, o) => server(requests).fetch(servedForFollow(u), o) };
  const realWarn = st.warn_;
  st.warn_ = (cfg, m) => { warnings.push(String(m)); return realWarn(cfg, m); };
  const revis = () => tdocs.map((t) => Object.values(JSON.parse(l.docProps.getProperty('REVIS_' + t) || '{}')).map((v) => v.text).sort());
  return { st, cells, others, requests, warnings, revis, props: l.docProps, update: () => st.updateRevisions_(st.getCollectorConfig_()) };
}
// safeFetch_ follows redirects (UrlFetchApp does): a request to ftp.3gpp.org arrives at www.3gpp.org/ftp/.
const servedForFollow = (u) => String(u).replace(/^https:\/\/ftp\.3gpp\.org\/+/i, WWW);
const RTC = WWW + 'TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_RTC/';
const RTC_DRAFTS = RTC + 'inbox/drafts/';
const PICK = ['S4aR260168', 'S4aR260160', 'S4aR260158', 'S4aR260159'];
const cachedOriginals = () => { const c = {}; PICK.forEach((t) => { c['REVIS_' + t] = JSON.stringify({ [t + '.zip']: { text: t + '.zip', link: RTC + 'Docs/' + t + '.zip' } }); }); return c; };
{
  const docsUrl = 'https://ftp.3gpp.org/TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_RTC/Docs/';
  const r = adhocReport('SA4_RTC', PICK, { REVISIONS_URL: docsUrl });
  r.update();
  check('REVISIONS_URL = the Docs/ folder: nothing is fetched, no cell is written, nothing is cached', [r.requests.length, r.cells.map((c) => c.text), r.props.getKeys().filter((k) => /^REVIS_/.test(k))], [0, ['', '', '', ''], []]);
  check('... and the refusal is logged, saying why and what to do', [r.warnings.length, /is the document folder \(Docs\/\).*Inbox\/Drafts/.test(r.warnings[0])], [1, true]);

  // An affected report: an earlier release read Docs/, cached the originals and wrote them into the cells.
  const fixed = adhocReport('SA4_RTC', PICK, Object.assign({ REVISIONS_URL: RTC_DRAFTS }, cachedOriginals()), PICK.map((t) => t + '.zip'));
  fixed.update();
  check('the folder corrected: the drafts folder is read once', fixed.requests.map((q) => q[0]), [RTC_DRAFTS]);
  check('the originals cached from Docs/ are gone (S4aR260159.zip of Inbox/Drafts/ too); the real drafts are in the cache', fixed.revis(),
    [['S4aR260168r01.docx'], [], ['S4aR260158_NOK.docx'], []]);
  check('the cells: drafts where there are drafts, "No revisions available." where there are none -- no original left', fixed.cells.map((c) => c.text),
    ['S4aR260168r01.docx', 'No revisions available.', 'S4aR260158_NOK.docx', 'No revisions available.']);
  check('the draft links point into Inbox/Drafts/', [fixed.cells[0].links.every((u) => /\/SA4_RTC\/Inbox\/Drafts\/S4aR260168r01\.docx$/.test(u)), fixed.cells[0].links.length > 0], [true, true]);
  check('Minutes, Disposition and E-mail Discussion are not touched', fixed.others.map((o) => [o.minutes.text, o.disposition.text, o.email.text]), PICK.map(() => ['Presented by the source. Agreed to revise.', 'revised', '[RTC] thread']));
  const cellsAfterFirst = fixed.cells.map((c) => c.text), cacheAfterFirst = fixed.revis();
  fixed.update();
  check('a second update: the same cells, the same cache (idempotent), one more read of the folder', [fixed.cells.map((c) => c.text), fixed.revis(), fixed.requests.length], [cellsAfterFirst, cacheAfterFirst, 2]);
}
{
  // Mixed cells: a real draft, the wrong original and text typed by hand, in one cell.
  const mixed = ['S4aR260168.zip\nS4aR260168r01.docx\nAgreed offline: r01 is the basis', 'S4aR260160.zip\nDiscussed offline with the rapporteur', 'S4aR260158.zip', 'See S4aR260159 discussion in the call'];
  const r = adhocReport('SA4_RTC', PICK, Object.assign({ REVISIONS_URL: RTC_DRAFTS }, cachedOriginals()), mixed);
  r.update();
  check('mixed cells (slow path): the wrong original goes; the draft and the typed text stay; a typed note naming a TDoc stays', r.cells.map((c) => c.text),
    ['S4aR260168r01.docx\nAgreed offline: r01 is the basis', 'Discussed offline with the rapporteur', 'S4aR260158_NOK.docx', 'See S4aR260159 discussion in the call']);
  const once = r.cells.map((c) => c.text);
  r.update();
  check('... and a second update changes nothing', r.cells.map((c) => c.text), once);
  check('mixed cells (an update from the snapshot, plannedRevisionsCell_()): the same outcome',
    [plain(s.plannedRevisionsCell_(mixed[0], [{ text: 'S4aR260168r01.docx', link: RTC + 'Inbox/Drafts/S4aR260168r01.docx' }, { text: 'S4aR260168.zip', link: RTC + 'Docs/S4aR260168.zip' }], 'write', 'S4aR260168')).text,
      plain(s.plannedRevisionsCell_(mixed[1], [], 'write', 'S4aR260160')),
      plain(s.plannedRevisionsCell_('S4aR260160.zip', [], 'write', 'S4aR260160')),
      s.plannedRevisionsCell_('Discussed offline with the rapporteur', [], 'write', 'S4aR260160'),
      s.plannedRevisionsCell_(mixed[3], [], 'write', 'S4aR260159')],
    ['S4aR260168r01.docx\nAgreed offline: r01 is the basis', { text: 'Discussed offline with the rapporteur', entries: [] }, { text: 'No revisions available.', entries: [] }, null, null]);
  check('a successor\'s bare file in a parent\'s cell is not the parent\'s own original: kept, as typed text was before (only OWN originals go)',
    plain(s.plannedRevisionsCell_('S4aR260170.zip', [], 'write', 'S4aR260168')), null);
}
{
  // The cache, scoped to the folders the report reads now.
  const store = () => ({
    own: { text: 'S4aR260168.zip', link: RTC + 'Inbox/Drafts/S4aR260168.zip' },
    docs: { text: 'S4aR260168_x.zip', link: 'https://ftp.3gpp.org/TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_RTC/Docs/S4aR260168_x.zip' },
    draft: { text: 'S4aR260168r01.docx', link: RTC + 'Inbox/Drafts/S4aR260168r01.docx' },
    draftOtherCase: { text: 'S4aR260168r02.docx', link: 'https://www.3gpp.org/ftp/tsg_sa/wg4_codec/3gpp_sa4_ahoc_mtgs/sa4_rtc/INBOX/DRAFTS/S4aR260168r02.docx' },
    oldFolder: { text: 'S4aR260168r09.docx', link: WWW + 'TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_MBS/Inbox/Drafts/S4aR260168r09.docx' },
    linked: { text: 'S4aR260168r03.docx', link: WWW + 'tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Inbox/Drafts/RTC/S4aR260168r03.docx' },
    local: { text: 'S4aR260168r04.docx', link: 'http://10.10.10.10/ftp/Inbox/Drafts/S4aR260168r04.docx' },
    nolink: { text: 'S4aR260168r05.docx' }
  });
  const docs = 'https://ftp.3gpp.org/TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_RTC/Docs/';
  const run = (folders) => { const st = store(); const n = s.scopeStoredRevisions_(st, 'S4aR260168', docs, folders); return [n, Object.keys(st), s.scopeStoredRevisions_(st, 'S4aR260168', docs, folders)]; };
  check('the folder changed (from SA4_MBS to SA4_RTC drafts): the own original, the Docs/ file and the old folder\'s file go; drafts in any case spelling, the meeting-room server and a link-less entry stay; a second run drops none',
    run([RTC_DRAFTS]), [4, ['draft', 'draftOtherCase', 'local', 'nolink'], 0]);
  check('a folder typed with a space or "_" and its links listed percent-encoded are the same folder (independent review)',
    [s.linkIsInFolders_(WWW + 'tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Inbox/Drafts/Video%20SWG/S4-261600r1.docx', [WWW + 'tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Inbox/Drafts/Video SWG/']),
      s.linkIsInFolders_(WWW + 'TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4%5FMBS/Inbox/Drafts/S4aI260126r01.docx', [WWW + 'TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_MBS/inbox/drafts/']),
      s.linkIsInFolders_(WWW + 'TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_MBS/Inbox/Drafts/%E0%A4%A.docx', [RTC_DRAFTS])], [true, true, false]);
  check('a linked meeting\'s drafts folder is one of the folders: its drafts stay',
    run([RTC_DRAFTS, WWW + 'tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Inbox/Drafts/RTC']), [3, ['draft', 'draftOtherCase', 'linked', 'local', 'nolink'], 0]);
  check('the linked meetings cannot be read (folders unknown): nothing is dropped for its folder -- only the own original and the Docs/ file',
    run(null), [2, ['draft', 'draftOtherCase', 'oldFolder', 'linked', 'local', 'nolink'], 0]);
  const linked = loadCode({ documentProperties: { MEETING_TYPE: 'adhoc', FTP_BASE: docs } }).sandbox;
  linked.hasLinkedMeetings_ = () => true;
  linked.readLinkedMeetings_ = () => ({ sources: [{ key: 'A', revisionsUrl: WWW + 'tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Inbox/Drafts/RTC' }, { key: 'B', revisionsUrl: docs }, { key: 'C', revisionsUrl: '' }] });
  const broken = loadCode({ documentProperties: { MEETING_TYPE: 'adhoc', FTP_BASE: docs } }).sandbox;
  broken.hasLinkedMeetings_ = () => true;
  broken.readLinkedMeetings_ = () => { throw new Error('bad LINKED_MEETINGS'); };
  check('revisionsCacheFoldersOf_(): the folder read now and the drafts folders of the linked meetings (never a linked Docs/); null when they cannot be read',
    [plain(linked.revisionsCacheFoldersOf_(RTC_DRAFTS, undefined)), broken.revisionsCacheFoldersOf_(RTC_DRAFTS, undefined), plain(s.revisionsCacheFoldersOf_(RTC_DRAFTS, undefined))],
    [[RTC_DRAFTS, WWW + 'tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Inbox/Drafts/RTC'], null, [RTC_DRAFTS]]);
  // The real update, after the folder changed: what the old folder gave goes from the cell too.
  const moved = adhocReport('SA4_RTC', ['S4aR260168'], { REVISIONS_URL: RTC_DRAFTS, REVIS_S4aR260168: JSON.stringify({ old: store().oldFolder }) }, ['S4aR260168r09.docx']);
  moved.update();
  check('the real update after the folder changed: the old folder\'s entry leaves the cache and the cell; the drafts of the new folder are shown',
    [moved.revis(), moved.cells[0].text], [[['S4aR260168r01.docx']], 'S4aR260168r01.docx']);
}

// ====================================================================
console.log('5. a refused folder does not stop the rest of the update');
{
  const r = adhocReport('SA4_RTC', PICK, { REVISIONS_URL: 'https://ftp.3gpp.org/TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_RTC/Docs/' });
  let mails = 0;
  r.st.checkRSSFeed_ = () => { mails++; };
  const out = plain(r.st.collectorUpdate_());
  check('the real collectorUpdate_(): the e-mail discussions are collected, the revisions step ends without failure, nothing is read from Docs/', [mails, out.failures, r.requests.length, r.warnings.length], [1, [], 0, 1]);
  r.st.checkRSSFeed_ = () => { throw new Error('mail server down'); };
  check('... and the other way round: a failed e-mail step does not keep the revisions from being looked at', [plain(r.st.collectorUpdate_()).failures.map((f) => f.step), r.warnings.length], [['e-mail discussions'], 3]);
  const g = FX.getMeetings[87020];
  const docs = s.normalizeMtgDocUrlToFtpBase_(g.MtgDocURL).ftpBase;
  const l = loadCode({ documentProperties: { MEETING_TYPE: 'adhoc', FTP_BASE: docs, REPORT_SUFFIX: 'RTC', MEETING_NAME: 'old name' } });
  l.sandbox.persistConfigurationSettings_({ meetingId: '87020', meetingType: 'adhoc', meetingName: 'RTC SWG post 138/1', reportType: 'RTC', mailingListMode: 'derived', apiTokenAction: 'keep', revisionsUrl: docs });
  check('a Save with the Docs/ folder typed: everything else is saved, only the folder is not', [l.docProps.getProperty('MEETING_ID'), l.docProps.getProperty('MEETING_NAME'), l.docProps.getProperty('REVISIONS_URL')],
    ['87020', 'RTC SWG post 138/1', null]);
}

// ====================================================================
console.log('6. configuration: a Docs/ folder is not stored, a stored one goes, a cleared one is found again, a manual one stays');
{
  const g = FX.getMeetings[87020];
  const docs = s.normalizeMtgDocUrlToFtpBase_(g.MtgDocURL).ftpBase;
  const drafts = s.deriveRevisionsUrlCandidate_(docs).revisionsUrlCandidate;
  const save = (props, revisionsUrl, mode) => { const l = loadCode({ documentProperties: Object.assign({ MEETING_TYPE: 'adhoc', FTP_BASE: docs, REPORT_SUFFIX: 'RTC' }, props) });
    l.sandbox.persistConfigurationSettings_({ meetingId: '87020', meetingType: 'adhoc', reportType: 'RTC', mailingListMode: 'derived', apiTokenAction: 'keep', revisionsUrl: revisionsUrl, revisionsUrlMode: mode });
    return l.docProps.getProperty('REVISIONS_URL'); };
  const manual = RTC + 'Inbox/Drafts/Session_2/';
  check('Save with the Docs/ folder typed: not stored', save({}, docs), null);
  check('Save with a Docs/ folder stored before: removed (so the drafts folder can be found again)', save({ REVISIONS_URL: docs }, ''), null);
  check('Save with the drafts folder: stored; a stored drafts folder is kept', [save({}, drafts), save({ REVISIONS_URL: drafts }, '')], [drafts, drafts]);
  check('a manual folder: stored, and kept by a Save that leaves the field as it is (with or without the dialog\'s mode)',
    [save({}, manual), save({ REVISIONS_URL: manual }, manual, 'keep'), save({ REVISIONS_URL: manual }, '')], [manual, manual, manual]);
  check('a stored folder cleared in the dialog (mode "clear"): removed -- a blank field from another caller keeps it (ARCH-012)',
    [save({ REVISIONS_URL: manual }, '', 'clear'), save({ REVISIONS_URL: manual }, '', 'keep'), save({ REVISIONS_URL: manual }, manual, 'clear')], [null, manual, manual]);
  const resolved = { id: 87020, meeting: { type: 'adhoc', name: 'x' }, sources: { ftpBase: docs, revisionsUrl: null, revisionsUrlCandidate: drafts }, documents: null, warnings: [], unresolved: [] };
  check('the dialog: a stored Docs/ folder is not shown as the folder; the drafts folder is proposed for review',
    plain(s.computeResolvedMeetingPreview_({ REVISIONS_URL: docs, FTP_BASE: docs, MEETING_TYPE: 'adhoc' }, resolved).revisionsUrl), { value: drafts, source: 'candidate' });
  check('the dialog: a stored drafts folder stays', plain(s.computeResolvedMeetingPreview_({ REVISIONS_URL: drafts, FTP_BASE: docs }, resolved).revisionsUrl), { value: drafts, source: 'existing' });
  const created = createReport([g], [{ id: 'S4aR260158', type: 'discussion', revisionOf: null, agendaItem: '4.4' }], '87020', {});
  const run = firstRunFor(created.description);
  const store = { REVISIONS_URL: docs, MEETING_TYPE: 'adhoc', FTP_BASE: docs };
  const props = { getProperty: (k) => (k in store ? store[k] : null), setProperty: (k, v) => { store[k] = v; }, deleteProperty: (k) => { delete store[k]; } };
  const asked = [];
  const out = plain(run.s.confirmAdhocRevisionsFolderWith_({ documentProperties: props, validateRevisionsCandidate: (u) => { asked.push(u); return { ok: true, reason: null }; } }, { meetingType: 'adhoc', ftpBase: docs }));
  check('the creator (Finish Report Setup, a Save): a stored Docs/ folder is not "kept"; the drafts folder is asked for and stored', [out.status, asked, store.REVISIONS_URL], ['stored', [drafts], drafts]);
}
// The REAL Configure Meeting dialog (its client script), in a template report set up for 87020.
const setUp87020 = (extra) => {
  const g = FX.getMeetings[87020];
  const created = createReport([g], FX.lists[87020].tdocs.slice(0, 1).map((t) => ({ id: t, type: 'discussion', revisionOf: null, agendaItem: '1' })), '87020', {});
  const run = firstRunFor(created.description);
  run.s.UrlFetchApp = server([]);
  run.deps.validateRevisionsCandidate = (url) => run.s.validateRevisionsUrlCandidate_(url);
  run.run();
  return Object.assign(plain(run.docProps._store), extra);
};
const dialogFor = (props) => {
  const r = configurableReport({ props: props, meetings: { 87020: [FX.getMeetings[87020]] }, rows: [], network: (url, options) => { const a = server([]).fetch(url, options); return { status: a.getResponseCode(), text: a.getContentText() }; } });
  r.draftsAsked = () => r.requests.filter((u) => /inbox\/drafts/i.test(u));
  return r;
};
{
  const props = setUp87020({});
  const drafts = props.REVISIONS_URL;
  check('a report set up from 87020 alone has the drafts folder', drafts, RTC_DRAFTS);
  const manual = RTC + 'Inbox/Drafts/Session_2/';
  const kept = dialogFor(Object.assign({}, props, { REVISIONS_URL: manual }));
  const keptPage = kept.open();
  check('the dialog shows a manual folder; Save leaves it, and asks for nothing', [keptPage.fields.revisionsUrl.value, (keptPage.save(), kept.docProps.getProperty('REVISIONS_URL')), kept.draftsAsked(), keptPage.sent[0].revisionsUrlMode],
    [manual, manual, [], 'keep']);
  const cleared = dialogFor(Object.assign({}, props, { REVISIONS_URL: manual }));
  const clearedPage = cleared.open();
  clearedPage.fields.revisionsUrl.value = '';
  clearedPage.save();
  check('the field cleared and saved: the manual folder is removed, the drafts folder is found again (one request) and stored',
    [clearedPage.sent[0].revisionsUrlMode, cleared.docProps.getProperty('REVISIONS_URL'), cleared.draftsAsked().length], ['clear', RTC_DRAFTS, 1]);
  const wrong = dialogFor(Object.assign({}, props, { REVISIONS_URL: 'https://ftp.3gpp.org/TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_RTC/Docs/' }));
  const wrongPage = wrong.open();
  wrongPage.save();
  check('an affected report (Docs/ stored): one Save as it is replaces it with the drafts folder', [wrong.docProps.getProperty('REVISIONS_URL'), wrong.draftsAsked().length, /Configuration saved\./.test(wrongPage.alerts[0])], [RTC_DRAFTS, 1, true]);

  // ... and one normal update after that Save repairs the report: no rebuild.
  const after = plain(wrong.docProps._store);
  const cache = cachedOriginals();
  const repaired = adhocReport('SA4_RTC', PICK, Object.assign({}, cache, { REVISIONS_URL: after.REVISIONS_URL, FTP_BASE: after.FTP_BASE }), ['S4aR260168.zip', 'S4aR260160.zip\nDiscussed offline', 'S4aR260158.zip', 'S4aR260159.zip']);
  repaired.update();
  check('one Save + one update repair the report: originals gone from cells and cache, drafts shown, typed text kept',
    [repaired.cells.map((c) => c.text), repaired.revis()],
    [['S4aR260168r01.docx', 'Discussed offline', 'S4aR260158_NOK.docx', 'No revisions available.'], [['S4aR260168r01.docx'], [], ['S4aR260158_NOK.docx'], []]]);
}

// ====================================================================
console.log('7. reports with minutes: the cleanup touches the Revisions cells only');
{
  const r = adhocReport('SA4_RTC', PICK, Object.assign({ REVISIONS_URL: RTC_DRAFTS }, cachedOriginals()), PICK.map((t) => t + '.zip'));
  r.others[0].minutes.text = 'Nokia presented. Ericsson asked about the SDP offer.\nRevised in S4aR260168r01.';
  r.others[1].disposition.text = 'noted';
  r.others[2].email.text = '[RTC] S4aR260158 thread (3 messages)';
  const before = r.others.map((o) => [o.minutes.text, o.disposition.text, o.email.text]);
  r.update();
  r.update();
  check('typed minutes, dispositions and e-mail cells are exactly as they were after two updates', r.others.map((o) => [o.minutes.text, o.disposition.text, o.email.text]), before);
}

// ====================================================================
console.log('8. main meetings: unchanged');
{
  const main = loadCode({ documentProperties: { MEETING_TYPE: 'main', REPORT_SUFFIX: 'RTC', MEETING_FOLDER: 'TSGS4_138_Calgary', MEETING_NUMBER: '138', FTP_BASE: 'https://www.3gpp.org/ftp/tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Docs/' } }).sandbox;
  const url = main.getMeetingContext_().sources.revisionsUrl;
  check('the main-meeting folder is still Inbox/Drafts/<SWG> of the meeting (observed: 200 for all five SWGs)', url, 'https://www.3gpp.org/ftp/tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Inbox/Drafts/RTC');
  check('it is not refused, and its drafts are not dropped as originals', [main.revisionsFolderRefusal_(url, main.getMeetingContext_().sources.ftpBase),
    main.linkIsInDocumentFolder_(url + '/S4-261234r1.docx', main.getMeetingContext_().sources.ftpBase)], ['', false]);
  const withStored = loadCode({ documentProperties: { MEETING_TYPE: 'main', REPORT_SUFFIX: 'RTC', MEETING_FOLDER: 'TSGS4_138_Calgary', MEETING_NUMBER: '138',
    FTP_BASE: 'https://www.3gpp.org/ftp/tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Docs/', REVISIONS_URL: 'https://www.3gpp.org/ftp/tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Docs/' } }).sandbox;
  check('a main meeting reads its formula, as before, whatever REVISIONS_URL holds', withStored.getMeetingContext_().sources.revisionsUrl, url);
  const sample = FX.samples.mainCalgaryRtcDrafts;
  check('the real Calgary RTC drafts listing (' + sample.length + ' files): the same index as the release before', filesOf(indexOf(main, sample, url + '/')), filesOf(indexOf(before, sample, url + '/')));
  const cached = {};
  sample.forEach(([href, f]) => { const p = main.parseDraftAnchor_({ href: href, text: f }, url + '/'); if (p) (cached[p.tdocId] = cached[p.tdocId] || {})[f] = { text: f, link: href }; });
  const kept = Object.keys(cached).map((t) => { const st = JSON.parse(JSON.stringify(cached[t])); main.scopeStoredRevisions_(st, t, main.getMeetingContext_().sources.ftpBase, main.revisionsCacheFoldersOf_(url, undefined)); return Object.keys(st).length; })
    .reduce((a, b) => a + b, 0);
  check('its cache: every cached Calgary draft stays', kept, Object.keys(cached).reduce((n, t) => n + Object.keys(cached[t]).length, 0));
}

// ====================================================================
console.log('9. the fixture is the real observation');
check('meetings: MBS 86172/87018, RTC 86173/87020, Audio 85916/86174/87022, Video 87024, 6G 86178/87027/87028 -- all Type AH on ftp.3gpp.org',
  Object.keys(FX.getMeetings).map((id) => [id, FX.getMeetings[id].Type, /^https:\/\/ftp\.3gpp\.org\//.test(FX.getMeetings[id].MtgDocURL)]).every(([, t, h]) => t === 'AH' && h), true);
check('listings: 6 meetings, and samples of S4aV, A4aR and a main meeting', [Object.keys(FX.lists).sort(), Object.keys(FX.samples).filter((k) => k[0] !== '_').sort()],
  [['86172', '86173', '87018', '87020', '87022', '87027'], ['mainCalgaryRtcDrafts', 'rtcA4aRDrafts', 'videoDrafts']]);

// ====================================================================
console.log('10. what changed (ledger)');
{
  // The resilient TDoc list (2.33.0) came after: this layer is compared without it.
  const now = codeWithoutResilientList(fs.readFileSync(CODE_JS_PATH, 'utf8').replace(/\r/g, '')).code;
  const view = codeWithoutAhgRevisionsFolder(now);
  check('the take-out finds every change exactly once', view.problems, []);
  const names = (code) => (code.match(/^function ([A-Za-z0-9_$]+)\(/gm) || []).map((l) => l.slice(9, -1));
  const bodyOf = (code, name) => { const at = code.indexOf('\nfunction ' + name + '('); return code.slice(at, code.indexOf('\n}\n', at)); };
  const before = names(view.code);
  check('the new functions are those of the section', names(now).filter((n) => before.indexOf(n) === -1).sort(), AHG_REVISIONS_SECTION_FUNCTIONS.slice().sort());
  check('the changed functions', before.filter((n) => bodyOf(now, n) !== bodyOf(view.code, n)).sort(), AHG_REVISIONS_CHANGED_FUNCTIONS.slice().sort());
  const creatorNow = creatorWithoutResilientList(fs.readFileSync(REPORT_CREATOR_PATH, 'utf8').replace(/\r/g, '')).code;
  const creatorView = creatorWithoutAhgRevisionsFolder(creatorNow);
  check('ReportCreator.js: one change, in confirmAdhocRevisionsFolderWith_', [creatorView.problems, names(creatorNow).filter((n) => bodyOf(creatorNow, n) !== bodyOf(creatorView.code, n))],
    [[], AHG_REVISIONS_CREATOR_CHANGED_FUNCTIONS]);
  check('untouched: the anchor parser, the revision matching, the FTP_BASE normalization, the main-meeting formula',
    ['parseAnchors_', 'parseDraftAnchor_', 'normalizeMtgDocUrlToFtpBase_', 'getReportConfig_', 'getMeetingContext_', 'validateRevisionsUrlCandidate_', 'resolveLocalRevisionsUrl_']
      .filter((n) => bodyOf(now, n) !== bodyOf(view.code, n)), []);
}

console.log(failures ? `\n${failures} check(s) FAILED` : '\nAll AHG revisions-folder checks passed.');
process.exit(failures ? 1 : 0);
