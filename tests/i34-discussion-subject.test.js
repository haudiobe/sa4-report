#!/usr/bin/env node
/**
 * Issue #34 (Code.js 2.31.0, after T-2026.10.35):
 *
 *  A. the subject of a discussion e-mail: "[<TDoc>]" always, the rest optional
 *     (label, title, work/study item, agenda item, deadline), two layouts,
 *     a report default and a per-e-mail override;
 *  B. the dialog: controls, preview by the server's own code, From/To/Reply-To;
 *  C. the generated .eml: subject, routing and MIME as before;
 *  D. deadline time zones: CET, CEST and UTC, CET/CEST must fit the date;
 *  E. a report created with "Create New SA4 Report" starts with
 *     TITLE_SYNC_MODE=review; an explicit value stays; repeated runs keep it.
 *
 * Nothing live is used; all ids are synthetic.
 */

const fs = require('fs');
const path = require('path');
const vm = require('vm');
const { loadCode } = require('./helpers/load-code.js');
const { installExportStubs, blobText } = require('./helpers/email-export-stubs.js');
const { REPORT_CREATOR_PATH } = require('./helpers/load-template.js');
const { createReport, firstRunFor } = require('./helpers/template-creator.js');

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

const SENDER = 'reporter@example.com';
const DEADLINE = { date: '2026-11-20', time: '17:00', tz: 'CET' };
const DEADLINE_V = { valid: true, date: '2026-11-20', time: '17:00', tz: 'CET' };
const TITLE_3DGS = '[FS_3DGS_MED] IEEE P3911 ongoing standardization activities';
const MAIN_AUDIO = { MEETING_TYPE: 'main', REPORT_SUFFIX: 'Audio', MEETING_ID: '60900', DISCUSSION_EMAIL_SENDER: SENDER };
const FS_6G_MED = {
  MEETING_TYPE: 'adhoc', REPORT_SUFFIX: '6G', MAILING_LIST: '3GPP_TSG_SA4_FS_6G_MED',
  REVISIONS_URL: 'https://www.3gpp.org/ftp/tsg_sa/WG4_CODEC/Ad-hoc_FS_6G_MED/Inbox/Drafts/', DISCUSSION_EMAIL_SENDER: SENDER
};

// A report TDoc table with plain-text cells (label/value rows).
function table(rows) {
  const cell = (text) => {
    const lines = String(text).split('\n').map((line) => {
      const t = { getText: () => line, getTextAttributeIndices: () => [0], isBold: () => false, isItalic: () => false, isUnderline: () => false, getLinkUrl: () => null };
      const p = { getType: () => 'PARAGRAPH', asParagraph: () => p, editAsText: () => t, getText: () => line };
      return p;
    });
    return { getText: () => String(text), getNumChildren: () => lines.length, getChild: (i) => lines[i] };
  };
  const trows = rows.map((r) => { const cells = r.map(cell); return { getNumCells: () => cells.length, getCell: (i) => cells[i] }; });
  return { getType: () => 'TABLE', getNumRows: () => trows.length, getRow: (i) => trows[i], getCell: (r, c) => trows[r].getCell(c) };
}
function tdocTable(id, title, agendaItem) {
  return table([['TDoc', id], ['Title', title], ['Source', 'Example Inc.'], ['Agenda Item', agendaItem], ['Type/For', 'discussion / Discussion'],
    ['E-mail Discussion', 'No e-mail discussion.'], ['Revisions', ''], ['Minutes', ''], ['Disposition', ''], ['Status', 'available']]);
}
function setup(props, tables) {
  const loaded = loadCode({ documentProperties: props });
  const s = installExportStubs(loaded.sandbox);
  s.DocumentApp.getActiveDocument = () => ({ getBody: () => ({ getTables: () => tables }), getId: () => 'FAKE_DOC' });
  const files = [];
  const folder = { createFile: (blob) => { files.push(blob); return { getUrl: () => 'https://drive.example.invalid/' + files.length }; } };
  s.DriveApp = { getFoldersByName: () => ({ hasNext: () => false, next: () => null }), createFolder: () => folder };
  const emls = () => files.filter((b) => /\.eml$/.test(b.getName())).map((b) => ({ name: b.getName(), text: blobText(b) }));
  return { s, docProps: loaded.docProps, files, emls };
}
const header = (eml, name) => { const m = new RegExp('^' + name + ': (.*(?:\\r\\n .*)*)$', 'm').exec(eml.split('\r\n\r\n')[0]); return m ? m[1] : null; };
const decodeWords = (v) => v.split('\r\n ').map((w) => {
  const m = /^=\?UTF-8\?B\?([A-Za-z0-9+/=]+)\?=$/.exec(w);
  return m ? Buffer.from(m[1], 'base64') : Buffer.from(w);
}).reduce((a, b) => Buffer.concat([a, b]), Buffer.alloc(0)).toString('utf8');

const { sandbox: S } = loadCode();
const plain = (v) => JSON.parse(JSON.stringify(v));
const DEFAULTS = plain(S.normalizeDiscussionSubjectSettings_(null));
const withSettings = (o) => plain(S.normalizeDiscussionSubjectSettings_(Object.assign({}, DEFAULTS, o)));
const compose = (input, settings) => S.composeDiscussionEmailSubject_(input, settings || DEFAULTS);

// =================================================== A. the subject ====

console.log('A. subject: the TDoc number is mandatory, the rest optional');
check('the default settings', DEFAULTS, { layout: 'compact', label: 'Discussion', title: true, workItem: false, agendaItem: false, deadline: false });
check('the issue example (default)', compose({ tdoc: 'S4-261935', title: TITLE_3DGS, workItem: 'FS_3DGS_MED', agendaItem: '9.4', deadline: DEADLINE_V }),
  '[S4-261935] Discussion: [FS_3DGS_MED] IEEE P3911 ongoing standardization activities');
const allOff = withSettings({ label: '', title: false, workItem: false, agendaItem: false, deadline: false });
check('everything switched off: the TDoc number stays', compose({ tdoc: 'S4-261935', title: TITLE_3DGS, agendaItem: '9.4', deadline: DEADLINE_V }, allOff), '[S4-261935]');
check('label only', compose({ tdoc: 'S4-261935', title: TITLE_3DGS }, withSettings({ title: false })), '[S4-261935] Discussion');
check('custom label', compose({ tdoc: 'S4-261935', title: 'T' }, withSettings({ label: 'Email discussion' })), '[S4-261935] Email discussion: T');
check('no label: the title follows the TDoc', compose({ tdoc: 'S4-261935', title: 'T' }, withSettings({ label: '' })), '[S4-261935] T');
const all = withSettings({ workItem: true, agendaItem: true, deadline: true });
check('all parts (compact)', compose({ tdoc: 'S4-261936', title: 'Plain title', workItem: 'FS_3DGS_MED', agendaItem: '9.4', deadline: DEADLINE_V }, all),
  '[S4-261936] Discussion: [FS_3DGS_MED] Plain title - AI 9.4 - Deadline: 2026-11-20 17:00 CET');
check('agenda item kept textually ("5.10", never 5.1)', compose({ tdoc: 'S4-261936', title: 'T', agendaItem: '5.10' }, withSettings({ agendaItem: true })), '[S4-261936] Discussion: T - AI 5.10');
check('deadline in UTC', compose({ tdoc: 'S4-261936', title: 'T', deadline: { date: '2026-11-20', time: '16:00', tz: 'UTC' } }, withSettings({ deadline: true })),
  '[S4-261936] Discussion: T - Deadline: 2026-11-20 16:00 UTC');

console.log('A. missing metadata: a part switched on without a value is left out');
check('no title, no agenda item, no deadline, no work item',
  compose({ tdoc: 'S4-261937', title: '', agendaItem: '', deadline: null, workItem: '' }, all), '[S4-261937] Discussion');
check('no deadline yet', compose({ tdoc: 'S4-261937', title: 'T', agendaItem: '9.4', deadline: null }, all), '[S4-261937] Discussion: T - AI 9.4');
check('incomplete deadline', compose({ tdoc: 'S4-261937', title: 'T', deadline: { date: '2026-11-20', time: '', tz: 'CET' } }, all), '[S4-261937] Discussion: T');

console.log('A. work/study item: never twice');
check('work item already at the start of the title', compose({ tdoc: 'S4-261935', title: TITLE_3DGS, workItem: 'FS_3DGS_MED' }, withSettings({ workItem: true })),
  '[S4-261935] Discussion: ' + TITLE_3DGS);
check('work item already in the title, other case and position', compose({ tdoc: 'S4-261935', title: 'LS on [fs_3dgs_med] progress', workItem: '[FS_3DGS_MED]' }, withSettings({ workItem: true })),
  '[S4-261935] Discussion: LS on [fs_3dgs_med] progress');
check('work item typed with brackets is not doubled', compose({ tdoc: 'S4-261935', title: 'Plain', workItem: '[FS_3DGS_MED]' }, withSettings({ workItem: true })),
  '[S4-261935] Discussion: [FS_3DGS_MED] Plain');
check('work item without title switched on still appears', compose({ tdoc: 'S4-261935', title: TITLE_3DGS, workItem: 'FS_3DGS_MED' }, withSettings({ workItem: true, title: false })),
  '[S4-261935] Discussion: [FS_3DGS_MED]');
check('the work item of a title', [S.discussionSubjectWorkItemOfTitle_(TITLE_3DGS), S.discussionSubjectWorkItemOfTitle_('Plain'), S.discussionSubjectWorkItemOfTitle_(' [6G_MED-Ph1] x')],
  ['FS_3DGS_MED', '', '6G_MED-Ph1']);
check('valid work items', ['', 'FS_3DGS_MED', '[FS_3DGS_MED]', 'a b', 'x\r\nBcc: y', 'Ü'].map((v) => S.isValidDiscussionWorkItem_(v)), [true, true, true, false, false, false]);

console.log('A. layouts: "brackets" is the 2.30.0 subject');
const brackets = withSettings({ layout: 'brackets', agendaItem: true, deadline: true });
[['S4aP260091', '[FS_6G_MED] Clarification', '5.6.1', { valid: true, date: '2026-10-15', time: '15:00', tz: 'CEST' }],
  ['S4-261234', 'Main title', '', null], ['S4-261234', '', '7.3', null], ['S4-261234', 'T', '', { valid: true, date: '2026-11-20', time: '09:05', tz: 'CET' }]
].forEach(([tdoc, title, agenda, dl]) => {
  const token = dl ? S.formatEmailExportDeadlineForSubjectToken_(dl) : '';
  check(`brackets = buildEmailExportSubject_() of 2.30.0: ${tdoc} "${title}" [${agenda}] ${token}`,
    compose({ tdoc, title, agendaItem: agenda, deadline: dl }, brackets), S.buildEmailExportSubject_(tdoc, title, agenda, token));
});

console.log('A. override and header injection');
check('override replaces the text after the TDoc number', compose({ tdoc: 'S4-261935', title: TITLE_3DGS, override: 'Please comment on clause 5' }), '[S4-261935] Please comment on clause 5');
check('an override starting with the TDoc does not double it', compose({ tdoc: 'S4-261935', title: 'T', override: '[s4-261935] Again' }), '[S4-261935] Again');
check('an override cannot remove the TDoc number', compose({ tdoc: 'S4-261935', title: 'T', override: 'No number' }).indexOf('[S4-261935]'), 0);
check('a blank override is no override', compose({ tdoc: 'S4-261935', title: 'T', override: '   ' }), '[S4-261935] Discussion: T');
check('CR/LF in override, title and label become spaces',
  [compose({ tdoc: 'S4-261935', title: 'T', override: 'x\r\nBcc: evil@example.invalid' }), compose({ tdoc: 'S4-261935', title: 'a\nb' }, withSettings({ label: 'L\r\nX' }))],
  ['[S4-261935] x Bcc: evil@example.invalid', '[S4-261935] L X: a b']);
check('settings: unknown values take the default; label without brackets, at most 40 characters',
  plain(S.normalizeDiscussionSubjectSettings_({ layout: 'other', label: '[x]' + 'y'.repeat(60), title: 'yes', deadline: true })),
  { layout: 'compact', label: 'x ' + 'y'.repeat(38), title: true, workItem: false, agendaItem: false, deadline: true });

console.log('A. report default: saved by the dialog, read back');
{
  const { sandbox: s, docProps } = loadCode({ documentProperties: {} });
  check('no saved setting: the default', plain(s.readDiscussionSubjectSettings_()), DEFAULTS);
  const saved = plain(s.saveDiscussionSubjectDefaults({ layout: 'brackets', label: 'Discussion', title: true, agendaItem: true, deadline: true, extra: 'ignored' }));
  check('save stores the normalized settings under DISCUSSION_EMAIL_SUBJECT', JSON.parse(docProps._store.DISCUSSION_EMAIL_SUBJECT), saved);
  check('read back', plain(s.readDiscussionSubjectSettings_()), saved);
  check('only that property is written', Object.keys(docProps._store), ['DISCUSSION_EMAIL_SUBJECT']);
  docProps._store.DISCUSSION_EMAIL_SUBJECT = '{broken';
  check('a damaged saved value reads as the default', plain(s.readDiscussionSubjectSettings_()), DEFAULTS);
}

// ===================================================== B. the dialog ====

console.log('B. dialog: subject controls, preview by the server code, From/To/Reply-To');
function dialogHtml(props, tables) {
  const env = setup(props, tables);
  let captured = null;
  env.s.DocumentApp.getUi = () => ({ showModalDialog: () => {} });
  env.s.HtmlService = { createHtmlOutput: (h) => { captured = h; const o = { setWidth: () => o, setHeight: () => o }; return o; } };
  env.s.prepareTdocDiscussionEmails();
  return captured;
}
{
  const html = dialogHtml(MAIN_AUDIO, [tdocTable('S4-261935', TITLE_3DGS, '9.4')]);
  check('label input with the default label', /id="subjLabel"[^>]*value="Discussion"/.test(html), true);
  check('optional parts: title on, work item, agenda item, deadline off by default',
    ['subjTitle', 'subjWorkItem', 'subjAgenda', 'subjDeadline'].map((id) => new RegExp('id="' + id + '" checked').test(html)), [true, false, false, false]);
  check('layout choice compact / brackets', [/id="subjLayout"/.test(html), /value="compact"/.test(html), /value="brackets"/.test(html)], [true, true, true]);
  check('"Save as default for this report" calls saveDiscussionSubjectDefaults', [/Save as default for this report/.test(html), /saveDiscussionSubjectDefaults\(/.test(html)], [true, true]);
  check('the row carries the TDoc, title and agenda item for the preview', [/data-tdoc="S4-261935"/.test(html), /data-agenda="9\.4"/.test(html)], [true, true]);
  check('the work item is prefilled from the title', /class="workItem"[^>]*value="FS_3DGS_MED"/.test(html), true);
  check('preview and override per e-mail', [/class="subjPreview"/.test(html), /class="subjOverride"/.test(html)], [true, true]);
  check('From, To and Reply-To are shown', /From: <b>reporter@example\.com<\/b>[^<]*To: <b>3gpp_tsg_sa_wg4_audio@list\.etsi\.org<\/b>[^<]*Reply-To: <b>/.test(html), true);
  const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map((m) => m[1]);
  check('every dialog script parses', scripts.map((src) => { try { new vm.Script(src); return true; } catch (e) { return e.message; } }), scripts.map(() => true));
  check('the preview runs the server functions verbatim', scripts.some((src) => src.indexOf(S.composeDiscussionEmailSubject_.toString()) !== -1 && src.indexOf(S.normalizeDiscussionSubjectSettings_.toString()) !== -1), true);
  const client = vm.createContext({});
  vm.runInContext(S.discussionSubjectClientScript_(), client);
  const cases = [[{ tdoc: 'S4-261935', title: TITLE_3DGS, workItem: 'FS_3DGS_MED' }, null], [{ tdoc: 'S4-261936', title: 'T', agendaItem: '9.4', deadline: DEADLINE_V, workItem: 'X1' }, { workItem: true, agendaItem: true, deadline: true }],
    [{ tdoc: 'S4-261936', title: 'T', agendaItem: '9.4', deadline: DEADLINE_V }, { layout: 'brackets', agendaItem: true, deadline: true }], [{ tdoc: 'S4-261936', title: 'T', override: 'O' }, { label: 'Email' }]];
  check('the preview equals the generated subject (default and custom settings)',
    cases.map(([input, raw]) => client.composeDiscussionEmailSubject_(input, client.normalizeDiscussionSubjectSettings_(raw))),
    cases.map(([input, raw]) => S.composeDiscussionEmailSubject_(input, S.normalizeDiscussionSubjectSettings_(raw))));
  const savedHtml = dialogHtml(Object.assign({}, MAIN_AUDIO, { DISCUSSION_EMAIL_SUBJECT: JSON.stringify({ layout: 'brackets', label: 'Email discussion', agendaItem: true }) }), [tdocTable('S4-261935', 'T', '9.4')]);
  check('the dialog starts from the report default', [/id="subjLabel"[^>]*value="Email discussion"/.test(savedHtml), /id="subjAgenda" checked/.test(savedHtml), /value="brackets" selected/.test(savedHtml)], [true, true, true]);
}

// ================================================ C. the .eml ====

console.log('C. generated e-mails: subject, routing and MIME');
{
  const env = setup(MAIN_AUDIO, [tdocTable('S4-261935', TITLE_3DGS, '9.4')]);
  const r = env.s.generateTdocDiscussionEmails([{ tableIndex: 0, deadline: DEADLINE }], null);
  const eml = env.emls()[0];
  check('default subject in the .eml and in the result', [header(eml.text, 'Subject'), r.files[0].subject],
    ['[S4-261935] Discussion: [FS_3DGS_MED] IEEE P3911 ongoing standardization activities', '[S4-261935] Discussion: [FS_3DGS_MED] IEEE P3911 ongoing standardization activities']);
  check('From, To, Reply-To and file name unchanged', [header(eml.text, 'From'), header(eml.text, 'To'), header(eml.text, 'Reply-To'), eml.name],
    [SENDER, '3gpp_tsg_sa_wg4_audio@list.etsi.org', '3GPP_TSG_SA_WG4_AUDIO@list.etsi.org', 'AUDIO_S4-261935.eml']);
  const body = eml.text.replace(/=\r\n/g, '');
  check('the deadline is still in the body (CET)', [body.indexOf('Please provide your comments by 26-11-20 17:00 CET.') !== -1, /^X-Unsent: 1$/m.test(eml.text)], [true, true]);
  check('the collector finds the TDoc in a reply', env.s.findSA4DocumentIdsInText_(env.s.stripReplyPrefixes_('Re: ' + header(eml.text, 'Subject'))), ['S4-261935']);
}
{
  const env = setup(MAIN_AUDIO, [tdocTable('S4-261936', 'Plain title', '9.4')]);
  env.s.generateTdocDiscussionEmails([{ tableIndex: 0, deadline: DEADLINE, workItem: 'FS_3DGS_MED' }], { subjectSettings: { workItem: true, agendaItem: true, deadline: true } });
  check('custom settings from the dialog and a typed work item', header(env.emls()[0].text, 'Subject'),
    '[S4-261936] Discussion: [FS_3DGS_MED] Plain title - AI 9.4 - Deadline: 2026-11-20 17:00 CET');
  check('dialog settings of one run are not saved', env.docProps._store.DISCUSSION_EMAIL_SUBJECT, undefined);
}
{
  const env = setup(Object.assign({}, MAIN_AUDIO, { DISCUSSION_EMAIL_SUBJECT: JSON.stringify({ layout: 'brackets', agendaItem: true, deadline: true }) }), [tdocTable('S4-261936', 'T', '9.4')]);
  env.s.generateTdocDiscussionEmails([{ tableIndex: 0, deadline: DEADLINE }], null);
  check('the saved report default applies without dialog settings (2.30.0 layout)', header(env.emls()[0].text, 'Subject'), '[9.4][26-11-20-1700CET][S4-261936] Discussion: T');
}
{
  const env = setup(MAIN_AUDIO, [tdocTable('S4-261936', 'T', '9.4'), tdocTable('S4-261937', 'U', '9.4')]);
  env.s.generateTdocDiscussionEmails([{ tableIndex: 0, deadline: DEADLINE, subjectOverride: 'Clause 5 only\r\nBcc: evil@example.invalid' }, { tableIndex: 1, deadline: DEADLINE }], null);
  const [a, b] = env.emls();
  check('per-e-mail override: only that e-mail; no injected header', [header(a.text, 'Subject'), header(b.text, 'Subject'), /^Bcc:/m.test(a.text.split('\r\n\r\n')[0])],
    ['[S4-261936] Clause 5 only Bcc: evil@example.invalid', '[S4-261937] Discussion: U', false]);
  check('the old free "subject" field is still ignored', (() => {
    const e2 = setup(MAIN_AUDIO, [tdocTable('S4-261936', 'T', '9.4')]);
    e2.s.generateTdocDiscussionEmails([{ tableIndex: 0, deadline: DEADLINE, subject: 'No TDoc here' }], null);
    return header(e2.emls()[0].text, 'Subject');
  })(), '[S4-261936] Discussion: T');
}
{
  // Review findings: the server follows the dialog's work item field; the custom text is checked for other TDocs.
  const run = (title, selection, settings) => {
    const env = setup(MAIN_AUDIO, [tdocTable('S4-261936', title, '9.4')]);
    const r = env.s.generateTdocDiscussionEmails([Object.assign({ tableIndex: 0, deadline: DEADLINE }, selection)], settings ? { subjectSettings: settings } : null);
    return r.ok ? header(env.emls()[0].text, 'Subject') : [r.ok, env.files.length, r.error];
  };
  check('a cleared work item field gives no work item (as the preview shows)', run('[FS_X] foo', { workItem: '' }, { title: false, workItem: true }), '[S4-261936] Discussion');
  check('no work item sent: the tag of the title', run('[FS_X] foo', {}, { title: false, workItem: true }), '[S4-261936] Discussion: [FS_X]');
  check('an invalid work item does not matter under a custom text', run('T', { workItem: 'a b', subjectOverride: 'Own text' }), '[S4-261936] Own text');
  const other = run('T', { subjectOverride: 'Follow-up of S4-261999' });
  check('a custom text naming another TDoc is refused before any file', [other[0], other[1], /names another TDoc \(S4-261999\)/.test(other[2])], [false, 0, true]);
  check('a title naming another TDoc is accepted, as before', run('Revision of S4-261999', {}), '[S4-261936] Discussion: Revision of S4-261999');
  check('a long custom text is cut by characters, never inside one', compose({ tdoc: 'S4-1', override: 'x' + '😀'.repeat(500) }).indexOf('�') === -1 && Array.from(compose({ tdoc: 'S4-1', override: 'x' + '😀'.repeat(500) })).length, 400);
}
{
  const env = setup(MAIN_AUDIO, [tdocTable('S4-261936', 'T', '9.4')]);
  const r = env.s.generateTdocDiscussionEmails([{ tableIndex: 0, deadline: DEADLINE, workItem: 'x\r\nBcc: y' }], null);
  check('an invalid work item is refused before any file is written', [r.ok, env.files.length], [false, 0]);
}
{
  const long = '[FS_6G_MED] Étude sur les caractéristiques du trafic — Björn Müller, mise à jour du clause 6.3.3';
  const env = setup(FS_6G_MED, [tdocTable('S4aP260099', long, '5.6.1')]);
  env.s.generateTdocDiscussionEmails([{ tableIndex: 0, deadline: { date: '2026-10-15', time: '15:00', tz: 'CEST' } }], null);
  const raw = header(env.emls()[0].text, 'Subject');
  const words = raw.split('\r\n ');
  check('a long non-ASCII subject: several encoded words of at most 75 characters, folded', [words.length > 1, words.every((w) => /^=\?UTF-8\?B\?[A-Za-z0-9+/=]+\?=$/.test(w) && w.length <= 75)], [true, true]);
  check('decoded, the subject is exact', decodeWords(raw), '[S4aP260099] Discussion: ' + long);
  check('header lines stay within 76 characters (RFC 2047)', env.emls()[0].text.split('\r\n\r\n')[0].split('\r\n').filter((l) => l.length > 76), []);
  check('a short non-ASCII value is one encoded word, as before', /^=\?UTF-8\?B\?[A-Za-z0-9+/=]+\?=$/.test(env.s.encodeMimeHeaderValue_('[S4-1] Étude')), true);
  check('no character is split between words (4-byte characters)', decodeWords(env.s.encodeMimeHeaderValue_('x' + '😀'.repeat(30))), 'x' + '😀'.repeat(30));
}

// ========================================= D. deadline time zones ====

console.log('D. deadline time zones');
const v = (date, time, tz) => { const r = S.validateEmailExportDeadline_({ date, time, tz }); return r.valid ? true : r.error; };
check('CET in November, CEST in October, UTC any time', [v('2026-11-20', '17:00', 'CET'), v('2026-10-15', '15:00', 'CEST'), v('2026-11-20', '16:00', 'UTC'), v('2026-07-01', '16:00', 'UTC')], [true, true, true, true]);
check('CEST in November is refused (SA4#138)', String(v('2026-11-20', '17:00', 'CEST')).indexOf('CEST (summer time) does not apply') !== -1, true);
check('CET in July is refused', String(v('2026-07-01', '17:00', 'CET')).indexOf('CET (winter time) does not apply') !== -1, true);
check('the change-over: 2026-10-25 02:59 CEST is summer, 02:00 CET is winter; 2026-03-29 03:00 CEST is summer',
  [v('2026-10-25', '02:59', 'CEST'), v('2026-10-25', '02:00', 'CET'), v('2026-03-29', '03:00', 'CEST'), v('2026-03-29', '01:59', 'CET')], [true, true, true, true]);
check('the skipped hour (2026-03-29 02:30) exists in neither zone: one clear message, UTC accepted',
  [String(v('2026-03-29', '02:30', 'CET')).indexOf('is skipped in Central European time') !== -1, v('2026-03-29', '02:30', 'CEST') === v('2026-03-29', '02:30', 'CET'), v('2026-03-29', '02:30', 'UTC')], [true, true, true]);
check('other zones still refused', [v('2026-11-20', '17:00', 'PST') === true, v('2026-11-20', '17:00', 'MST') === true], [false, false]);
{
  const env = setup(MAIN_AUDIO, [tdocTable('S4-261936', 'T', '9.4')]);
  const r = env.s.generateTdocDiscussionEmails([{ tableIndex: 0, deadline: { date: '2026-11-20', time: '17:00', tz: 'CEST' } }], null);
  check('a CEST deadline in November blocks the export before any file', [r.ok, env.files.length], [false, 0]);
}

// ===================================== E. new report: TITLE_SYNC_MODE ====

console.log('E. Create New SA4 Report: the new report starts with TITLE_SYNC_MODE=review');
const GM = JSON.parse(fs.readFileSync(path.join(__dirname, 'fixtures', 'meeting-86172-85916-getmeetings.json'), 'utf8'));
const ROWS_MBS = [{ id: 'S4aI260089', type: 'discussion', revisionOf: null, agendaItem: '2.7' }];
{
  const created = createReport(GM.getMeetings86172, ROWS_MBS, '86172', {});
  check('the master template (creator) writes no TITLE_SYNC_MODE', created.s.PropertiesService.getDocumentProperties().getProperty('TITLE_SYNC_MODE'), null);
  const report = firstRunFor(created.description);
  report.s.UrlFetchApp = { fetch: () => { throw new Error('offline'); } };
  const r1 = report.run();
  check('first setup: configured, TITLE_SYNC_MODE=review', [r1.status, report.docProps.getProperty('TITLE_SYNC_MODE'), r1.newReportSettings], ['configured', 'review', { TITLE_SYNC_MODE: 'review' }]);
  check('Review Title Changes reads "review" and shows "setting: review"',
    [report.s.titleSyncMode_(report.docProps), report.s.titleReviewHtml_({}, [], report.s.titleSyncMode_(report.docProps)).indexOf('(setting: review)') !== -1], ['review', true]);
  const r2 = report.run();
  check('a second run (build/update again): already done, unchanged', [r2.status, report.docProps.getProperty('TITLE_SYNC_MODE')], ['already-done', 'review']);
  report.docProps.setProperty('TITLE_SYNC_MODE', 'auto');
  report.run();
  check('a later owner choice (auto) survives further runs', report.docProps.getProperty('TITLE_SYNC_MODE'), 'auto');
}
['auto', 'off', 'review'].forEach((mode) => {
  const created = createReport(GM.getMeetings86172, ROWS_MBS, '86172', {});
  const report = firstRunFor(created.description, { props: { TITLE_SYNC_MODE: mode } });
  report.s.UrlFetchApp = { fetch: () => { throw new Error('offline'); } };
  const r = report.run();
  check(`an explicit ${mode} already in the document is kept`, [r.status, report.docProps.getProperty('TITLE_SYNC_MODE'), r.newReportSettings.TITLE_SYNC_MODE], ['configured', mode, mode + ' (kept)']);
});
{
  const created = createReport(GM.getMeetings86172, ROWS_MBS, '86172', {});
  const report = firstRunFor(created.description, { props: { TITLE_SYNC_MODE: '' } });
  report.s.UrlFetchApp = { fetch: () => { throw new Error('offline'); } };
  report.run();
  check('an empty TITLE_SYNC_MODE is no choice: set to review', report.docProps.getProperty('TITLE_SYNC_MODE'), 'review');
}
{
  const manual = firstRunFor('', { props: { MEETING_ID: '86178', MEETING_TYPE: 'adhoc' } });
  manual.run();
  check('an existing report set up by hand gets no TITLE_SYNC_MODE', manual.docProps.getProperty('TITLE_SYNC_MODE'), null);
  const done = firstRunFor('', { props: { SA4_BOOTSTRAP_STATE: 'done', MEETING_ID: '86172' } });
  done.run();
  check('a report set up before (done) gets no TITLE_SYNC_MODE', done.docProps.getProperty('TITLE_SYNC_MODE'), null);
}
{
  const creator = fs.readFileSync(REPORT_CREATOR_PATH, 'utf8').replace(/\r/g, '');
  check('the setting is written only in finishReportSetupWith_ (the new report)', (creator.match(/TEMPLATE_NEW_REPORT_SETTINGS_\[key\]\)/g) || []).length, 1);
  check('modes stay auto / review / off', [S.titleSyncMode_({ getProperty: () => 'AUTO' }), S.titleSyncMode_({ getProperty: () => 'off' }), S.titleSyncMode_({ getProperty: () => 'x' })], ['auto', 'off', 'auto']);
}

console.log(failures ? `\n${failures} check(s) FAILED` : '\nAll issue #34 checks passed.');
process.exit(failures ? 1 : 0);
