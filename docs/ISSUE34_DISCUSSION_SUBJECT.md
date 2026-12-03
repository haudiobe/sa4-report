# Issue #34: configurable discussion e-mail subject, deadline time zones, TITLE_SYNC_MODE=review for new reports (Code.js 2.31.0)

**Status: candidate, not released, not deployed.** It is built on T-2026.10.35 (Code.js 2.30.0, master c6db29a).
The code is in the section "ISSUE 34" at the end of `Code.js`. Four released functions change:
- `validateEmailExportDeadline_`
- `encodeMimeHeaderValue_`
- `prepareTdocDiscussionEmails`
- `generateTdocDiscussionEmails`

In `template/ReportCreator.js`, `finishReportSetupWith_` and `finishReportSetup` change. Ledger: `codeWithoutIssue34` and
`creatorWithoutIssue34` turn both files back into c6db29a byte for byte. Tests: `tests/i34-discussion-subject.test.js`.

## 1. The discussion e-mail subject

### In the dialog (Prepare TDoc Discussion E-mails)

The dialog has a new **Subject** box above the TDoc table:

| Control | Meaning | Default |
|---|---|---|
| Label | the fixed term after the TDoc number; may be empty | `Discussion` |
| Title | the TDoc title as the report shows it (never shortened) | on |
| Work/study item | `[<code>]` before the title | off |
| Agenda item | the agenda item of the TDoc table, kept as text (`5.10`) | off |
| Deadline | the deadline of that e-mail, with its time zone | off |
| Layout | **compact** (below) or **as in 2.30.0** (brackets) | compact |
| Save as default for this report | stores the settings in the report (`DISCUSSION_EMAIL_SUBJECT`) | — |

Each TDoc row also has:
- **Work/study item**: an input, prefilled from a title that starts with `[CODE]`;
- **Subject**: a preview, plus an optional **custom text**. The custom text replaces everything after `[<TDoc>]`, for this
  e-mail only.

The preview runs the same function the server uses to write the e-mail (`composeDiscussionEmailSubject_`, sent into the
dialog as source), so the preview and the `.eml` cannot differ. A part that is switched on but has no value (no deadline
entered yet, no agenda item) is left out; the preview says "(deadline not entered yet)". The From / To / Reply-To line
above the table now also shows Reply-To.

### The rules

- **`[<TDoc>]` is always first** in the compact layout and always present in both layouts. It cannot be switched off,
  and a custom text cannot remove it. A custom text that starts with the TDoc number does not repeat it. The e-mail
  collector finds replies by this number (`findSA4DocumentIdsInText_`), as before.
- **A custom text naming another TDoc is refused**, before any file is written. The collector would otherwise file
  replies under that TDoc too. A title that names another TDoc ("Revision of S4-…") is accepted, as before.
- **No duplicate work item.** The work item is left out when the title already carries it, either at the start or as
  `[CODE]` anywhere in the title (any case). A typed work item must be one code (`A-Z a-z 0-9 _ . + # -`, at most 40
  characters, with or without brackets). Anything else is refused before any file is written, unless a custom text
  replaces the subject. A cleared work item field means no work item, as in the preview.
- **No header injection.** Line breaks and other control characters in the label, title, work item and custom text
  become spaces, so the subject is always one header line. The label also loses square brackets and is at most 40
  characters long.
- **The old client field `subject` is still ignored.** The server builds the subject from the table and the settings.

### Layouts

```
compact (default)  [S4-261935] Discussion: [FS_3DGS_MED] IEEE P3911 ongoing standardization activities
compact, all on    [S4-261936] Discussion: [FS_3DGS_MED] Plain title - AI 9.4 - Deadline: 2026-11-20 17:00 CET
as in 2.30.0       [9.4][26-11-20-1700CET][S4-261936] Discussion: Plain title
```

The "as in 2.30.0" layout, with agenda item and deadline on, gives exactly the subject of 2.30.0
(`buildEmailExportSubject_`). This is checked against that function, and the whole 2.30.0 export test
(`tests/addon009-legacy-exporter-port.test.js`) runs in this layout.

### Settings: defaults and overrides

1. **Per e-mail**: the custom text of the row and its work item.
2. **This run**: the settings in the dialog. They are sent with Generate and are not saved.
3. **The report default**: `DISCUSSION_EMAIL_SUBJECT`, a JSON document property. It is written only by "Save as
   default for this report" (`saveDiscussionSubjectDefaults`). The dialog opens with it.
4. **Built-in default**: compact, `Discussion`, title only.

Unknown or damaged saved values fall back to the built-in default.

### Unchanged

- From, To, Reply-To and the file name.
- MIME structure, quoted-printable body and `X-Unsent: 1`.
- The deadline sentences in the body.
- The ZIP archive and the status and reservation exclusions.
- Writing only to Drive.
- No mail is sent and no trigger is created.

### MIME

A subject with a non-ASCII character is still RFC 2047 base64 encoded. A value whose single encoded word would be
longer than 64 characters is now split into several encoded words of at most 39 UTF-8 bytes (64 characters each). The
split never cuts a character, and the words are folded onto continuation lines. Every header line, including
`Subject: ` plus the first word, stays within RFC 2047's 76 characters. Before this change a long title produced one
over-long word.

## 2. Deadline time zones

The deadline zone may be **CET, CEST or UTC** (before: CEST and UTC). CET and CEST must fit the date and time they label,
by the EU summer-time rule (last Sunday of March to last Sunday of October, 01:00 UTC):

- a CEST deadline in November (SA4#138) is refused with "CEST (summer time) does not apply … -- use CET";
- a CET deadline in July is refused in the same way;
- the hour the clocks skip in March (last Sunday, 02:00–02:59) is in neither zone and is refused with that reason.
  UTC is always accepted.

In the dialog, entering a date switches the zone to the fitting one of CET/CEST (UTC is kept). The deadline sentences in
the body use the same validated value.

## 3. New reports start with TITLE_SYNC_MODE=review

When "Create New SA4 Report" generates a report, the report's first setup (`finishReportSetupWith_`, which runs before
its first build or update) sets `TITLE_SYNC_MODE=review` in **the new report's** document properties:

- It does this only if the property is not set. An explicit value (`auto`, `review`, `off`) already in the document
  stays, and the result reports it as "(kept)".
- The master template is never changed by this, and neither is a report set up earlier ("done") or by hand
  ("manual"). Repeated runs (Finish Report Setup, build, update) do nothing more.
- The modes stay `auto`, `review` and `off`. Report › Review Title Changes… shows "(setting: review)".
- The setup message says "Title changes of the TDoc list: review (Report › Review Title Changes…)".

No helper and no manual step are needed. This replaces the per-report step of the T-2026.10.35 gate (#33).

## Compatibility and migration

- **The default subject changes.** It no longer has the `[<agenda>][<deadline>]` brackets in front.
  - The collector is not affected: it finds the TDoc number anywhere in a subject, and replies to e-mails of either
    form are associated as before.
  - A report that wants the 2.30.0 subject: open the dialog, choose layout "as in 2.30.0", switch on agenda item and
    deadline, and click "Save as default for this report".
- **Existing reports**: nothing is migrated or written. A report without `DISCUSSION_EMAIL_SUBJECT` uses the new
  default the next time e-mails are prepared. E-mails already generated are not touched.
- **CEST in winter is now refused.** A dialog that used to offer CEST for a November deadline now proposes CET.
- **Completed reports and the master template** are not changed by this code until a release is deployed to them. A
  report that is updated to this release keeps its `TITLE_SYNC_MODE`: only a new report's first setup sets it.

## Report title formatter

Issue #34 also mentioned a date and time format in the report title. No such formatter exists in the code. The date and
time in the e-mails came from the deadline bracket of the subject, which is now optional (compact form
`Deadline: YYYY-MM-DD HH:mm TZ`, or the 2.30.0 token). TDoc titles are never shortened or reformatted.
