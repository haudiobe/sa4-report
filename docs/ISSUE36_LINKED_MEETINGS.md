# Issue #36: linked meetings for ad-hoc reports (Code.js 2.32.0)

Baseline: T-2026.10.36 / Code.js 2.31.0 (e00f5e5). Proposed release: **T-2026.10.37**. Nothing is deployed by this
change.

## The problem

An AHG call series can continue after the year boundary on a **new Portal meeting ID**: the calls before the boundary
have TDocs `S4aA26xxxx`, those after `S4aA27xxxx`. A report is configured for one meeting ID: one TDoc list, one
identity check (docs/TDOC_LIST_IDENTITY.md), one drafts folder. The second meeting's TDocs could not get into the same
report without weakening the identity guard.

## What 2.32.0 does

An ad-hoc report can **link** further Portal meetings. The report's own meeting stays the *primary source*. Each
linked meeting is an *additional source* with its own record. Without a linked meeting nothing of this runs:
`downloadAndGroupTdocs_()` and every caller behave as in 2.31.0. The test suite checks this byte for byte against the
T-2026.10.36 code (tests/i36-linked-meetings.test.js, A).

### Configuration (document properties)

| Property | Content | Written by |
|---|---|---|
| `LINKED_MEETINGS` | `{ v: 1, nextKey, sources: [record], sessionSources: { sessionId: key } }` (`nextKey` only grows: a key is never reused) | Linked Meetings… (accept, remove, sessions) |
| `LINKED_DUPLICATES` | `{ tdoc: sourceKey }`: the choice for a TDoc number listed by two meetings | accept, *decideLinkedDuplicates* |
| `LINKED_TDOC_SOURCES` | `{ v: 1, at, tdocs: { tdoc: key }, skipped: [...] }`: provenance, **cumulative** (a TDoc keeps its source when its list later moves it out of the report's agenda) | an update or a build, after every list passed |

A record holds:
- `key` (`L1`, `L2`, …; a sequence number, never a year or a prefix);
- `meetingId`, `name`, `startDate`, `endDate`;
- `tdocListUrl` (exact: `GenerateDocumentList.aspx?meetingId=<id>`);
- `agendaTdoc` (from the Portal), or else `anchor { tdoc, acceptedAt }`, taken when the meeting was linked;
- `ftpBase`, `revisionsUrl` (validated drafts folder, or empty);
- `agendaMap { listItem: reportItem | 'exclude' }`;
- `linkedAt`, `listDigest`.

### Rules

1. **Identity per list.** Each list is checked on its own with the released rules (`evaluateTdocListIdentity_`):
   - The primary is checked as before: by its agenda TDoc or its anchor.
   - A linked list is checked by its own agenda TDoc, or else the anchor accepted at link time. It is never checked
     by the report's tables, and nothing is stored for it on reading.
   - In linked mode the primary **must** have an agenda TDoc or an anchor, also for a build. The report's tables
     cannot be the evidence, because they also hold the other meeting's TDocs. A refused linked run therefore never
     writes an anchor.
   - Any refusal throws `error.tdocListIdentity` before anything changes. Callers already stop on that error, as
     they do when a download fails.
2. **Nothing inferred** from a year or a TDoc prefix. The section has no year or prefix in its code; a test checks
   this.
3. **Agenda.** The report has one agenda: PARSED_AGENDA plus the items of the primary list (as before). A linked
   TDoc is placed under its list's agenda item only if the report has that item, or under the item its `agendaMap`
   names. An item with neither is **skipped and noted** (log and provenance `skipped`). No heading is ever created
   or reordered from a linked list.
4. **Duplicates.** A TDoc number in two lists without a recorded choice stops the run ("choose one in Linked
   Meetings…"). With a choice, the TDoc is placed once, from that source. A duplicate that appears after linking is
   shown by **Check the lists now** in the dialog, with a choice per number.
5. **Sessions.** A session may be tied to one source. A TDoc's *automatic* session is then chosen among the sessions
   of its own source and the untied ones. The upload rule, the reservation rule (issue #28 C) and the rule's preview
   are filtered the same way. **Nothing is reallocated retroactively**: when ties are saved, every TDoc whose
   automatic session would change keeps the session it has now, as a manual assignment (listed in the message).
   Such a TDoc is then not carried forward automatically, as for any manual assignment. Saving the ties needs the
   TDoc lists; if they cannot be read, nothing is saved.
6. **Revisions.** Each linked meeting's drafts folder is read too:
   - A folder equal to the primary's is not read twice (an AHG series shares one).
   - A draft counts only for a TDoc whose provenance is that source.
   - A folder that cannot be read is logged. That is not an identity failure.
   - Limitation: the linked folders are read after the report's own folder. When the report has no drafts folder,
     or it cannot be read, that run reads no folder at all, as before (no TDoc gets "No revisions available" from a
     partial listing).
7. **Close Report.** It reads every list through the same path. Its Portal-page fallback (TdocList.aspx) shows one
   meeting only, so it is **not used** in linked mode.
8. **Main meetings** are refused (for a future extension).
9. **The older web import** (`downloadAndProcessFromWeb`, one list) refuses a report with linked meetings.
10. **Fail closed.** A malformed `LINKED_MEETINGS` stops the update, build, Close Report and the session dialogs
   before any list is read. Examples: bad JSON, an unknown version, a duplicate key or meeting, no TDoc list URL, no
   agenda TDoc and no anchor, a session tied to an unknown source.

### Linked Meetings… (🗓 Sessions and Attendance, ad-hoc reports only)

- **Preview** (read only; nothing is stored and the document is not touched):
  - It resolves the meeting on the Portal. It refuses the report's own meeting, a meeting already linked, a meeting
    that is not ad-hoc, and a report that is not ad-hoc.
  - It downloads the list and checks its identity: by the Portal's agenda TDoc, or else by an anchor taken now
    (trust on first use, with a warning). That anchor must be a TDoc in no other meeting's list and not in the
    report. A list without such a TDoc, or one sharing more than half of its TDocs, is refused: it may be another
    meeting's list.
  - It reads the live list of the report's own meeting and of every meeting already linked. If one cannot be read,
    the preview says so and the meeting cannot be linked.
  - It shows:
    - the counts and the number profile (prefixes, year codes);
    - the TDocs already in the report, or in the primary list, or in another source;
    - the agenda items the report does not have;
    - the drafts folder (validated, or a warning).
  - It returns a token over all of that.
- **Link**:
  - It runs the preview again, and the token must be the same.
  - Every duplicate needs a source, and every missing agenda item needs a report item or `exclude`.
  - The primary must have its own evidence.
  - It then writes the record. The document is not changed; the TDocs come with the next update.
- **Remove** is refused while a TDoc table of the report belongs to the meeting (provenance). Otherwise it removes
  the record, its session ties and its duplicate choices.
- **Sessions**: tie each session to a meeting, or to any (see rule 5).
- **Check the lists now**: reads every list as an update would (nothing stored), and offers the choice for numbers
  listed by two meetings.

## Read/write path inventory

| Path | Reads the TDoc list through | Linked behaviour |
|---|---|---|
| Update Report Now / timed update (`continuousUpdateCore_`) | `downloadAndGroupTdocs_(…, 'update')` | All lists, merged; provenance written |
| Build Report from Scratch | `downloadAndGroupTdocs_(…, 'build')` | All lists; the primary may take its anchor (as before) |
| Close Report (`readMeetingTdocScope_`) | `downloadAndGroupTdocs_(cfg)` | All lists; Portal-page fallback disabled |
| Session dialogs, status, statistics | `downloadAndGroupTdocs_(getReportConfig_())` | All lists; entries tagged `linkedSource` |
| Older web import (`downloadAndProcessFromWeb`) | its own download | Refused |
| Revision map (`buildRevisionMapFromTdocList_`) | `downloadAndGroupTdocs_` | All lists ("Revised to" of each) |
| Revisions folder (`updateRevisions_`, `updateRevisionsFast_`) | the drafts folder listing | + each linked folder, for its own TDocs |
| Session resolver (`issue28SessionResolver_`) | — | Automatic session among the TDoc's own sessions |
| Disposition Summary | the report | unchanged |
| CENTRAL add-on background runs | `ADDON003_ADOPTION_FIXED_KEYS_` | **LINKED_MEETINGS is not adopted** (see decisions) |

The hooks in released functions are one line each:
- `downloadAndGroupTdocs_` (a 5th parameter, the dispatch, the identity line);
- `issue28SessionResolver_`;
- `updateRevisions_` and `updateRevisionsFast_`;
- `readPortalTdocListPageScope_`;
- `downloadAndProcessFromWeb` (the refusal) and `previewAdhocSessionRule` (the session filter).

Everything else is in the ISSUE 36 section at the end of Code.js. ReportCreator.js gets one menu item.

## Decisions for the owner

These are the defaults chosen. Each can be changed before the release.

1. **Duplicates block** an update until a source is chosen, at link time or later. They are never resolved
   silently.
2. **Later unmapped agenda items** of a linked list (items that appear after linking) are **skipped and noted**.
   They do not block the update, because blocking would stop every update of the report on a Portal change. They
   are listed in provenance and in the log, and the dialog shows their count. Alternative: block until mapped.
3. **The primary needs an agenda TDoc or an anchor** in linked mode. Every report that has had one update has an
   anchor, so this only matters for a report that was never updated.
4. **Close Report's Portal-page fallback is off** in linked mode. Close Report needs the Excel lists of all
   meetings.
5. **The CENTRAL add-on's background runs do not adopt LINKED_MEETINGS.** CENTRAL is not changed. A background
   update of a linked report reads only the primary list, as before. Use the report's own timed update for linked
   reports, or extend CENTRAL in a later release.
6. **The collector start date, the opening section and its TDoc list link** remain those of the primary meeting.
7. **Main meetings are refused.**
8. **A linked meeting without an agenda TDoc on the Portal** is identified by an anchor taken from its list at link
   time (trust on first use, the same rule a build applies to the primary). The preview warns about it and shows
   the meeting name and the TDocs, for the owner to confirm.

## Independent review

An independent review found 11 issues. Nine are fixed and tested (section L of the test file): the duplicate choice
in the dialog, cumulative provenance, no anchor from a refused linked build, session ties that keep current sessions,
the rule preview, the first-use anchor, comparing with every live list, key reuse, the lock on the duplicate choice,
and the web import. Two are documented, not changed: the linked drafts folders depend on the report's own folder
(rule 6), and the CENTRAL add-on's background updates read one list (decision 5). An ordinary report reads one more document property per list read and per resolver (cost
only, no change in output).

## Tests

`tests/i36-linked-meetings.test.js` runs the real build, update and Close Report with a fake Portal serving the
list of each meeting by its ID.

| Area | What is tested |
|---|---|
| Backward compatibility | T-2026.10.36 code versus 2.32.0: same document and properties without LINKED_MEETINGS |
| Cross-year | S4aA26 and S4aA27 in one report, under the report's items; provenance; another year and another family prefix |
| Identity | Swapped linked list; swapped primary list; anchor-identified linked list; primary without evidence. Each is refused, with the document and properties identical |
| Duplicates | Refused, then decided; unknown source refused |
| Agenda | Unmapped item skipped; mapped item placed; excluded item; no heading created or reordered |
| Fail closed | Seven malformed configurations (no list read); main meeting |
| Close Report | Both lists; a refused linked list leaves the report not verified and the Portal page is not tried |
| Sessions | Upload and reservation rules filtered by source; unchanged without ties |
| Revisions | Linked folder for its own TDocs only; shared folder not read twice; unreadable folder only logged |
| Dialog | Preview is read-only; stale token, undecided duplicate and unmapped item are refused; link; remove blocked or allowed; first-use anchor; escaped page |

The ledger layer `codeWithoutIssue36` / `creatorWithoutIssue36` (tests/helpers/before-structure-fix.js) gives back
T-2026.10.36 byte for byte. It is taken out before the older layers.

## Live test plan (disposable reports only)

Nothing in production. No existing report is migrated.

1. **Two real AHG meeting IDs** of one series, on both sides of a year boundary, chosen by the owner. They must not
   be guessed. Check that both are ad-hoc on the Portal, and that the second one has an agenda TDoc (else the anchor
   path is exercised).
2. A **disposable template copy** with the T-2026.10.37 candidate (as for T-2026.10.36: deploy script `--target
   copy`).
3. **Create New SA4 Report** for the first meeting from the copy and rename it `DISPOSABLE T-2026.10.37 linked`.
   Then Finish Report Setup, Build Report from Scratch and Update Report Now.
4. **Linked Meetings… → Preview** of the second meeting. Check the name, dates, TDoc count, year codes, duplicates,
   unmapped items and drafts folder. Then **Link** with the choices.
5. **Update Report Now**:
   - the second meeting's TDocs appear under the report's agenda;
   - no new heading appears;
   - the dialog shows the counts.
6. Tie sessions in the dialog. Run Assign TDoc Sessions… and check the automatic sessions.
7. **Update TDoc Revisions**: the drafts of both folders.
8. **Negative test**:
   - Set `LINKED_MEETINGS` to bad JSON in the disposable report (Apps Script console). Update must refuse and change
     nothing.
   - Restore it.
9. **Close Report**: external verification against both lists.
10. **Remove** is refused while TDocs are registered.

## Proposed release plan (T-2026.10.37)

1. Review and merge the PR; run the suite on the merge commit; tag `template-release/T-2026.10.37`; bundle.
2. Derive `deploy-template-T-2026.10.37.mjs` from the .36 script. Its compare-and-swap baseline is the T-2026.10.36
   master read-back of 2026-12-03 16:19 (`master-20261203T161925Z`).
3. Disposable template copy, then the live test plan above (owner UI). This includes an unchanged single-meeting AHG
   report (a smoke test of backward compatibility).
4. Release gate:
   - the master is still .36;
   - a named Apps Script version "before T-2026.10.37";
   - rollback dry runs;
   - owner GO.
5. Deploy to the master template only, with the read-back and independent verification. **Existing reports are not
   upgraded**: linked meetings are for new reports, or for an existing AHG report only through a separate, explicit
   per-report upgrade decision.
6. Rollback: the deploy script's `--rollback --from master-<stamp>`, or the named version.
