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
| `LINKED_TDOC_SOURCES` | `{ v: 1, at, tdocs: { tdoc: key }, skipped: [...], skippedTotal }`: provenance of the TDocs of **linked** meetings (a number not listed is the report's own meeting's), **cumulative** (a TDoc keeps its source when its list later moves it out of the report's agenda). Of the TDocs not placed, those not excluded on purpose, at most 40, with their total. Over 8,500 characters the update stops before any change (one property holds 9 KB) | an update or a build, after every list passed |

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
3. **Agenda.** The report has one agenda: PARSED_AGENDA plus the items of the primary list (as before),
   and, since 2.33.0, the agenda headings the document has (docs/RESILIENT_TDOC_LIST.md § Agenda items). A linked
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

### A linked source that cannot be reached

Each list is downloaded before anything is changed: the linked lists first, then the report's own.
- If a linked list cannot be downloaded (HTTP error, timeout, not a workbook), the run stops with "Linked meetings:
  the TDoc list of linked meeting <id> (<key>) could not be read: <reason> -- no list was used and nothing was
  changed".
  - An update returns `notUpdated`, and Update Report Now says "The report was not updated: …".
  - Close Report reports **NOT VERIFIED**, with the meeting named. There is no Portal-page fallback in linked mode.
- If a list is refused by its identity check, the reason names the meeting.
- Provenance and anchors are written only after every list has passed.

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
| CENTRAL add-on background runs | `continuousUpdateForDocument_` → `continuousUpdateCore_` | **Refused** before anything is read or written (document mark; decision 5) |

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
2. **Later unmapped agenda items** of a linked list (items that appear after linking) are **skipped**, never written
   under a new heading, and the skip is **visible and actionable** (owner review, 2026-12-03):
   - Update Report Now does not report the update as complete. It says "The report was updated, but N TDocs of
     linked meetings were NOT placed", with the TDoc numbers, meetings and agenda items, and points to the Linked
     Meetings… dialog.
   - Report Status Summary shows the same warning first ("🚩 LINKED MEETINGS: N TDoc(s) NOT in the report").
   - The Linked Meetings… dialog opens with a red banner listing them, with a "Place under" choice (a report item, or
     exclude) per meeting and item (`mapLinkedAgendaItems`). The next update places them; no heading is created.
   - TDocs excluded on purpose are not warned about. Existing report content is never removed.
3. **The primary needs an agenda TDoc or an anchor** in linked mode. Every report that has had one update has an
   anchor, so this only matters for a report that was never updated.
4. **Close Report's Portal-page fallback is off** in linked mode. Close Report needs the Excel lists of all
   meetings.
5. **CENTRAL background updates fail closed for a linked report** (owner review, 2026-12-03). CENTRAL cannot read
   the report's document properties, so linking marks the report **document** with a named range
   (`SA4_LINKED_MEETINGS`) on the first paragraph, invisible in the text.
   - Linking sets the mark **first**; when it cannot be set, the meeting is not linked.
   - Every update and build of the report itself makes the mark follow the configuration: set again when it is
     missing (Build from Scratch clears the body and with it the mark; a deleted first paragraph takes it too), removed
     when the report has no linked meetings (a copy of a linked report keeps the named range but not the properties).
     A mark that cannot be set is said by Update Report Now, the build result, Report Status Summary and the dialog.
   - Removing the last linked meeting removes it.
   - Between a deleted first paragraph and the report's next own update, the mark is missing (residual risk; the
     report's own scheduler closes it at its next run).
   - `continuousUpdateForDocument_` (the CENTRAL scheduler's entry) refuses before `continuousUpdateCore_` starts when
     the document has the mark, **or when the mark cannot be read** (fail closed). A linked configuration in the
     central state would refuse too; `LINKED_MEETINGS` is not an adoption key, so that is a second line only. The message is "…a background
     update by the CENTRAL add-on would read only one of their TDoc lists, so it is refused and nothing was changed.
     The report is updated by its own automatic updates (🔄 Automatic Updates…) or by Update Report Now." No write is
     made and `lastRunAt` is not advanced.
   - Every list read of a background run (`downloadAndGroupTdocs_`) refuses the same way, as a second line of
     defence.
   - "Enable Automatic Updates" of the add-on refuses a linked report (the mark, or a mark that cannot be read):
     nothing is adopted or registered.
   - **Registration with CENTRAL is not supported** (owner decision of 2026-12-04, PR #39 review). This release leaves
     CENTRAL unchanged, and the deployed CENTRAL does not know the mark. A linked report stays on its own automatic
     updates and is never registered with CENTRAL until a compatible CENTRAL is deployed and verified. Linking needs
     the confirmation "This report is not registered with the CENTRAL add-on, and I will not register it:
     registration is not supported for a report with linked meetings". The dialog says the same. (Changed in PR #39,
     which carries this wording for both features.)
   - The mark is a defence in depth for a CENTRAL that runs this code, not a guarantee against the deployed one or
     against a deleted mark. The release notes state this limitation.
   - The report's own scheduler is supported and runs the full multi-source update.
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
(rule 6), and the CENTRAL add-on's background updates read one list (since resolved by decision 5). An ordinary report
reads one more document property per list read and per resolver (cost only, no change in output).

A second independent review (of the owner-review changes) found 9 issues; all are fixed and tested (section N):
- Build from Scratch cleared the mark it had just set: the mark is set again once the body is written.
- A mark that could not be read let the background run go on: it now refuses.
- A mark that could not be set was silent: linking is refused, and an update or build says so.
- A copy of a linked report kept a mark nobody could remove: the report's own update removes it.
- "Enable Automatic Updates" of the add-on registered a linked report: refused.
- The central-state check could not see an adopted `LINKED_MEETINGS` (not an adoption key): documented as a second line.
- The stored TDocs not placed were cut at 200 before the excluded ones were taken out, and the provenance could pass
  9 KB: only linked TDocs and TDocs not placed are stored (40, with the total); too large stops before any change.
- Update Report Now did not mention TDocs not placed when another part had failed: it is added to every message.
- After Save in the dialog the banner listed the items just mapped: they are no longer listed; a target named like an
  object property ("toString") is refused.

An ordinary (single-meeting) report: its update and build read the document's named ranges once more (no output change).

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
| CENTRAL | Background run of a linked report refused before the update starts, nothing written, `lastRunAt` not advanced; mark lost by Build from Scratch set again; deleted mark reported and set again; unreadable mark refused; mark that cannot be set refuses linking; stale mark of a copy removed; add-on registration refused |
| Not placed | Update Report Now (also with other failures), build result, Status, dialog banner; Save takes them out; 45 not placed: 40 stored, total 45 |

The ledger layer `codeWithoutIssue36` / `creatorWithoutIssue36` (tests/helpers/before-structure-fix.js) gives back
T-2026.10.36 byte for byte. It is taken out before the older layers.

## Live test data (official Portal records, checked 2026-12-03)

The four meetings were found with the Portal's own meeting search (`Meetings.svc/GetMeetings`, SA4 = TB 387,
2026-11-15 to 2027-03-31). Each record was then read by its ID. Nothing was inferred from a year, title or number
pattern.

| ID | Title | Dates | TDocs listed (GenerateDocumentList / TdocList) | Agenda TDoc |
|---|---|---|---|---|
| 87022 | 3GPPSA4-e (AH) Audio SWG post 138/1 | 2026-12-04 – 12-08 | 10 (S4aA260218–227) | none yet |
| 87023 | 3GPPSA4-e (AH) Audio SWG post 138/2 | 2027-01-15 – 01-28 | 0 | — |
| 87027 | 3GPPSA4-(AH) on FS_6G_MED-1 | 2026-12-14 | 5 (S4aP260183–187) | none yet |
| 87028 | 3GPPSA4-(AH) on FS_6G_MED-2 | 2027-02-01 | 0 | — |

All four are SA4 (TB 387), type AH. The Audio pair shares the docs folder `SA4_Audio/Docs/` and the 6G pair
`SA4_Plenary/`.

**A true cross-year end-to-end test is not possible yet.** The second meeting of each pair has an empty list, so it
cannot be linked: there is no TDoc to identify it by, and the preview refuses it. The first meetings have no agenda
TDoc on the Portal either, so their reports depend on Issue #38 (an uploaded agenda) and on a first-use anchor.
Until the 2027 lists have TDocs:
- the two-source behaviour is covered by the synthetic integration tests;
- a live **one-source** smoke test is possible: a disposable report for 87022 or 87027, build, update, Close Report;
- the cross-year end-to-end test is **pending**. Earliest date: when 87023 (Audio, from 2027-01-15) or 87028 (6G,
  2027-02-01) lists TDocs.

## Live test plan (disposable reports only)

Nothing in production. No existing report is migrated.

1. **Two real AHG meeting IDs** of one series, on both sides of a year boundary: 87022 + 87023 (Audio) or 87027 +
   87028 (6G), validated above. Run this once the second meeting lists TDocs. Check again that both are ad-hoc on the
   Portal, and whether the second has an agenda TDoc (else the anchor path is exercised).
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

## Resilient TDoc list (2.33.0, candidate)

Since 2026-12-17 the Portal's Excel export has served one meeting's workbook for another with the same title
(87018 and 87019). In an ad-hoc report, 2.33.0 reads the meeting's own TDoc list page first and uses the export only
where it agrees. Each linked meeting is read the same way, by its own meeting ID; its identity check is unchanged. See
docs/RESILIENT_TDOC_LIST.md.
