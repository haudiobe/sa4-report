# Resilient TDoc list (the Portal's page decides, the Excel export complements)

**Status: CANDIDATE, not released and not deployed.** `Code.js` 2.33.0, branch `feature/resilient-tdoc-retrieval`
(proposed template release T-2026.10.40). Section RESILIENT TDOC LIST of `Code.js`; tests
`tests/resilient-tdoc-list.test.js` (real fixtures `tests/fixtures/portal-lists-20261220/`). Owner gate before merge,
release and any deployment.

## Why

On 2026-12-20 the MBS SWG post 138/1 report (primary meeting 87018, linked meeting 87019) could not be updated, and its
Linked Meetings preview refused to run. The Portal's Excel export `GenerateDocumentList.aspx?meetingId=<id>` gave back
the same workbook for both meetings:

| Meeting | Excel export | TDoc list page `TdocList.aspx?meetingId=<id>` |
|---|---|---|
| 87018 (17 Dec 2026) | 5 TDocs, S4aI270001–005 (SHA-256 `709c1144…8fa7`) | 31 TDocs, S4aI260127–157 |
| 87019 (4 Feb 2027) | the same bytes | 5 TDocs, S4aI270001–005 |
| 86178 (6G) | 36 TDocs of earlier calls, S4aP260008–043 | 116 TDocs of the meeting |
| 86172 (control) | 47 TDocs | the same 47 |

Both MBS meetings have the same title. The export appears to look the list up by name, not by meeting ID. The identity
guard (docs/TDOC_LIST_IDENTITY.md) correctly refused the 87019 list for 87018: it does not contain the anchor S4aI260127.
MCC has been told about the defect. **This solution does not depend on the Portal fixing it.** The evidence is in
`dist/backups/mbs-linked-87019-diagnosis-20261220/` (local, git-ignored), with a copy in
`C:\Users\thomas\projects\_assets\sa4-report\portal-lists-20261220\` (MANIFEST.csv).

## The rule

The meeting's own page is the **authoritative list of which TDocs belong to the meeting** (owner decision D4). The
page is used only when:

- it passes the parser of Close Report (`parsePortalTdocListPage_`): one complete list, the pager reading
  "N contributions found, displaying 1 to N" with exactly N rows; every row has twelve cells and one valid TDoc
  number; no TDoc number appears twice. A paginated page ("1 to 20" of 31), a page with fewer rows than it says, a
  page without the pager and a truncated page are all refused, never read as a shorter list;
- it is **the requested meeting's page** (`tdocListPageMeetingIds_`):
  - its meeting selector (the combobox `rcbMeeting`, i.e. the content the page shows) has the ID asked for. The form
    alone is not enough: ASP.NET sets the form's address from the URL requested, so another meeting's grid served
    under this address would still carry it;
  - its form posts to `TdocList.aspx?meetingId=<that ID>`;
  - it names no other meeting ID in an address.

  The meeting's name cannot be used for this: 87018 and 87019 have the same name. A page that names no meeting, shows
  another one, or names two is refused (fail-safe: a future page with a link to a related meeting would be refused
  too, and treated as the page unavailable).

The Excel export supplies the **metadata** the page lacks (Contact, Release, Related WIs, upload and reservation
times). That metadata is used only for TDocs the page validates (D4).

| The Excel export compared with the page | Verdict | Rows used | Metadata |
|---|---|---|---|
| exactly the page's TDocs, each listed once, and every compared field agrees | `exact` | the workbook's rows, every column (byte-identical to .39) | the workbook's |
| exactly the page's TDocs, each once, but a field differs (status, title, agenda item, revisions, ...) | `conflict` | the page's rows: the page decides every field it has | the workbook's (it lists the meeting's TDocs) |
| a subset of the page, or a TDoc listed twice | `partial` | the page's rows | the workbook's for its own TDocs; for the others, the snapshot |
| contains a TDoc the page does not list, or a TDoc cell that is not one TDoc number (`S4aI270001r1`) | `foreign` | the page's rows; **nothing** from the workbook | snapshot only |
| cannot be downloaded or read | `unavailable` | the page's rows | snapshot only |
| the page cannot be used, and the export is **known** to serve another meeting's list (D2) | refused | none: the update is refused, nothing is changed | — |
| the page cannot be used, otherwise | `unverified` | the workbook, as in .39, under the unchanged identity guard; reported as MEMBERSHIP NOT VERIFIED (D2, D3) | the workbook's; no snapshot is written |
| neither the page nor the export | — | none: the original download error, with the same text as before | — |

When the page can be read, the report never gets a TDoc that the page does not list.

**D2, "known to serve another meeting's list".** The export of a meeting is known foreign when either:

- the export history (`TDOC_LIST_EXPORT_HISTORY`) has a foreign mark: it was `foreign` and has not agreed since. The
  mark is set by a `foreign` read and cleared only by a later `exact` or `conflict` read (a `partial` export, behind
  the page, is no agreement and keeps the mark), so a recovery by MCC clears it by itself; or
- in the same update, it lists exactly the TDocs (`tdocListSignature_`) that another meeting read before it has on its
  page, or in an export that agreed with that page (87018's export is 87019's list). A foreign export of another
  meeting does not count: it is no meeting's list; or
- the report's state is CENTRAL's (a background run or an adopted report). CENTRAL keeps no history and no status, so
  neither the foreign mark nor a lasting warning is possible there: an unverified list is always refused.

The refusal says why: "The TDoc list of meeting 87018 was not used: its Portal TDoc list page could not be read (...),
and its Excel export has served another meeting's list since ... Which TDocs are the meeting's cannot be verified, so
nothing was changed. Run the update again when the page can be read." Membership verification is never silently
downgraded: an `unverified` read is always reported as such.

### Builds and anchors (owner decision 2026-12-21)

An identity anchor is never established from an Excel export that was not verified against the meeting's page:

| Operation | Page usable | Page not usable |
|---|---|---|
| Build Report from Scratch (new report or rebuild) | built; the anchor comes from the verified list | **refused** before the document is cleared: "The report was not built: which TDocs belong to meeting … cannot be verified …" |
| the same, with linked meetings | every linked meeting's page is needed too | **refused** if any of the pages is not usable |
| Linked Meetings, a meeting without a Portal agenda TDoc (anchor taken now) | linked; the anchor comes from the verified list | **refused**: "The meeting was not linked: …" |
| Update of a report that has no TDoc table yet (it would be the build) | updated | **refused**: "The report has no TDoc table yet and was not updated: …" |
| The legacy import (Build Initial Report, Update All from Web), which reads the export itself | imported only if the export lists exactly the page's TDocs, else **refused** | **refused** |
| Update of an existing report without an anchor | the anchor is recorded from the verified list | the D2 rules apply; **no anchor is recorded**; the next verified update records it |

This holds for ad-hoc reports in the `excel` mode too: the mode is a rollback switch for updates, not a way around
verification. Main-meeting reports are unchanged. The identity guard itself is unchanged: an unverified list is given to
it as to a reader, which records nothing.

### Field-level precedence

| Field | Source when the page is used | Compared for `conflict` |
|---|---|---|
| Membership (which TDocs) | page | yes (the verdicts above) |
| Title, Source, Type, For, Agenda item, TDoc Status | page | yes; spaces collapsed; the page's `-` counts as empty |
| Is revision of, Revised to | page | yes, as sorted lists (`A , B` = `B, A`) |
| Uploaded or not | page | yes (uploaded or not, not the time) |
| Upload time, reservation time | workbook (`exact`, `conflict`, `partial`: its own TDocs), else snapshot, else *unknown* | no |
| Contact, Release, Related WIs | workbook (as above), else snapshot, else empty | no |
| Agenda topic, link of the TDoc | page | no |

In `exact` the workbook's own rows are used, as in .39: they agree with the page in every compared field. In
`conflict` the differing fields are logged (up to 20) and counted; the update says so as information ("ℹ"). The
page's `-` for an empty field is written as empty, as the workbook has it.

Every set of rows then goes through the **same** grouping as before (`groupTdocListRows_`, the former body of
`downloadAndGroupTdocs_`). That covers the identity guard (`assertTdocListIdentity_`, or `assertLinkedSourceIdentity_`
for a linked meeting), the agenda selector, the Document Reallocations, and the upload-time and reservation-time
session rules. The guard itself has not changed and is not bypassed.

### Metadata, never invented

- **Snapshot.** Validated metadata is stored per meeting ID in `TDOC_LIST_SNAPSHOT_<id>`: a head plus pieces of 8,000
  characters, at most 12 pieces. Only metadata from an `exact` read, or from a `partial` read for the workbook's own
  TDocs, is stored. A merge never replaces a value with an empty one, never replaces a time with a date only, and never
  drops a TDoc, so historical metadata is kept. The pieces are written in two alternating generations (`_a1…`,
  `_b1…`): the head names the new generation only once all its pieces are written, so a write that stops half-way
  leaves the earlier snapshot whole. A snapshot whose values have not changed is not written again.
- **Unknown times.** A TDoc that the page shows as uploaded but whose upload time is unknown gets an *unknown* time. An
  unknown time assigns no session, and the Session column keeps its existing cell (a manual `set` assignment still
  applies). A TDoc that the page shows as not uploaded counts as not uploaded. A reservation is *unknown* only when no
  source has it; an agreeing workbook that says "not reserved" is believed.
- **Existing tables.** An existing TDoc table is not rewritten. As before, an update changes only its Status. Manual
  sessions, minutes, dispositions, attendance and reallocations are not touched.
- **Back-fill (D5), prepared, not active.** `previewTdocMetadataBackfill()` (script editor; writes nothing) lists the
  TDoc tables whose Contact cell is **empty** and for which a snapshot (validated metadata) has a contact. A cell with
  any text is never a candidate, whoever typed it. The Session column is not part of it: an automatic session follows
  the upload time once it is known, as before, and a manual assignment is never touched. A back-fill that writes
  exactly the previewed cells is a later step with its own owner approval; it is not in this candidate.

### When things are written

- The snapshot, and `TDOC_LIST_SOURCE_STATUS`, are written only at the **end of an update or a build that
  succeeded**: `continuousUpdateCore_` and `buildSkeletonWithTdocTables` begin a run (`beginTdocListSourceRun_`)
  and commit it (`commitTdocListSources_`) as their last step. A failed update discards it. Several updates in one
  execution (the CENTRAL scheduler) each start with an empty record.
- `TDOC_LIST_SOURCE_STATUS` is written only when a read was not `exact`, or a snapshot could not be kept. It is
  deleted when every read was `exact`.
- `TDOC_LIST_EXPORT_HISTORY` keeps, per meeting ID, the verdict of the last comparison and since when it has held:
  since when the export agrees, or since when it is foreign (D2). An entry is rewritten only when the verdict changes;
  an `unverified` read does not change it.
- The status is not rewritten when only its time would change. Repeated updates leave the properties as they are.
- A refused or failed run writes nothing.
- The status keeps the degraded reads that fit in 8,500 characters, and counts the rest; it is always valid JSON.
- An update or a build in the `excel` mode removes a status left from the `verified` mode.
- Readers write nothing: Close Report, the session dialogs, the Linked Meetings preview, Report Status Summary and
  `diagnoseTdocListSources`.
- A report whose state is CENTRAL's keeps no snapshot and no status: a background run (`addon-background`) and an
  adopted report (`addon-interactive`, registered). That store is the Script Properties shared by every report the
  add-on serves (500 KB in all); a snapshot could take up to 96 KB per meeting. The messages of the run are still
  shown.

The commit writes the export history first, on its own: a snapshot that cannot be written (quota) loses neither the
history nor the status, which then names the snapshot not kept.

### Snapshot limits (D6)

- One snapshot: at most 12 pieces of 8,000 characters (about 400 TDocs).
- All snapshots of the report together (primary and linked meetings): at most 200,000 characters, counted from the
  heads, without the snapshot being replaced (`tdocListSnapshotRoom_`).
- All properties of the report at the peak of the write: at most 450,000 bytes in UTF-8 (Apps Script allows 500 KB).
  The meeting's earlier snapshot counts as well, because both generations exist until the new head is written.

Above any limit the snapshot is **not kept**: the earlier one stays, the log and Report Status Summary say so. The
limits apply only to the snapshot: the TDoc list, the rows used and the document are exactly those of an update
without the limit (tested).

### CENTRAL: failed background updates (owner decision 2026-12-21)

A background update that fails (refused by D2 or by the identity guard, a download error, any other error) was only in
the execution log. It is now kept with the report's registration: `lastFailure` `{at, since, count, error}`, removed by
the next update that succeeds, and `lastWarnings`, what the last successful update said of its TDoc lists. Shown in:

- **Add-on Status**: "⚠️ AUTOMATIC UPDATE FAILED: 3 failed update(s) in a row since …" with the reason and the time of the
  last good update; and every *other* registered report with a problem, by meeting name (never by document ID);
- **Report Status Summary** of that report, first.

An execution that Apps Script stops (time limit) can record nothing. For it, an enabled report without a successful update
for its interval plus two hours is shown as **AUTOMATIC UPDATE OVERDUE**. This takes effect when CENTRAL itself gets this
release (its own owner gate). It is shown when somebody opens these dialogs; no e-mail is sent. A report whose automatic
updates are switched off shows nothing; switching them on again removes an old failure and starts the overdue time anew.

### Linked meetings

Each linked meeting is read the same way and independently, by its own meeting ID: its own page, its own workbook, its
own snapshot and its own history entry. For 87019, the page lists S4aI270001–005, and the workbook is `exact` for it.
A read of one meeting never writes another meeting's snapshot (tested: 87018 recovers while 87019's page is down).

## Where it applies

There is a single path. `downloadAndGroupTdocs_` dispatches to `readVerifiedTdocList_` in the verified mode. All the
following go through it:

| Function | Path |
|---|---|
| Update Report Now, the automatic update (`continuousUpdateCore_`) | `downloadAndGroupTdocs_` |
| Report creation (build) | `downloadAndGroupTdocs_` |
| Linked Meetings preview, linking and updates | `downloadAndGroupLinkedTdocs_` (once per meeting) |
| Session management (Assign Sessions, the session column, statistics) | `downloadAndGroupTdocs_`; `refreshRegistrationSessionColumn_` skips unknown evidence |
| Revisions (status, Revised To) | from the rows used |
| Close Report (`readMeetingTdocScope_`) | the same reader. Its source is "Portal HTML fallback" when page rows were used; the page fallback of 2.26.3 is unchanged |
| agenda.csv discovery and build; the uploaded agenda's checks | `readTdocListWorkbook_` → `verifiedTdocListValues_` |

These are unchanged: the legacy web import (`downloadAndProcessFromWeb`), Check Connections, and the Disposition
Summary, which reads the report and not the Portal.

## Properties (document properties of the report)

| Key | Value | Written by |
|---|---|---|
| `TDOC_LIST_SOURCE_MODE` | `verified` or `excel`. If missing, ad-hoc reports use `verified` and main-meeting reports use `excel` | the owner, by hand (rollback switch) |
| `TDOC_LIST_SNAPSHOT_<meetingId>` (+ `_a1` … or `_b1` …) | `{v, g, n, length, at}` head (g: the generation) plus the JSON pieces | update or build that succeeded |
| `TDOC_LIST_SOURCE_STATUS` | the reads of the last update or build that were not `exact`, `more`: those that did not fit; `notKept`: snapshots not kept (D6) | update or build that succeeded |
| `TDOC_LIST_EXPORT_HISTORY` | `{v:1, meetings:{<id>:{verdict, at, foreignSince, agreedAt}}}` (D2) | update or build that succeeded |

## What the user sees

Three classes (D3), never mixed up. A completed update is **not an error**: *Update Report Now* opens the window "Update
completed: note on the TDoc list", which begins "The report was updated." and then has the text of the table. It appears
after the update has finished and waits for nothing; if it cannot be shown, the update has still succeeded, and the text
is in the log and in Report Status Summary. (Until 2026-12-21 this candidate raised the text as an error; found in the
first validation on the disposable copy.) Only a refused or incomplete update is an error.

| Class | When | Update Report Now | Report Status Summary |
|---|---|---|---|
| membership not verified | `unverified`: the page could not be used | "MEMBERSHIP NOT VERIFIED -- the TDocs of meeting … were taken from the Excel export alone: …" | ⚠️ TDOC LIST MEMBERSHIP NOT VERIFIED (shown first) |
| metadata incomplete | membership verified by the page; some contacts or times unknown | "METADATA INCOMPLETE -- The TDocs of meeting … were taken from the Portal's TDoc list page (31 TDocs; membership verified). … Not available: 15 upload time(s), … (not invented; existing sessions and table contents kept)." | ⚠️ TDOC LIST METADATA INCOMPLETE |
| information | membership verified, metadata complete, but not `exact` (`conflict`, or metadata from the snapshot) | the paragraph without a heading | ℹ TDOC LIST SOURCE |

- The warnings stay in Report Status Summary until an update in which the condition is gone (the status is removed
  then).
- **Close Report**: the source is shown as "Portal HTML fallback", the name Close Report already uses for the page.
- **Log**: one line per decision, e.g. `TDoc list sources (meeting …)`, `TDoc list snapshot of meeting …: n TDoc(s)
  kept`, `... NOT kept -- ...`, `External TDoc verification source: Portal HTML fallback (…)`.
- **`diagnoseTdocListSources()`** (run from the script editor; writes nothing). For each meeting (primary and linked)
  it logs: the page's TDoc count, the verdict for the Excel export (with the TDocs not on the page, and the page's
  TDocs missing from the export), and the snapshot. Use it before and after any change to a report.
- **`previewTdocMetadataBackfill()`** (script editor; writes nothing): the D5 candidates.

## Owner decisions (D1–D6)

As decided by the owner on 2026-12-20, and implemented in this candidate:

| # | Decision | Implementation |
|---|---|---|
| D1 | **Approved.** Verified HTML-first retrieval for AHG (ad-hoc) reports; the existing Excel behaviour for main meetings | `verified` for ad-hoc reports, `excel` for main-meeting reports; `TDOC_LIST_SOURCE_MODE` overrides per report |
| D2 | **Modified.** Keep the identity guard, but fail safely when the page is unavailable and the export is known to have returned a foreign meeting's list; never silently downgrade membership verification | the refusal above (history, same-update signature); otherwise `unverified`, always reported as MEMBERSHIP NOT VERIFIED; the guard unchanged |
| D3 | **Approved.** A successful update with verified membership but incomplete metadata shows a persistent warning, distinct from unverified membership | the three classes of § What the user sees |
| D4 | **Approved.** The page decides membership; the export supplies metadata for validated TDocs only | the verdict table and § Field-level precedence |
| D5 | Preserve all existing table information; prepare a safe future back-fill of missing automatically generated metadata; never overwrite manual information or session assignments | existing tables untouched; `previewTdocMetadataBackfill()` (read-only); the back-fill itself is a later, separately approved step |
| D6 | **Approved** with the snapshot limit; verify the cumulative limits across linked meetings; exceeding them cannot truncate the TDoc list | § Snapshot limits |

Further owner decisions, 2026-12-21:

| Decision | Implementation |
|---|---|
| Refuse new AHG builds when membership cannot be verified; never an anchor from an unverified export | § Builds and anchors |
| The existing-report fallback rules approved | D2, unchanged |
| CENTRAL's fail-safe accepted, failures visible in operational reporting | § CENTRAL: failed background updates |
| Regression tests for the duplicate-name defect and for the recovery after MCC renames 87019 to "MBS SWG post 138/2" | test sections N and O |

**First validation on the disposable copy (2026-12-21).** Test section P reproduces what it reported, on T-2026.10.39 and on
this code, with the same result:

- *E-mail discussion.* An update writes a cell again from the messages since the e-mail start date. A Drive copy has no
  stored messages. If its start date is later than that of the original report (without a stored one: the meeting start
  date), the older lines go; with the right start date the next update brings them back while the list's RSS still has them.
  When configuring a copy, take the **e-mail start date and the time zone** from the original.
- *Reallocations.* A row in Document Reallocations places new TDocs and those of a build. An update does not move a TDoc
  table that is already in the report; *Apply Document Reallocations* does.

**Agenda items in Linked Meetings (2026-12-21).** The dialog said that items 2.4, 2.6 and 2.7 of 87019 did not exist in the
copy, although their headings were there. It knew only the agenda stored by the last build (`PARSED_AGENDA`), which a copy
made in Drive does not have. Updates and reallocations find an item by its heading. Now both count, in the preview, the
mapping, the dialog and the update:

- A heading counts when an update would place TDocs under it: not normal text, the number followed by a blank (not a tab),
  above the Attendance section and the Disposition Summary. So linking never leads to a second heading.
- An item without a heading and not in the stored agenda is still to be mapped or excluded by the owner.
- A build uses the agenda it has just read, not the headings it is about to clear.
- `diagnoseLinkedMeetingAgenda()` (script editor; writes nothing) shows the stored agenda, the headings and what is offered.

**"Revised to S4AI270001" (2026-12-21).** Every release so far wrote the number in capitals when an update filled the
Disposition of a table that was already there (a build wrote it correctly). Now it is written as the Portal spells it. Where
a cell has exactly that earlier text for the revision the Portal names, the next update replaces the wrong letters only;
typed text around it, links and formatting stay. This applies to every report that gets this release, also main meetings,
whose numbers (`S4-261234`) are the same either way.

The counts of the Disposition Summary grow with the TDocs of a linked meeting, one update after they were inserted (the
one-update delay of docs/ISSUE28_PHASE_A.md).

**The MCC rename.** MCC confirmed that the duplicate name was unintentional and proposed the correction. Nothing here
depends on it. Meetings are read, linked, checked and kept by meeting ID; a name is only shown. If the name changes
between the preview and the linking, the preview has to be repeated. A meeting linked before the rename keeps the old name
in the Linked Meetings dialog; nothing else uses it. Once the export agrees with the page, the foreign mark, the warning
and the refusal during outages end with the next update, without any setting.

The rename was live on 2026-12-21 at 07:23 UTC. It corrected 87019 (a new workbook, exactly its 5 TDocs) but **not 87018**:
its export is still, byte for byte, the workbook of 87019 written on 2026-12-18. Test section O runs these responses.

**How far the defect goes (read-only audit, 2026-12-21).** The 35 SA4 ad-hoc meetings of 2026 and 2027 in the Portal: 27
exports list exactly the TDocs of the page, 6 meetings are empty on both sides, and 2 exports are another meeting's: 87018
and 86178. Both are pairs with the same title (87018/87019 until the rename, 86178/84512); no meeting with a unique title is
affected. The export looks like a stored file named after the meeting title in the meeting's Docs folder (an inference).
Two consequences:

- a rename alone does not correct a file that is already wrong: 87018 stays on its page until its file is written again;
- a stored export can be older than the page: that of 87027 has the right 35 TDocs, but not the "Revised to S4aP270001"
  made later in 87028. The page decides (`conflict`).

## Limitations

1. **No snapshot exists for 87018.** The defect predates this code, so the 31 TDocs of 87018 have never had a
   validated workbook. Their Contact and Release values, and their upload and reservation times, show as *not
   available* until the Portal serves an agreeing export. TDoc tables that already exist in the report keep their
   content.
2. **Session dialogs.** Assign Sessions and the statistics show *unknown* for TDocs whose times are unknown. Manual
   assignments still work.
3. **Reservation-clock alert.** The 6-hour reservation alert cannot fire for a TDoc whose reservation time is unknown.
4. **One page per list.** A list that the page splits across pages ("displaying 1 to 50 of 116" without the rest) is
   not complete, so the page is not used. The export is then used only if it is not known foreign, and reported as
   MEMBERSHIP NOT VERIFIED (D2). Every SA4 ad-hoc list seen so far fits on one page, including the 116 of 86178.
5. **HTML layout dependence.** If the Portal changes the page layout (or the form's meeting ID), the parser or the
   page-identity check refuses the page. The report then behaves as with the page unavailable (D2); it is never given
   wrong rows.
6. **One more fetch per meeting and run** (the page). The automatic update stays within its quotas, but each list now
   takes two fetches. When the page cannot be used and the workbook alone is then refused, Close Report's 2.26.3
   fallback tries the page a second time.
7. **CENTRAL keeps no snapshot.** Background runs and adopted reports keep no snapshot, no status and no history
   (§ When things are written). Their update messages still say what was used. When the page cannot be used there,
   the update is refused (D2), never taken unverified; the next update with the page readable succeeds. During a page
   outage this also blocks the readers of such a report that go through the same check (Close Report's external
   check, the session dialogs, the Linked Meetings preview), which .39 served from the export under the identity
   guard. The owner accepted this on 2026-12-21; a failed background update is shown (§ CENTRAL: failed background
   updates). The meeting selector is read in either order of its settings; if
   the Portal changes the page beyond that, every page is refused and these reports wait for a fix. A report with
   linked meetings, like MBS, is not updated by CENTRAL at all (issue #36).
8. **Two page fetchers.** Close Report's 2.26.3 fallback (`readPortalTdocListPageScope_`) keeps its own fetch, so that
   its released messages do not change. Both use the same parser.
9. **agenda.csv and the uploaded agenda.** `verifiedTdocListValues_` treats a report without a saved meeting type as
   ad-hoc, because its callers serve only ad-hoc reports (agenda.csv discovery and build of a new report, before its
   type is saved; the uploaded agenda, refused for any other report). They read the document's own properties.
10. **Build resumed in a later execution.** A build whose download and end fall in different executions (large-build
   checkpoints) keeps no snapshot for that build; the next update keeps it.
11. **D2 without history.** For a report whose history has no foreign mark (a new report, or after the property was
   deleted), the same-update signature check sees only the meetings read before the one whose page failed. A foreign
   export that matches no other list of the update is then used as `unverified`, under the identity guard, and
   reported as MEMBERSHIP NOT VERIFIED.
12. **No build and no linking while the page is unavailable** (owner decision 2026-12-21, § Builds and anchors). An
   ad-hoc report cannot be built, rebuilt or (without a Portal agenda TDoc) linked to another meeting until the Portal
   page can be read again. A refused build leaves the document and the properties as they are, except the cached agenda
   (`PARSED_AGENDA`), which every build reads first.
13. **Smaller points.** The status's time is that of the first update that reported it (it is not rewritten when
   unchanged). Snapshots of meetings that are no longer linked are kept and count toward the 200,000 total; they can be
   deleted by hand. A Contact cell holding only a person chip may read as empty to the back-fill preview (it is a
   preview: nothing is written).
14. **`conflict` reorders within an agenda item for a build.** When the page decides, a new build places the TDocs of
   an agenda item in the page's order; the workbook's order may differ. Existing reports are not reordered.

15. **TDoc numbers of another form.** The page of 85034 lists S4aA0026 to S4aA0034 (no year). They are not SA4 document
   numbers for the tool, so the page is not usable and the export is not accepted, as in T-2026.10.39.

## Migration and validation (MBS, on a disposable copy)

Nothing here touches the live MBS report, the master template, CENTRAL or another report. Owner steps are marked
**[owner]**.

**A Drive copy does not carry the report's state.** Document properties, script properties and triggers are not
copied (issue #28): the copy has no `MEETING_ID`, `MEETING_TYPE`, `TDOC_LIST_ANCHOR`, ad-hoc sessions, linked
meetings or attendance state, and no automatic update. The body (TDoc tables, minutes, dispositions, attendance tables,
the Document Reallocations table) is copied. The copy must therefore be configured before it can be validated, and it
must be checked that it has no automatic production-related operation.

1. **[owner]** Make a copy of the MBS report with DISPOSABLE in its name. Give its document ID and its bound script ID.
   Do not register it in CENTRAL and do not install add-ons in it.
2. Check the name, the binding and the release (T-2026.10.39), back the script up, and push the candidate plus the
   copy-only helper (`Rc40CopyCheck.js`, not part of the release) with compare-and-swap. The push tool refuses the
   production IDs and any document whose name lacks "DISPOSABLE".
3. **[owner]** Helper: inventory (read-only), isolate (deletes triggers; expected: none), fingerprint. The fingerprint
   comes **before** the configuration, so that a change made by configuring is seen too.
4. **[owner]** Configure through the menus (owner decision: option (a)): Configure Meeting with **87018 only**, then the
   sessions as in the production report. The reallocations are in the copied document. The helper's configuration check
   compares with the expected values and with what the copied document shows, and lists the rest for comparison with the
   production dialogs. Not before it is as expected:
5. **[owner]** `diagnoseTdocListSources`, then Update Report Now. Expected: 87018 page 31 TDocs, Excel `foreign`; success
   with "METADATA INCOMPLETE -- … (31 TDocs; membership verified)"; the identity anchor taken from the verified list.
   Helper: validation of 87018 alone (31 TDocs, none of 2027).
6. **[owner]** Linked Meetings → preview and link 87019 (complete, 5 TDocs), Update Report Now twice. Expected:
   - 31 primary TDocs, 5 linked TDocs, 36 unique TDocs, each table once;
   - reallocations S4aI260133 4.5→2.7 and S4aI260128 2.7→2.6;
   - the predecessors 270001←260131 (2.6), 270002←260128 (2.7), 270003←260127 (2.6), 270004←260130 (2.4); 270005
     new (2.7).
7. **[owner]** Helper: validation (the above, and minutes, dispositions, e-mail lines, Session column, attendance and
   other text as in the fingerprint).
8. **[owner]** Helper: a simulated outage of the 87018 page (build and update refused, nothing changed) and a simulated
   corrected export (recognized by itself, the document unchanged). Then one real Update Report Now and the validation
   again.
9. **[owner]** `previewTdocMetadataBackfill` (nothing written), then the helper's finalize step; the helper file is
   removed with the next push.
10. Record the evidence (logs, the diagnostics before and after, the counts, the fingerprint results) in a local
    evidence folder.

Production adoption of MBS is a separate step with its own owner gate. It repeats the update, linking and checks on the live report after
the release (without the configuration step: the live report has its properties). With 2.33.0 the update needs no
change to the anchor, the meeting IDs or the minutes.

## Rollback

- **Per report, no code change:** set the document property `TDOC_LIST_SOURCE_MODE` to `excel`. The report then
  reads the workbook alone in updates, as .39 does (a build still needs the page, § Builds and anchors; the document as .39 makes it: test A and the ledger in
  `tests/helpers/before-structure-fix.js`). The only differences left are the bookkeeping of the run, and the removal
  of an earlier `TDOC_LIST_SOURCE_STATUS`. For MBS
  that means updates are refused again by the identity guard, but nothing is lost.
- **Code:** push the .39 bundle back from the read-back that was kept. The snapshot and status properties are ignored
  by .39; they can stay, or be deleted by hand.

## Adoption for RTC, Audio and 6G (after MBS succeeds)

These reports are not touched by this candidate. The same architecture applies to each, with **no meeting-specific
code, property or workaround**: the mode follows the meeting type (D1), and each meeting, primary or linked, is read
by its own ID. Adopt them one at a time, after the MBS validation and the release, each with its own owner gate.

For each report:

1. **Inventory (read-only).** Record its release, its primary and linked meeting IDs, its meeting type, whether
   CENTRAL serves it, and its triggers. For CENTRAL-served reports note Limitation 7 (no snapshot, no status kept).
2. **Diagnosis on a disposable copy.** Make a copy, configure it as in § Migration step 4, push the release to the
   copy, run `diagnoseTdocListSources`. Record each meeting's verdict and the page's count, and compare the count with
   the report's TDoc tables.
3. **Expected outcome by verdict:**
   - `exact`: the update after adoption is byte-identical to the current one (test A); only one more fetch per meeting;
   - `conflict`: the page's fields are used for new tables; existing tables keep their content; review the logged
     fields;
   - `foreign` or `partial` (for example 6G, 86178: the export serves earlier calls; expect the 116 TDocs of the
     page): the update succeeds from the page, with METADATA INCOMPLETE until a validated export or snapshot exists;
   - the page unusable: MEMBERSHIP NOT VERIFIED, or a refusal when the export is known foreign (D2). Investigate before
     adoption. No report can be built while a page is unusable (§ Builds and anchors).
4. **Validation on the copy:** an update, a second update (idempotence), Report Status Summary, and the fingerprints of
   minutes, dispositions and attendance unchanged.
5. **Production:** push the release bundle with compare-and-swap against the report's current read-back, run one
   update and Report Status Summary. Keep the read-back as the rollback point. Rollback per report:
   `TDOC_LIST_SOURCE_MODE=excel`.
6. The adoption of AHG .39 (`docs/AHG_REVISIONS_FOLDER.md`) and issues #41, #42 and #44 are separate and are not part
   of this change.

## Tests

- `tests/resilient-tdoc-list.test.js`, sections A–R:
  - agreement (byte-identical to .39);
  - MBS 87018 and 87019 with the real fixtures (update, preview, link, 36 TDocs, reallocations, predecessors,
    idempotence);
  - 86178 and 86172;
  - incorrect, incomplete, stale and unavailable Excel and HTML; pagination; missing timestamps; duplicate TDocs;
    cross-year revisions;
  - snapshots (merge, chunks, cap);
  - CENTRAL background;
  - Close Report;
  - a reproduction of the refusal on .39.
  - section K, one check per finding of the independent review: non-canonical TDoc cells; nothing kept by a failed
    update; CENTRAL (background, adopted); a new run per document; the excel mode clears the status; "not reserved";
    a time beats a date; unreadable metadata of an agreeing workbook; a snapshot write that stops half-way; a long
    status.
  - section L, the owner decisions and the additional validation: the same TDocs with different status, title, agenda
    item and revisions (`conflict`; every table as with the agreeing workbook; repeated updates); the page of another
    meeting, a page naming no or two meetings; paginated, short, pager-less and truncated pages; D2 refusals (history,
    same-update signature) and a legitimate outage (MEMBERSHIP NOT VERIFIED, not METADATA INCOMPLETE) and its end;
    MCC fixing the export (synthetic workbook: `exact`, the foreign mark and the status cleared, typed minutes and
    contacts kept, the back-fill preview) and breaking again; snapshot isolation between 87018 and 87019; D6 with
    other meetings' snapshots and with the properties near their limits (the snapshot not kept, the tables as without
    the limit).
  - section N, the owner decisions of 2026-12-21: builds and rebuilds refused without a usable page (page down, another
    meeting's page, paginated, `excel` mode, a linked meeting's page down); no anchor from an unverified update or
    link; main meetings as before; the duplicate-name defect of today, the rename to "MBS SWG post 138/2" (before,
    during and after linking), the corrected export recognized by itself, an outage after it, and a relapse, with typed
    minutes kept; CENTRAL failures kept, shown, removed and bounded; the first list of an empty report and the legacy
    import refused; main meetings in the `verified` mode as before.
  - section O, the real responses of 2026-12-21 (`tests/fixtures/portal-lists-20261221`): 87019 renamed and exact with its
    new workbook (other date format, the same times); 87018 still foreign; the linked report unchanged by the rename;
    86178 and 84512, one title and one file; 87027 with an export older than the page.
  - section P, the first validation on the disposable copy: the six e-mail cells and the reallocation reproduced on
    T-2026.10.39 and on this code; the notice after a completed update (shown, not raised; escaped; the update succeeds
    without it; a refused or incomplete update stays an error);
  - section Q, the agenda items of Linked Meetings, for a copied report and an existing one;
  - section R, the spelling of "Revised to", and the count of the Disposition Summary with a linked meeting.
- The fake Portals of the suites about other features serve no page, so `loadCode()` lets their builds take the export as
  before the 2026-12-21 rule, unless a suite asks for the rule (`requirePortalPage: true`, as this suite does).
- Suites whose fakes serve no Portal page now see MEMBERSHIP NOT VERIFIED on every ad-hoc update (D2, D3).
  `withUnverifiedTdocList()` (`tests/helpers/template-report.js`) checks that this line is all the resilient TDoc list
  adds to a result, and leaves it out, so these suites still run the verified path (`adhoc-integration`,
  `adhoc-tdoc-sessions`, `disposition-summary-close-report`, `report-structure-fix`). The backward-compatibility checks
  of `i36-linked-meetings` and `i38-uploaded-agenda` compare the properties without the resilient list's own keys.
- Existing tests that check the mechanics of the workbook-only source pin `TDOC_LIST_SOURCE_MODE=excel`
  (`tests/close-report-portal-page-fallback.test.js`). Where the verified source intentionally changes the fetch count,
  the expectation was updated with a comment (`adhoc-session-status`, `adhoc-tdoc-sessions`,
  `disposition-summary-close-report`, `tdoc-list-identity`, `i36-linked-meetings`). Their fakes do not serve the page,
  so they run the `unverified` path; the `exact` path with sessions, upload times and the Session column is covered by
  `tests/resilient-tdoc-list.test.js` with the real 86172 data. Source checks that looked for the grouping in
  `downloadAndGroupTdocs_` now look in `groupTdocListRows_`, where it moved unchanged (`meeting-context`,
  `tdoc-agenda-filter`).
- The ledger `tests/helpers/resilient-list-ledger.json` restores the .39 `Code.js` and `ReportCreator.js` exactly.
