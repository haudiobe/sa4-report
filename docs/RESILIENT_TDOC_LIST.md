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

The meeting's own page is the **authoritative list of which TDocs belong to the meeting**. The page is used only when
it passes the parser of Close Report (`parsePortalTdocListPage_`):

- it is one complete list: the pager reads "N contributions found, displaying 1 to N";
- every row has twelve cells;
- no TDoc number appears twice.

The Excel export supplies the **metadata** the page lacks (Contact, Release, Related WIs, upload and reservation
times). That metadata is used only while the export agrees with the page.

| The Excel export compared with the page | Verdict | Rows used | Metadata |
|---|---|---|---|
| exactly the page's TDocs, each listed once | `exact` | the workbook's rows, every column (byte-identical to .39) | the workbook's |
| a subset of the page, or a TDoc listed twice | `partial` | the page's rows | the workbook's for its own TDocs; for the others, the snapshot |
| contains a TDoc the page does not list, or a TDoc cell that is not one TDoc number (`S4aI270001r1`) | `foreign` | the page's rows; **nothing** from the workbook | snapshot only |
| cannot be downloaded or read | `unavailable` | the page's rows | snapshot only |
| the page itself cannot be used | `unverified` | the workbook, as in .39; the identity guard decides; the log says it was not checked | the workbook's |
| neither the page nor the export | — | none: the original download error, with the same text as before | — |

When the page can be read, the report never gets a TDoc that the page does not list.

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

### When things are written

- The snapshot, and `TDOC_LIST_SOURCE_STATUS`, are written only at the **end of an update or a build that
  succeeded**: `continuousUpdateCore_` and `buildSkeletonWithTdocTables` begin a run (`beginTdocListSourceRun_`)
  and commit it (`commitTdocListSources_`) as their last step. A failed update discards it. Several updates in one
  execution (the CENTRAL scheduler) each start with an empty record.
- `TDOC_LIST_SOURCE_STATUS` is written only when a read was degraded (any verdict other than `exact`). It is deleted
  when every read was `exact`.
- A refused or failed run writes nothing.
- The status keeps the degraded reads that fit in 8,500 characters, and counts the rest; it is always valid JSON.
- An update or a build in the `excel` mode removes a status left from the `verified` mode.
- Readers write nothing: Close Report, the session dialogs, the Linked Meetings preview, Report Status Summary and
  `diagnoseTdocListSources`.
- A report whose state is CENTRAL's keeps no snapshot and no status: a background run (`addon-background`) and an
  adopted report (`addon-interactive`, registered). That store is the Script Properties shared by every report the
  add-on serves (500 KB in all); a snapshot could take up to 96 KB per meeting. The messages of the run are still
  shown.

### Linked meetings

Each linked meeting is read the same way and independently, by its own meeting ID: its own page, its own workbook, its
own snapshot. For 87019, the page lists S4aI270001–005, and the workbook is `exact` for it.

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
| `TDOC_LIST_SOURCE_STATUS` | the degraded reads of the last update or build, `more`: those that did not fit | update or build that succeeded |

## What the user sees

- **Update Report Now** after a degraded read: the success message adds one paragraph per meeting. For example: *"The
  TDocs of meeting 87018 were taken from the Portal's TDoc list page (31 TDocs). The Excel export was NOT used: 5 of its
  5 TDocs are not on the meeting's page (S4aI270001, …) -- it is another meeting's list. Not available: 31 upload
  time(s), … (not invented; existing sessions and table contents kept)."*
- **Report Status Summary**: a section headed "⚠️ TDOC LIST SOURCE (last update …)" with the same lines, shown until
  an update in which every read is `exact` again.
- **Close Report**: the source is shown as "Portal HTML fallback", the name Close Report already uses for the page.
- **Log**: one line per decision, e.g. `TDoc list sources (meeting …)`, `TDoc list snapshot of meeting …: n TDoc(s)
  kept`, `External TDoc verification source: Portal HTML fallback (…)`.
- **`diagnoseTdocListSources()`** (run from the script editor; writes nothing). For each meeting (primary and linked)
  it logs: the page's TDoc count, the verdict for the Excel export (with the TDocs not on the page, and the page's
  TDocs missing from the export), and the snapshot. Use it before and after any change to a report.

## Owner decisions (D1–D6)

The candidate implements the proposal in each row. Each can be changed before release.

| # | Question | Proposal implemented |
|---|---|---|
| D1 | Default modes | `verified` for ad-hoc reports, `excel` for main-meeting reports (none was affected; their lists are larger and paginated). A main-meeting report can opt in with the property |
| D2 | The page cannot be used | Use the workbook alone, as .39 does, under the unchanged identity guard, and log that it was not checked. The alternative is to refuse the update |
| D3 | How a degraded update is reported | The update succeeds, its message says what was used and what is unknown, and Report Status Summary keeps the warning. It is not reported as a failure |
| D4 | `partial` (the workbook is behind the page) | Use the page's rows. Metadata is taken from the workbook for its own TDocs only |
| D5 | Back-filling an existing table's empty Contact or upload cells from a later `exact` read | Not done. Existing tables keep their content, as with every update since .17 |
| D6 | Snapshot size | Capped at 12 × 8,000 characters (about 400 TDocs). Above the cap the snapshot is not written and the log says so. The update itself is not affected |

## Limitations

1. **No snapshot exists for 87018.** The defect predates this code, so the 31 TDocs of 87018 have never had a
   validated workbook. Their Contact and Release values, and their upload and reservation times, show as *not
   available* until the Portal serves an agreeing export. TDoc tables that already exist in the report keep their
   content.
2. **Session dialogs.** Assign Sessions and the statistics show *unknown* for TDocs whose times are unknown. Manual
   assignments still work.
3. **Reservation-clock alert.** The 6-hour reservation alert cannot fire for a TDoc whose reservation time is unknown.
4. **One page per list.** A list that the page splits across pages ("displaying 1 to 50 of 116" without the rest) is
   not complete, so the page is not used and the workbook alone applies (D2). Every SA4 ad-hoc list seen so far fits on
   one page, including the 116 of 86178.
5. **HTML layout dependence.** If the Portal changes the page layout, the parser refuses the page. The report then
   falls back to the workbook alone (D2); it is never given wrong rows.
6. **One more fetch per meeting and run** (the page). The automatic update stays within its quotas, but each list now
   takes two fetches. When the page cannot be used and the workbook alone is then refused, Close Report's 2.26.3
   fallback tries the page a second time.
7. **CENTRAL keeps no snapshot.** Background runs and adopted reports keep no snapshot and no status (§ When things
   are written). Their update messages still say what was used. A report with linked meetings, like MBS, is not
   updated by CENTRAL at all (issue #36).
8. **Two page fetchers.** Close Report's 2.26.3 fallback (`readPortalTdocListPageScope_`) keeps its own fetch, so that
   its released messages do not change. Both use the same parser.
9. **agenda.csv and the uploaded agenda.** `verifiedTdocListValues_` treats a report without a saved meeting type as
   ad-hoc, because its callers serve only ad-hoc reports (agenda.csv discovery and build of a new report, before its
   type is saved; the uploaded agenda, refused for any other report). They read the document's own properties.
10. **Build resumed in a later execution.** A build whose download and end fall in different executions (large-build
   checkpoints) keeps no snapshot for that build; the next update keeps it.

## Migration and validation (MBS, on a disposable copy)

Nothing here touches the live MBS report, the master template, CENTRAL or another report. Owner steps are marked
**[owner]**.

1. **[owner]** Make a copy of the MBS report and name it "DISPOSABLE TEST COPY …". Give its document ID and script ID.
   Do not register it in CENTRAL.
2. Read back the copy's script and compare it with .39 (compare-and-swap). Push the candidate bundle to the copy only.
   Keep the read-back as the rollback point.
3. **[owner]** Run `diagnoseTdocListSources` in the copy's editor. Expected:
   - 87018: page 31 TDocs, Excel `foreign` (5 not on the page);
   - 87019: page 5 TDocs, Excel `exact`.
4. **[owner]** Run Update Report Now. Expected:
   - the update succeeds with the "taken from the Portal's TDoc list page" paragraph for 87018;
   - no TDoc S4aI270001–005 under the primary meeting's items;
   - the minutes, sessions and attendance are unchanged.
5. **[owner]** Run Linked Meetings → Preview for 87019. The preview is complete, with 5 TDocs. Link it, and confirm
   that the report is not registered in CENTRAL.
6. **[owner]** Run Update Report Now. Expected:
   - 36 unique TDocs;
   - reallocations S4aI260133 4.5→2.7 and S4aI260128 2.7→2.6;
   - linked TDocs with their predecessors: 270001←260131 (2.6), 270002←260128 (2.7), 270003←260127 (2.6),
     270004←260130 (2.4), 270005 new (2.7).
7. **[owner]** Run Update Report Now again (idempotence). Expect the same document, 36 TDocs, and no new or duplicated
   tables. Run `diagnoseTdocListSources` again: the 87019 snapshot exists, and no 87018 snapshot exists (Limitation 1).
8. Record the evidence (logs, the diagnostics before and after, the TDoc counts) in a local evidence folder.

Production adoption of MBS is a separate step with its own owner gate. It repeats steps 2–7 on the live report after
the release. With 2.33.0 the update needs no change to the anchor, the meeting IDs or the minutes.

## Rollback

- **Per report, no code change:** set the document property `TDOC_LIST_SOURCE_MODE` to `excel`. The report then
  reads the workbook alone, as .39 does (the document as .39 makes it: test A and the ledger in
  `tests/helpers/before-structure-fix.js`). The only differences left are the bookkeeping of the run, and the removal
  of an earlier `TDOC_LIST_SOURCE_STATUS`. For MBS
  that means updates are refused again by the identity guard, but nothing is lost.
- **Code:** push the .39 bundle back from the read-back that was kept. The snapshot and status properties are ignored
  by .39; they can stay, or be deleted by hand.

## Adoption for RTC, Audio and 6G (after MBS succeeds)

These reports are not touched by this candidate. Adopt them one at a time, after the MBS validation.

1. Run `diagnoseTdocListSources` on the report with its current code (.33/.35/.39 lack it; run it on a disposable copy
   with the candidate, or compare the Portal page with the export by hand). Record the verdict for each meeting.
2. If every verdict is `exact`, the update after adoption is byte-identical to the current one (test A). The only
   difference is the extra page fetch.
3. 6G (86178), whose export still serves earlier calls: expect `foreign`, and the update succeeds from the page's 116
   TDocs. Check the count against the report before the update.
4. Push the release bundle with compare-and-swap against the report's current read-back, run one update, then run
   Report Status Summary. Keep the read-back as the rollback point.
5. The adoption of AHG .39 (`docs/AHG_REVISIONS_FOLDER.md`) and issues #41, #42 and #44 are separate and are not part of
   this change.

## Tests

- `tests/resilient-tdoc-list.test.js`, sections A–J:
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
- Existing tests that check the mechanics of the workbook-only source pin `TDOC_LIST_SOURCE_MODE=excel`
  (`tests/close-report-portal-page-fallback.test.js`). Where the verified source intentionally changes the fetch count,
  the expectation was updated with a comment (`adhoc-session-status`, `adhoc-tdoc-sessions`,
  `disposition-summary-close-report`, `tdoc-list-identity`, `i36-linked-meetings`). Their fakes do not serve the page,
  so they run the `unverified` path; the `exact` path with sessions, upload times and the Session column is covered by
  `tests/resilient-tdoc-list.test.js` with the real 86172 data. Source checks that looked for the grouping in
  `downloadAndGroupTdocs_` now look in `groupTdocListRows_`, where it moved unchanged (`meeting-context`,
  `tdoc-agenda-filter`).
- The ledger `tests/helpers/resilient-list-ledger.json` restores the .39 `Code.js` and `ReportCreator.js` exactly.
