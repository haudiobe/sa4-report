# Issue #38: an uploaded Excel agenda for ad-hoc reports (Code.js 2.32.0, with issue #36)

Baseline: PR #37 (issue #36, linked meetings), itself on T-2026.10.36 / Code.js 2.31.0. Proposed release: together
with issue #36 as **T-2026.10.37**. Nothing is deployed by this change. The Master Template, T-2026.10.36, CENTRAL,
the Legacy flavour and every existing report are unchanged.

## The problem

The AHG meetings after SA4#138 share **one agenda**. It is an Excel workbook kept by the chair and not a Portal agenda
TDoc. It has five SWG sections:

- Audio 1.x
- MBS 2.x
- Video 3.x
- RTC 4.x
- 6G 5.x, with the nested items 5.5.1 – 5.5.14

The Portal TDoc lists of these meetings already use this numbering (on 2026-12-04, 87022: 13 TDocs under 1.7; 87027: one
under 5.0, four under 5.5.7). No
agenda TDoc exists, so a report could not be built: `AGENDA_TDOC_REQUIRED`. If it were built from another agenda,
every TDoc would end up under a heading that does not match its number.

## What 2.32.0 does

An ad-hoc report gets an **agenda source**:

- **Portal**: the default, and everything as in 2.31.0. This means the agenda TDoc, or the validated agenda.csv.
- **Uploaded**: a workbook uploaded in the report, with the SWG sections and items chosen for this report.

Without `AGENDA_SOURCE = 'uploaded'` nothing of this runs. The suite checks this byte for byte against the PR #37
code (tests/i38-uploaded-agenda.test.js, A).

### Where

- **🗓 Sessions and Attendance › Agenda Source…** in a created ad-hoc report.
- **Configure Meeting** shows the agenda source, links to Agenda Source… (ad-hoc reports only), and counts a usable uploaded agenda as the
  agenda requirement (`uploadedAgenda` in `MEETING_READINESS_RULES_`).
- **Create New SA4 Report** without an agenda TDoc now says: "once the report is created, Agenda Source… (🗓 menu)
  can use an uploaded Excel agenda".

The upload happens in the report, not in the master template. Its configuration is report-local.

### Agenda Source… (the dialog)

1. **Read the workbook.** The browser sends the file as base64; the server reads it and stores nothing.
2. **Choose.** The page shows the SWG sections and their items, with nested items indented. A whole section can be
   ticked, or single items. A chosen item always brings its parents and its section's root item (5.5.8 →
   5.0, 5.5, 5.5.8). An excluded item takes its children with it.
3. **Preview** (read only):
   - **The headings the next Build from Scratch writes**, in order and with their style. This includes the
     administration the build adds: the opening block, registration, the IPR reminder and its four children, and an
     AOB/Close when the selection has none. The tests compare this list with the headings of a real build, heading
     by heading and style by style (D).
   - **The numbers of the headings the build adds** (owner review C, `uploadedAgendaClosingPlan_()`). A selection
     without its own closing item gets "Any other business" and "Close of the session" after its last item. Their
     natural numbers are last + 1 and last + 2. **A number that another workbook item owns, or that the report already
     uses, is never written.** For 5.5.8 alone, 5.5.9 and 5.5.10 belong to key issues 9 and 10, so the preview:
     - names the workbook items that own them;
     - offers the free numbers after every number of the last item's section (5.7 and 5.8 in the synthetic
       workbook; 5.8 and 5.9 in the post-138 workbook, whose 6G section ends with 5.7);
     - offers to select the section's own closing item (5.6 / 5.7) instead, so the build adds no closing heading;
     - lets the owner type other numbers. They must be free, come after the last selected item, and keep AOB before
       Close.

     Apply is refused until one of these is chosen; a single child item never forces its siblings. The chosen numbers
     are stored with the record (`closing`), are part of the preview token, and are checked again by Build from
     Scratch, which writes exactly them. Unlike the released Portal path, AOB and Close never share one number.
   - **A heading of the administration on a workbook number** (opening, registration, Documents, Document
     Reallocations, IPR reminder; e.g. "5.0.1 Opening of the session" when the workbook has an unselected 5.0.1): there
     is no safe alternative, so Apply is refused until that item is selected. The build then numbers its administration
     after it. "Documents" and "Document Reallocations" are reserved even when the report has no such TDoc yet: they can
     appear later.
   - Numbers are compared as numbers (5.06 is 5.6); a typed number with a leading zero is refused, and so is a natural
     number the report cannot store (after x.999).
   - **Several sections**: a warning that the opening administration is written once.
   - **Every TDoc list of the report**, the own list and each linked meeting's:
     - how many TDocs it has and how many fall into the selection;
     - TDocs under items **outside the selection**, or under items **not in the workbook**, by item;
     - items whose title in the list differs from the workbook.
   - **The changes against the agenda in use**: added, removed, retitled, order changed. For a built report this is
     the agenda it was built with (`PARSED_AGENDA`), whatever its source; otherwise it is the stored upload.
   - A sheet too large to be stored is refused here, before anything is written.
4. **Apply.** The server reads the workbook again and computes the preview again. The preview's **token** must match:
   it covers the workbook's SHA-256, the sheet, the selection, the stored agenda and the source. Apply then needs these
   explicit acknowledgements:

   | Acknowledgement | When |
   |---|---|
   | `outside` | TDocs of a list are outside the selection: they are not placed |
   | `diff` | the agenda changes and the report is already built |
   | `rebuild` | the report is built: the agenda takes effect only at Build from Scratch, which replaces the whole document and removes the minutes typed in it; a copy was saved or there is nothing to keep |
   | `override` | the Portal has an agenda, an agenda TDoc or a validated agenda.csv: the upload replaces it as the report's agenda |
   | `unchecked` | a TDoc list could not be read, or has no "TDoc"/"Agenda item" column, so its TDocs were not checked against the selection |
   | `background` | always: the report is not registered with the CENTRAL add-on, and will not be. Registration is **not supported** (see CENTRAL below) |

   Before the acknowledgements, Apply refuses a selection whose closing numbers are not settled or whose
   administration would take a workbook number (above).

   Order of the writes:
   1. the optional private Drive copy (if it fails, nothing changes);
   2. the document mark (if it cannot be set, nothing is stored);
   3. the record and `AGENDA_SOURCE = 'uploaded'`.

   Every refusal comes before step 1.
5. **Apply changes neither the document nor what updates do.** An applied selection takes effect at the next **Build
   from Scratch**, which writes its headings and stores it as the selection in effect (`UPLOADED_AGENDA_SELECTION`).
   Until then:
   - updates use the selection of the last build;
   - a report built from another agenda keeps the released 'all';
   - a report not built yet uses the applied selection;
   - Report Status Summary, Configure Meeting and the dialog say that an agenda change is **pending** (owner review D).
     Pending means the next Build from Scratch would change the agenda in use: other numbers, titles or order against
     `PARSED_AGENDA`, or other closing numbers than the last build wrote (`UPLOADED_AGENDA_BUILT_CLOSING`).
     The dialog shows it in a red box: what Build from Scratch removes (minutes and anything typed by hand, under
     every heading) and what it keeps (the Document Reallocations table, imported attendance, the opening details of
     the sessions).

   An update never renames, moves, renumbers or removes a heading, and never creates a heading for an item outside the
   selection in effect. The minutes stay (tested: a minutes paragraph under 1.7 survives an update with a change
   pending).

   **Copy-first.** For a built report the dialog has **Save a copy of this report**
   (`saveReportCopyBeforeAgendaChange()`). It copies the report document into its folder, named "… (copy before
   agenda change <date> UTC)", and records the copy (`UPLOADED_AGENDA_BACKUP`). The copy keeps the minutes as they are,
   to copy back after the rebuild; it is not updated. Apply on a built report needs the `rebuild` acknowledgement.

   **Build from Scratch** asks its question as before. When it changes the agenda of a built report, the question starts
   with `⚠️ AGENDA CHANGE` (`uploadedAgendaBuildWarning_()`, called by `confirmTemplateBuildFromScratch_()`):
   - the new headings, the headings that go (with their minutes and TDoc tables), the renamed and reordered ones,
     compared with the agenda in use (`PARSED_AGENDA`);
   - "Minutes typed under ANY heading are removed, also under the headings that stay";
   - ✅ a copy saved after the agenda was applied, or ❌ no such copy, with where to make one (after a switch to the
     Portal agenda: ℹ the date of the last copy).

   A build back to the Portal agenda while the uploaded one is in effect warns the same way.
6. **Use the Portal agenda again** keeps the stored workbook and sets `AGENDA_SOURCE = 'portal'`. Until the next Build
   from Scratch the report keeps the uploaded agenda it was built with: the same selector, the same mark, and the same
   "outside" warning. That Build from Scratch reads the Portal agenda and every TDoc, then ends the selection and the
   mark. **The stored uploaded agenda again** goes through the preview and Apply ("Use or change the selection of the
   stored workbook"), so its numbers, TDocs and acknowledgements are checked again. A plain switch back
   (`useUploadedAgendaSource(true)`) is refused with that advice.

### Reading the workbook (security)

`readUploadedAgendaWorkbook_(bytes)` reads the .xlsx as data with `Utilities.unzip` and regular expressions. Nothing is
evaluated, nothing is fetched and no Drive conversion is done.

| Refused | Why |
|---|---|
| more than 2 MB (before decoding), more than 200 parts, more than 20 MB unpacked, a part over 5 MB, more than 30 sheets, 3,000 rows, 400 items | size and zip bombs |
| a sheet or the shared strings whose tags are not in order: one element opened inside another of the same tag, a start without its end, an end before its start | not well-formed. It would also make the lazy patterns scan quadratically: 80,000 unclosed rows would take minutes. The check walks the tags once, so it is linear |
| `vbaProject.bin`, any `xl/*.bin`, `xl/activeX/`, `xl/embeddings/`, a macro-enabled content type | macros and embedded objects |
| a formula in column A or B | not evaluated: "paste the values" |
| an error cell, a reference to a shared string that does not exist | broken content |
| a number twice, a number without a title, a title over 500 characters | ambiguous agenda |
| a number with more than 4 levels or a part with more than 3 digits (`5.5.1.2.3`) | unsupported nesting: refused, not dropped |
| not a ZIP, no workbook part, no numbered row | not an agenda |

Other handling:

- **External relationships** (hyperlinks, external workbooks) are skipped. They are never followed or stored.
- **Warnings** do not stop the read: a number typed as a number (Excel shows 1.10 as 1.1), a missing parent, rows out
  of order. A number cell is read as Excel shows it, so `2.2999999999999998` reads as 2.3.
- `Utilities.unzip` unpacks before the sizes can be checked. The 2 MB limit on the file bounds this; a failure to
  unpack is caught and refused.
- **Rows without an agenda number** (title rows, notes) are listed as "not used".
- **Every text the page shows is escaped**; the tests check that the page code shows no raw workbook text.

The column layout is A = number, B = title, on any sheet (the first sheet with items by default, for example
`Feuil1`). Roots can be `N.0` or `N`.

### Storage (document properties of the report)

| Property | Content |
|---|---|
| `AGENDA_SOURCE` | `'uploaded'` or `'portal'`; absent: Portal (2.31.0) |
| `UPLOADED_AGENDA` | the index `{ v: 1, gen, n, len, hash, file, selected }` |
| `UPLOADED_AGENDA_<gen>_<i>` | the record in chunks of 2,500 characters (a chunk never splits a surrogate pair) |
| `UPLOADED_AGENDA_SELECTION` | the selection **in effect**: written by a Build from Scratch with the uploaded agenda, removed by one from another source. While it exists it is the report's agenda selector, whatever `AGENDA_SOURCE` says. If it cannot be read, every reader of the agenda selector refuses (never 'all'); Apply removes it and Build from Scratch writes a new one |
| `UPLOADED_AGENDA_OUTSIDE` | the TDocs of the own list the last update or build left out: `{ v: 1, at, total, items (at most 40), tdocs (at most 40) }`. If it cannot be written, the run stops before it changes the report |
| `UPLOADED_AGENDA_BUILT_CLOSING` | the closing numbers `{ aob, close }` the last Build from Scratch with the uploaded agenda wrote (for "pending"); removed by a build from another source |
| `UPLOADED_AGENDA_BACKUP` | the last copy of the report saved in Agenda Source…: `{ v: 1, at, name, url }` (a link is shown only when it is a docs.google.com link) |

The record: `{ v: 1, file: { name, bytes, sha256, sheet, uploadedAt, driveFileId }, items: [[number, title]],
selection: [number], closing: { aob, close }, appliedAt }`. `closing` holds the numbers of the headings the build adds
(null: not added); a record without valid closing numbers cannot be read (fail closed). All items of the sheet are kept, not just the selected ones: a new selection of the
same workbook needs no new upload, and its provenance stays.

A write is a new **generation**: the chunks first, then the index, then the old chunks are deleted. The record is
checked when read: the length, the hash and the shape of every item and of the selection. A record that cannot be read
makes the agenda source **unusable**: build and update are refused before anything changes, and Report Status Summary
says why. The limit is 60,000 characters.

### The build and the update

- **Build from Scratch**: `prepareUploadedAgendaForBuild_()` gives the selected items as the build's **prepared
  items**. This is the same path as the validated agenda.csv: `parseAgendaForReport_(cfg, templateDocId,
  preparedItems)`. The Portal agenda is not read. A saved document reallocation must point into the selection, or the
  build is refused, as for agenda.csv.
- **Every list read**: `getMeetingContext_()` gives the report the selector `{ mode: 'itemList', value: selection in
  effect }` instead of 'all'. Build from Scratch uses the applied selection (`uploadedAgendaBuildSelector_`). `downloadAndGroupTdocs_()` therefore groups only TDocs under selected items. The others are
  recorded in `UPLOADED_AGENDA_OUTSIDE` and named:
  - by the build result;
  - by Update Report Now ("NOT in the report … Add the items in Agenda Source…, or move the TDocs with a document
    reallocation");
  - by Report Status Summary.

  TDocs under no item (the agenda TDoc) are not counted.
- **A reallocation into the selection** places the TDoc there and removes it from the warning (E).
- **The closing headings**: `buildSkeletonWithTdocTables()` numbers "Any other business" and "Close of the session"
  with `uploadedAgendaClosingNumber_()` during a build with an uploaded agenda: the record's `closing`, checked again
  by `prepareUploadedAgendaForBuild_()`. Otherwise the released numbering runs unchanged.
- **3GPP data that is missing or malformed** (O):
  - a TDoc list that cannot be read stops the update and the build before the document changes;
  - agenda items such as "TBD" or "1.7." are named as not in the workbook, never a heading;
  - " 1.7 " is placed under 1.7;
  - a TDoc without an agenda item is not placed, as in 2.31.0 (the agenda TDoc is such a row);
  - a list without its "Agenda item" column is "not checked" in the preview, never "0 outside".

## Integration interface with issue #36 (linked meetings)

The two features meet at three points only:

1. **The report's agenda.** After a build, `PARSED_AGENDA` holds the selected items, as for any agenda source. Issue #36
   reconciles each linked meeting's TDocs against `PARSED_AGENDA` with its own `agendaMap` (`listItem → reportItem |
   'exclude'`). Issue #38 does not change that code.
2. **The lists of linked meetings are read unfiltered** (the 'all' selector of the linked-source read). A linked TDoc
   under an item outside the selection is therefore **skipped by the #36 rules**: never a new heading, named as "TDocs
   of linked meetings were NOT placed", with a "Place under" choice in Linked Meetings…. It is not counted in
   `UPLOADED_AGENDA_OUTSIDE`, which is about the own list only (I).
3. **The preview** checks every list: the own one with the saved reallocations, each linked one with its `agendaMap`.
   A linked item mapped into the selection counts as placed, an excluded one as excluded. The preview also predicts
   the "Documents" heading the build adds when a TDoc is filed under the opening item (87027: the TDoc under 5.0).

**A fix in the #36 code** (hook in `linkedSkippedSummary_()`, helper `linkedSkipStillOpen_()`): a linked TDoc whose
`agendaMap` points to an item the report does not have was skipped correctly, but it was then treated as "mapped since"
and vanished from the build note, Update Report Now and Report Status Summary. It stays named until its map names an
item of the report or excludes it. With an uploaded selection this is the usual case (1.12 → 3.3 when only Audio is
selected). If PR #37 were released without #39, this fix should be ported to it.

**The TDoc-list identity stays independent.** The identity check (`assertTdocListIdentity_`, and
`evaluateTdocListIdentity_` per linked source) is unchanged code. It never reads the uploaded agenda: a swapped list
is refused with an uploaded agenda exactly as without one (F).

**CENTRAL: registration is not supported** (owner review A). This release leaves CENTRAL unchanged. The **deployed
CENTRAL does not know uploaded agendas or linked meetings**: registered, it would update such a report with the 'all'
selector, place every TDoc and create headings outside the selection. So:

- such a report is kept on **its own automatic updates** (🔄 Automatic Updates…), which are supported;
- the Agenda Source… and Linked Meetings… dialogs say that registering with CENTRAL is **not supported**, and Apply /
  Link need the confirmation that the report is not registered and will not be (no "CENTRAL 2.32.0 or later" promise);
- **release gate limitation:** the document mark below is a defence in depth for a future CENTRAL that runs this
  code. It is **not** a guarantee against the deployed CENTRAL (which ignores it) or against a deleted mark. CENTRAL is
  not claimed safe for these reports until a compatible CENTRAL is deployed and verified against its deployed version.

The mark uses the same pattern as issue #36: a named range `SA4_UPLOADED_AGENDA` on the document. A CENTRAL running this
code cannot read the report's properties, so:

- `continuousUpdateForDocument_()` refuses the background run when the mark is there, or when the mark cannot be read
  (fail closed). Nothing runs and `lastRunAt` is not advanced.
- `downloadAndGroupTdocs_()` refuses in background mode as a second line.
- The add-on's Enable Automatic Updates refuses such a report.
- The mark, the background check and the add-on refusal apply while an uploaded agenda is **in effect**: the source is
  'uploaded', or its selection still holds after a switch to the Portal. The add-on also reads the report's properties,
  so it refuses even when the mark is missing.
- Build from Scratch sets the marks (#36 and #38) again **right after it clears the body**, not only at its end. A
  build that stops half-way therefore leaves the marks in place.
- The report's own update and build set the mark again when it is missing and remove a stale one, for example in a
  copy switched to the Portal.
- Residual risk, as for #36: if someone deletes the paragraph that holds the mark by hand, the mark is missing until
  the report's next own run. CENTRAL cannot see the report's properties, so in that window it would update the report
  with 'all'. Status and the dialog show the missing mark.

## Owner decisions (review of 2026-12-04) and how they are met

A. **CENTRAL: an approved restriction.** Linked and uploaded-agenda reports stay on their own automatic updates and are
   never registered with CENTRAL until CENTRAL has a compatible fail-closed implementation that has been verified as
   deployed. The UI says registration is unsupported; the release gate states the limitation (above).
B. **Heading styles accepted as they are** for this minor release: `N.0` and `N.x` Heading 2, `N.x.y` Heading 3. No
   global refactor.
C. **No number of another agenda item, ever.** Implemented as described in the preview and the build above: refused
   until the selection is adjusted or free numbers are chosen; the proposed free numbers keep a single child (5.5.8)
   selectable; the administration blocks when it would collide. Real-build checks for 5.5.8 alone and mixed SWG
   subsets (O).
D. **Build from Scratch: prominent warnings and minutes.** The pending change is shown everywhere; Apply on a built
   report needs the rebuild acknowledgement; the build question names the agenda change and the copy; copy-first via
   Save a copy of this report; updates never renumber or remove minutes (O).
E. **Live test and release gate**: see the live test plan and the release plan below.

Kept from before:

1. **The opening administration is written once**, under the first selected section's opening item. With several
   sections the preview says so.
2. **The workbook stays private:** report properties plus, only when ticked, a private copy in the user's Drive. The
   owner's real workbook is not in the repository; every test fixture is synthetic.

## Independent review

An independent review of the first version (ce34f48) found 5 important and 8 minor issues. All are fixed and tested
(tests, section N):

1. A missing or unreadable selection property made updates fall back to 'all'. Now they are refused; the property is
   validated and is written only by a build.
2. Apply changed the selector of updates at once, so a wider selection created headings in an update. Now the
   selection takes effect at Build from Scratch.
3. The mark was missing between the build's `clear()` and its end. Now it is set again right after the clear.
4. The add-on refusal looked only at the mark. Now it also reads `AGENDA_SOURCE`.
5. Unclosed XML elements made the reader quadratic. Now they are refused, and parts are capped at 5 MB.
6. A record too large to store failed after the mark and the Drive copy. Now it is refused in the preview.
7. On/off: now for ad-hoc reports only, and the argument must be a boolean.
8. Approvals:
   - the diff is against the agenda in use;
   - an agenda.csv needs the override acknowledgement;
   - a list that cannot be read needs an explicit acknowledgement.
9. A failed "outside" write was only logged, so an old summary showed. Now the run stops before any change, and the
   record is bounded.
10. Dialog: a stale sheet name was sent for the stored workbook, and a ticked root with no ticked child meant the whole
    section.
11. The Configure Meeting link showed on main reports. Now it shows on ad-hoc reports only.
12. A number cell with binary noise was refused. Now it reads as Excel shows it.
13. Cost: each preview and Apply reads every TDoc list once. This is accepted and documented.

A second pass verified these fixes and found four gaps. All are fixed and tested in N:

- **A.** An unreadable selection in effect also blocked the build that was its remedy. Now Apply removes it, and the
  build writes a new one.
- **B.** After a switch to the Portal without a rebuild, updates ran with 'all'. Now the selection in effect holds until
  the next Build from Scratch, and so does the mark. That Portal build reads the Portal agenda and every TDoc, then ends
  both. The tests compare it with a Portal build by the PR #37 code.
- **C.** Apply before the first build left updates with 'all'. Now they use the applied selection.
- **D.** The XML check compared counts only, so tags reordered with equal counts passed. Now it checks their order.

What is left: while a selection in effect cannot be read, every reader of the agenda selector refuses. That includes
the mailing list and the revision URLs, not only list reads. This is deliberate: it fails closed, and the status names
the remedy.

A third, focused pass reviewed the owner-review corrections (C, D, A, the linked fix). It found 2 important and 6 minor
issues; all are fixed and tested (O, R1–R5):

1. **Important:** the "Document Reallocations" heading (opening item + 3) was not reserved. A workbook item there could
   be overwritten by the build when the report had a reallocation. Now it is reserved and blocks like the other
   administration.
2. **Important:** a pending retitle, or other closing numbers with the same selection, did not show as pending. Now
   "pending" compares the whole agenda and the closing numbers of the last build.
3. 5.06 passed as free next to 5.6. Now numbers compare as numbers and leading zeros are refused.
4. A natural number over 3 digits per part was stored and then made the record unreadable. Now it needs a choice.
5. Agendas numbered 1, 2, 3 had no suggestion of their closing item. Now they do.
6. The copy check and the Apply confirmation disagreed about when the copy is made. Now both say: after Apply,
   before Build from Scratch; after a switch to the Portal the date of the last copy is shown.
7. Some texts still said the mark "stops CENTRAL". Now they say it is a safeguard the deployed CENTRAL does not read
   (also in the linked-meetings texts).
8. The pending box said attendance and opening details are always kept. Now: when sessions are configured.

The same reviewer then verified the eight fixes with its own probes, including the build and Portal/uploaded
switching sequences: all fixed, no regression and no new important issue. Nothing is pending right after a build; a
build that fails after the document was cleared leaves the report shown as pending (on the safe side).

## Tests

`tests/i38-uploaded-agenda.test.js`, 249 checks, on the real build, update, status and Configure Meeting. The fixtures
are synthetic: `tests/helpers/fake-xlsx.js` writes real .xlsx ZIP bytes with the structure of the shared agenda.

| Section | Covers |
|---|---|
| A | no `AGENDA_SOURCE` and `'portal'` give the PR #37 document and properties byte for byte; the layer comes out cleanly |
| B | the reader: every refusal and warning in the table above, inline strings, entities, several sheets |
| C | Audio only, 6G only, child items, several sections, exclusions, unknown numbers |
| D | the preview equals a real build for six selections (nested headings, child item, two sections, no closing item); the closing numbers of 5.5.8 alone named with their owners |
| E | TDocs outside the selection named by build, update, Update Report Now and status; no new heading; reallocations |
| F | no Portal agenda (readiness, Configure Meeting); the build reads no Portal agenda; identity unchanged |
| G | override of a Portal agenda TDoc; headings unchanged until Build from Scratch; back to the Portal and again |
| H | re-upload: provenance, diff (added, removed, retitled, moved), approval, generations, the private Drive copy |
| I | a linked meeting with its own map against the selected agenda; skipped linked TDocs; both marks |
| J | failed uploads, a stale or foreign token, a Drive copy or a mark that cannot be written, corrupt storage |
| K | CENTRAL background run and add-on registration refused; an unreadable mark; the mark follows the configuration |
| L | chunks with characters outside the BMP, tampering, size limit, an invalid selection |
| N | the independent review:<br>• the selection in effect: before the first build, after a switch to the Portal, and the Portal build that ends it<br>• refusals instead of 'all', and the remedy<br>• the mark after a half-done build; add-on refusal<br>• hostile and reordered XML<br>• size, approvals, a failed record, number cells<br>• Configure Meeting of a main meeting |
| O | the owner review:<br>• C: 5.5.8 alone refused without numbers, then built with 5.7/5.8 exactly as previewed; typed numbers; taken, early, unordered or malformed numbers refused; the token covers the numbers; six mixed or single selections built as previewed with no number of an unselected item; an administration clash blocked; tampered or missing stored numbers refused before the document changes<br>• D: the rebuild acknowledgement; the pending change in status, dialog and Configure Meeting; an update keeps headings and minutes; the Build from Scratch question with the agenda change and the copy (✅/❌); Save a copy of this report and its failure; the Portal switch warned; both dialog scripts parse<br>• A: the dialogs say registration is not supported; no "2.32.0 or later" left<br>• switching Portal → uploaded → Portal → uploaded with builds and updates<br>• 3GPP data: HTTP 503, malformed agenda items, a list without its agenda column<br>• linked maps into and out of the selection; the TDoc mapped outside stays named<br>• R1–R5, the third review: the reallocation heading reserved; numbers compared as numbers; an unstorable natural number; agendas numbered 1, 2, 3; a retitle or new closing numbers shown as pending |
| P | live test B (minutes): the live sequence (1.7 alone built, the whole section pending, 13 TDocs) with a paragraph typed at each of 40 positions under 1.7: Update Report Now keeps it where it stood, COMPLETE; a stage that removes typed text: named, put back where it stood, not COMPLETE, said first by Update Report Now (with the rest of its message); a failing update puts it back; text moved with its section is no loss (also when the repair writes the heading anew: the agenda number decides), the same words under another agenda item are; no stage check after the restore, a second restore keeps the first result; text under a typed sub-heading is not guarded and the log says so; a Portal-agenda report and one with a linked meeting keep typed text; the log never holds the text; when the guard is on, and that the saved document is read again only with MINUTES_GUARD trace |
| M | what changed: the section's functions, the hooks (derived from the code, not from the ledger's own list), the creator changes, escaping in the page |

The ledger layer of `tests/helpers/before-structure-fix.js` (`codeWithoutIssue38`, `creatorWithoutIssue38`) gives back
the PR #37 Code.js and ReportCreator.js exactly. Every older layer takes it out first, so the existing T-2026.10.x
comparisons still hold.

The marks fixture of `tests/i36-linked-meetings.test.js` now counts a range without an element as gone. In Google
Docs a named range always holds an element; the fake body right after a clear is empty, which a real body never is.

Full suite: **146 passed, 0 failed** (with the minutes guard).

## Live test B: typed minutes lost after Update Report Now (2026-12-04)

**What happened.** In the disposable 87022 report (1.7 alone built, the whole Audio section applied and pending), a
paragraph "MINUTES TEST 1" typed under 1.7 outside the TDoc tables was gone after an Update Report Now that reported
COMPLETE (13 existing TDocs, nothing added, no structural change). An earlier probe in the same report had also gone.
The owner's report (PR #39, comment 7412058878) is a release blocker.

**What was checked.**

- Every stage of the update and every operation of Code.js that removes or rewrites body elements (removeFromParent,
  removeChild, the ad-hoc renderers, body.clear, the Docs API deletes after the save). Each one either removes empty
  paragraphs only, rewrites its own generated block (opening, attendance, meeting information, Disposition Summary,
  Undisposed Documents), writes inside table cells, or did not run in this update (moved: 0, nothing to repair). Against
  T-2026.10.36, 2.32.0 adds no body write except the named-range marks, which never delete.
- The harness with the live data (the post-138 workbook, the 13 TDoc rows of 87022, the same selections, the same
  pending state) and a paragraph typed at each of 40 positions under 1.7: always kept.
- An independent review of the update path came to the same result and ranked as most likely that the script never
  saw the paragraph (typed in Suggesting mode, or not yet saved by the editor when the menu ran: Ctrl+F searches the
  browser's copy), then a change from outside the script (another tab or editor, or a copy confused with the report).
- The document cannot be read from the tooling here (Drive export 403, the Docs API is off in clasp's project), so the
  report before and after the update could not be compared directly.

**Root cause: not established.** No step of the update is known to remove such a paragraph. The live preservation
test (docs/ISSUE38_LIVE_TEST.md, B2) decides between "the script removed it" and "the script never saw it".

**The correction: the minutes guard** (ISSUE 38 section, "MINUTES GUARD"):

- At the start of an update it records the paragraphs typed in agenda item sections (numbered headings) that hold
  TDoc tables, each with a copy. The Disposition Summary and the generated blocks under unnumbered headings (session
  administration, meeting information, attendance) are left out; the guard calls no finder of those features. Text under
  an unnumbered heading inside an agenda item (a sub-heading typed by the minute taker) is not guarded either: the log
  counts it ("Not guarded: N paragraph(s) under unnumbered headings"; generated blocks count there too), and apart
  from that the text under agenda items without a TDoc table ("… under agenda items without a TDoc table"). The log says how many, under which heading numbers: a paragraph the script never
  saw is not counted. This is the evidence the live test needs.
- After every timed stage it checks that each recorded paragraph is still in the document and names the stage that
  removed one.
- Before the save it puts a removed paragraph back where it stood (after the element it followed), unless its text is
  elsewhere under the same agenda number (a section the structure repair moved keeps its number, even when its heading
  is written anew: moved, not lost); the same words under another agenda item do not count. A failing update does the same; the restore runs once per update. After it
  the document is saved and closed, so the stages after the save are not checked element by element. The guard never
  fails an update: an error in its end check is logged, and what it found so far stays in the result.
- Only with `MINUTES_GUARD` set to 'trace' (a diagnosis): after the save and the Docs API steps it opens the saved
  document again and says which recorded text is missing (read only: nothing is written then; the text may have been
  changed by hand meanwhile). Otherwise an update still reads its report once.
- An update that removed typed text never logs COMPLETE, and Update Report Now says first what was removed, by which
  stage, and that it was put back, then whatever else it has to say.
- The log never holds typed text: a length and a heading number only.

**Scope and cost (owner decision).** The guard is on in ad-hoc reports and off in main reports: a main report's update
has a fixed budget of DocumentApp calls (tests pin it: an unchanged update at most 50 calls more than T-2026.10.31), and
the guard reads every body child once (about three calls each) and checks the recorded paragraphs after each stage
(capped at 200, all at the end; at most 1000 recorded). The document property `MINUTES_GUARD` ('on' / 'off' / 'trace') turns it
on or off for one report; 'trace' adds the read of the saved document.

## Live test plan (disposable report only)

The step-by-step runbook, with the expected results, is **docs/ISSUE38_LIVE_TEST.md**. It uses Portal meetings 87022
(Audio) and 87027 (6G), checked again on 2026-12-04, and a disposable template copy only. A local dry run with the same
data (the post-138 workbook read locally and the real TDoc rows of both lists, through the real code of this branch)
gave the expected results listed there.

## Release plan and gate

Released together with issue #36 as T-2026.10.37, following the plan of docs/ISSUE36_LINKED_MEETINGS.md. It needs a
separate owner GO; existing reports are not upgraded and T-2026.10.36 stays as it is. The gate:

- the disposable live test of docs/ISSUE38_LIVE_TEST.md passed (owner, in the Docs UI);
- **CENTRAL limitation stated in the release notes**: registering a linked or uploaded-agenda report with CENTRAL is not
  supported; the mark is a safeguard, not a guarantee;
- **not claimed**: the cross-year two-meeting flow (2026 → 2027) is **not** proven end to end. It stays pending until
  87023 or 87028 lists real TDocs and the linked test has run. T-2026.10.37 must not be announced as cross-year E2E
  proven before that.
