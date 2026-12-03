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

The Portal TDoc lists of these meetings already use this numbering (87022: items 1.7; 87027: items 5.0 and 5.5.8). No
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
   - **Numbering conflicts**, as warnings:
     - a heading the build adds whose number the workbook gives to an unselected item (for example, "5.5.9 Any other
       business" when only 5.5.8 is chosen);
     - two headings with one number;
     - several sections, whose opening administration the build writes once.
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
   | `override` | the Portal has an agenda, an agenda TDoc or a validated agenda.csv: the upload replaces it as the report's agenda |
   | `unchecked` | a TDoc list could not be read, so its TDocs were not checked against the selection |
   | `background` | always: CENTRAL either does not update this report or runs 2.32.0 or later |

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
   - Report Status Summary and the dialog say that a selection is pending.

   An update never renames, moves or removes a heading, and never creates a heading for an item outside the selection
   in effect.
6. **Use the Portal agenda again** keeps the stored workbook and sets `AGENDA_SOURCE = 'portal'`. Until the next Build
   from Scratch the report keeps the uploaded agenda it was built with: the same selector, the same mark, and the same
   "outside" warning. That Build from Scratch reads the Portal agenda and every TDoc, then ends the selection and the
   mark. **Use the stored uploaded agenda
   again** (ad-hoc reports only) sets the mark first.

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

The record: `{ v: 1, file: { name, bytes, sha256, sheet, uploadedAt, driveFileId }, items: [[number, title]],
selection: [number], appliedAt }`. All items of the sheet are kept, not just the selected ones: a new selection of the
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
   A linked item mapped into the selection counts as placed, an excluded one as excluded.

**The TDoc-list identity stays independent.** The identity check (`assertTdocListIdentity_`, and
`evaluateTdocListIdentity_` per linked source) is unchanged code. It never reads the uploaded agenda: a swapped list
is refused with an uploaded agenda exactly as without one (F).

**CENTRAL** uses the same pattern as issue #36: a named range `SA4_UPLOADED_AGENDA` on the document. CENTRAL cannot
read the report's properties, so:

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

## Decisions for the owner

1. **CENTRAL must run 2.32.0 or later before an uploaded-agenda report is registered with it.** An older CENTRAL
   cannot see the mark and would update such a report with the 'all' selector. That run would place every TDoc and
   create headings for items outside the selection. The Apply dialog asks for an explicit confirmation of this. This is
   the same decision as for issue #36 and can be taken once for both.
2. **Heading styles are unchanged:** one dot is Heading 2 (`1.0` and `1.3` alike), more dots are Heading 3 (5.5.x). The
   preview shows exactly this. A different style for `N.0` would change the build for every agenda source.
3. **Numbering conflicts are warned, not refused.** The appended AOB/Close of a selection without a closing item take
   the next number. This can collide with the workbook (5.5.9). The same AOB/Close numbering is in the 2.31.0 build
   for any agenda, and the preview names the conflict. Selecting the section's closing item avoids it.
4. **The opening administration is written once**, under the first selected section's opening item. With several
   sections the preview says so.
5. **The workbook stays private:** report properties plus, only when ticked, a private copy in the user's Drive. The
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

## Tests

`tests/i38-uploaded-agenda.test.js`, 174 checks, on the real build, update, status and Configure Meeting. The fixtures
are synthetic: `tests/helpers/fake-xlsx.js` writes real .xlsx ZIP bytes with the structure of the shared agenda.

| Section | Covers |
|---|---|
| A | no `AGENDA_SOURCE` and `'portal'` give the PR #37 document and properties byte for byte; the layer comes out cleanly |
| B | the reader: every refusal and warning in the table above, inline strings, entities, several sheets |
| C | Audio only, 6G only, child items, several sections, exclusions, unknown numbers |
| D | the preview equals a real build for six selections (nested headings, child item, two sections, no closing item); conflict warnings |
| E | TDocs outside the selection named by build, update, Update Report Now and status; no new heading; reallocations |
| F | no Portal agenda (readiness, Configure Meeting); the build reads no Portal agenda; identity unchanged |
| G | override of a Portal agenda TDoc; headings unchanged until Build from Scratch; back to the Portal and again |
| H | re-upload: provenance, diff (added, removed, retitled, moved), approval, generations, the private Drive copy |
| I | a linked meeting with its own map against the selected agenda; skipped linked TDocs; both marks |
| J | failed uploads, a stale or foreign token, a Drive copy or a mark that cannot be written, corrupt storage |
| K | CENTRAL background run and add-on registration refused; an unreadable mark; the mark follows the configuration |
| L | chunks with characters outside the BMP, tampering, size limit, an invalid selection |
| N | the independent review:<br>• the selection in effect: before the first build, after a switch to the Portal, and the Portal build that ends it<br>• refusals instead of 'all', and the remedy<br>• the mark after a half-done build; add-on refusal<br>• hostile and reordered XML<br>• size, approvals, a failed record, number cells<br>• Configure Meeting of a main meeting |
| M | what changed: the section's functions, the hooks, the creator changes, escaping in the page |

The ledger layer of `tests/helpers/before-structure-fix.js` (`codeWithoutIssue38`, `creatorWithoutIssue38`) gives back
the PR #37 Code.js and ReportCreator.js exactly. Every older layer takes it out first, so the existing T-2026.10.x
comparisons still hold.

The marks fixture of `tests/i36-linked-meetings.test.js` now counts a range without an element as gone. In Google
Docs a named range always holds an element; the fake body right after a clear is empty, which a real body never is.

Full suite: 146 of 146 test files pass.

## Live test plan (disposable report only)

1. A disposable template copy with the T-2026.10.37 candidate, as in docs/ISSUE36_LINKED_MEETINGS.md.
2. Create New SA4 Report for **87022** (Audio post 138/1: items 1.7, no agenda TDoc). The creation hint names Agenda
   Source….
3. Agenda Source… → the owner's workbook → Audio section → Preview. Check:
   - the headings;
   - 10 TDocs, all under 1.7;
   - no conflict;
   - titles match.

   Then Apply.
4. Build from Scratch, then Update Report Now: the TDocs under 1.7, no other heading.
5. The same for **87027** (6G): items 5.0 and 5.5.8, a 6G-only selection with the nested items.
6. A negative test: tick only 1.3 and check that the 1.7 TDocs are named as not in the report.
7. Once 87023 or 87028 lists TDocs: link it (issue #36) and update.

## Release plan

Released together with issue #36 as T-2026.10.37, following the plan of docs/ISSUE36_LINKED_MEETINGS.md. It needs a
separate owner GO. Existing reports are not upgraded.
