# Issue #38: disposable live test (87022 Audio, 87027 6G)

For the owner, in the Google Docs UI. This test runs on a **disposable template copy only**. It covers the T-2026.10.37
candidate of PR #37 and PR #39 together.

Do not touch the production Master Template (T-2026.10.36), any production report or any completed report. Do not
register the test reports with the CENTRAL add-on. Nothing here is a release step.

## The meetings (Portal, checked 2026-12-04)

| Meeting | Portal name | TDoc list on 2026-12-04 | Agenda TDoc |
|---|---|---|---|
| 87022 | 3GPPSA4-e (AH) Audio SWG post 138/1 | 13 TDocs, all under **1.7** (S4aA260218–S4aA260230; S4aA260221 revised) | none |
| 87027 | 3GPPSA4-(AH) on FS_6G_MED-1 | 5 TDocs: S4aP260183 under **5.0**; S4aP260184–187 under **5.5.7** (reserved) | none |
| 87023, 87028 | the 2027 meetings of both series | 0 TDocs | — |

Notes:

- On 2026-12-03 the 87027 TDocs were under 5.0 and **5.5.8**; they are now under **5.5.7**. Check the lists again on the
  day of the test (`https://portal.3gpp.org/ngppapp/GenerateDocumentList.aspx?meetingId=87022`, and 87027). If an item
  moves again, use the item the list shows.
- The agenda is the post-138 workbook ("SA4-e (AH) xxx SWG post 138.xlsx", sheet Feuil1). It has the Audio items
  1.0–1.9, the 6G items 5.0–5.7 and 5.5.1–5.5.14. Each section ends with its own "Close of the session" (1.9, 5.7).
  The workbook stays on your computer and in the test reports; it is not in the repository.

## Before

1. Make a disposable template copy with the candidate, as for T-2026.10.36 (deploy script `--target copy`). The
   Master Template stays on T-2026.10.36.
2. From the copy, run **Create New SA4 Report** twice, once for 87022 and once for 87027. Name the reports
   `DISPOSABLE T-2026.10.37 87022` and `DISPOSABLE T-2026.10.37 87027`. The creation dialog says "not found yet --
   once the report is created, Agenda Source… (🗓 menu) can use an uploaded Excel agenda".
3. Do not enable the CENTRAL add-on for these reports. The report's own Automatic Updates may be used.

## A. 87022, item 1.7 only (a single item; the closing numbers)

1. 🗓 Sessions and Attendance › **Agenda Source…** → choose the workbook → **Read the workbook**. Expected:
   - the five SWG sections with nested 5.5.x;
   - row 1 listed as "not used";
   - no warning.
2. Tick **1.7** only → **Preview the report agenda**. Expected:
   - the headings:
     - 1.0;
     - the administration 1.0.1 / 1.0.2 / 1.0.5 with 1.0.5.1–1.0.5.4;
     - 1.7;
     - then "1.8 Any other business" and "1.9 Close of the session", each marked **⛔ number taken**.
   - the red box says that 1.8 is "Other Rel-20 matters including TEI" and 1.9 is "Close of the session" in the
     workbook (not selected). It offers **select 1.9 Close of the session**, or the free numbers **1.10 / 1.11**.
   - TDoc lists: 13 TDocs, 13 in the selection, none outside.
   - **Apply is not possible yet** (no Apply button).
3. **Negative test:** type `1.8` for Any other business → **Preview with these numbers**. Expected: refused with
   `"Any other business" cannot be 1.8: 1.8 is "1.8 Other Rel-20 matters including TEI" in the workbook (not
   selected).`
4. Keep the proposed **1.10 / 1.11** → Preview with these numbers. The headings now end with 1.10 / 1.11 and the Apply
   button appears.
5. Tick the CENTRAL confirmation, which says that registration is **not supported**. Also tick the override if
   asked. Then **Use this agenda**.
6. **Build Report from Scratch.** Expected: the report has exactly the previewed headings, and all 13 TDocs are under
   1.7.
7. **Update Report Now.** Expected: no heading added, renamed or renumbered; no TDoc named as "NOT in the report".

## B. 87022, the agenda changes after minutes were typed (pending, copy-first)

1. Type a line of minutes under 1.7, e.g. "MINUTES TEST 1".
2. Agenda Source… → **Use or change the selection of the stored workbook** → tick the whole **Audio** section → Preview.
   Expected:
   - no closing numbers to choose (1.9 is selected);
   - the changes against the agenda in use;
   - the red box "I understand: this agenda takes effect only at Build from Scratch… I will save a copy of the report … after this Apply and before Build from Scratch…".
3. Without that box ticked, Apply is refused. Expected: "This report is built: the new agenda takes effect only at
   Build from Scratch, which replaces the whole document…". Tick it and apply. Expected: the message says **PENDING**.
4. Expected in three places:
   - Report Status Summary: "⚠ UPLOADED AGENDA: an agenda change is pending…";
   - the dialog: the red "Agenda change pending" box;
   - Configure Meeting: "PENDING: …".
5. **Update Report Now.** Expected: the headings are as before; "MINUTES TEST 1" is still there.
6. **Build Report from Scratch → answer No.** Expected: the question starts with "⚠️ AGENDA CHANGE: this build writes
   the uploaded agenda …". It lists the new headings, says that minutes typed under ANY heading are removed, and shows
   "❌ No copy of the report was saved after the agenda was applied…".
7. Agenda Source… → **Save a copy of this report**. Expected: a copy "… (copy before agenda change <date> UTC)" in the
   report's folder, linked in the dialog, and "MINUTES TEST 1" is in the copy.
8. Build Report from Scratch again. Expected: the question now shows "✅ A copy of the report was saved at …". Answer
   Yes. Expected: the Audio headings 1.0–1.9 with the administration under 1.1/1.2; all 13 TDocs under 1.7; the minutes
   line is gone from the report and kept in the copy.

## B2. 87022, minutes preservation with the minutes guard (release blocker, 2026-12-04)

Live test B lost "MINUTES TEST 1" after Update Report Now. Run this on a **new** disposable report, made from the
template copy after the candidate with the minutes guard was pushed to it. Leave the first 87022 report as it is.

1. Reload the template copy. About / Template Release Info: T-2026.10.37 / 2.32.0 at the new commit.
2. Create New SA4 Report for 87022. Rename it at once `DISPOSABLE T-2026.10.37 87022 B2`. Finish Report Setup.
3. Agenda Source… → the workbook → **1.7** only → 1.10 / 1.11 → confirmations → Use this agenda. Build Report from
   Scratch; rename it back to `DISPOSABLE T-2026.10.37 87022 B2`. Update Report Now once.
4. Agenda Source… → the whole **Audio** section → Preview → tick the rebuild box → Use this agenda (PENDING).
5. Check the editing mode (top right): **Editing**, not Suggesting. Under 1.7, click the empty line below the first TDoc
   table and type `MINUTES TEST 1`. Wait until the title bar says the document is saved (about 10 s).
6. **Update Report Now.** Then:
   - is `MINUTES TEST 1` still there?
   - Extensions › Apps Script › Executions → the last updateReportNow → copy the lines that start with
     `Minutes guard:` and the last `===` line.
7. Only if step 6 kept it: switch to **Suggesting**, type `MINUTES TEST 2` on the next empty line under 1.7, switch
   back to Editing, wait, Update Report Now, and report the same lines. (This checks the Suggesting-mode explanation.)

How to read it:

- `Minutes guard: 1 typed paragraph(s) … (under 1.7)` and `=== COMPLETE ===`, text there: preserved (pass).
- `Minutes guard: 0 typed paragraph(s)` while the text was on screen: the script never saw it (editor not saved, or a
  suggestion); the update did not remove it.
- `TYPED TEXT REMOVED by <stage>` and `=== NOT COMPLETE …`: the stage that removed it; the guard put it back. Send the
  lines: this names the defect.
- `Minutes guard: 1 typed paragraph(s)` and `=== COMPLETE ===`, but the text is gone: it went after the save (the Docs
  API steps: status dropdowns, Goes to Plenary) or outside the script. Send the lines; the next diagnosis is a run with
  the document property `MINUTES_GUARD` = `trace`, which reads the saved document again.

## C. 87027, item 5.5.7 only (a nested child; the "Documents" heading)

1. Agenda Source… → the workbook → tick **5.5.7** only → Preview. Expected:
   - the headings, in order:
     - 5.0;
     - 5.0.1 Opening of the session;
     - 5.0.2 Registration of Documents;
     - **5.0.4 Documents**, for S4aP260183 under 5.0;
     - 5.0.5 with 5.0.5.1–5.0.5.4;
     - 5.5;
     - 5.5.7;
     - the closing headings at 5.5.8 / 5.5.9, **⛔ number taken** (key issues 8 and 9).
   - the box offers **5.7 Close of the session** or the free numbers **5.8 / 5.9**;
   - TDoc list: 5 TDocs, 5 in the selection.
2. Use 5.8 / 5.9 → Preview with these numbers → confirmations → **Use this agenda**.
3. Build Report from Scratch, then Update Report Now. Expected:
   - S4aP260183 under 5.0.4 Documents;
   - S4aP260184–187 under 5.5.7;
   - the report ends with 5.8 Any other business and 5.9 Close of the session;
   - no other key issue heading.

## D. 87027, switching back to the Portal agenda; a failed list (negative)

1. Agenda Source… → **Use the Portal agenda again**. Expected:
   - the dialog shows "Agenda change pending" ("The Portal agenda is chosen, but …");
   - Report Status Summary: "the report keeps the uploaded agenda it was built with until the next Build from Scratch".
2. Update Report Now. Expected: the headings are unchanged and the report keeps the 5.5.7 selection.
3. Build Report from Scratch. Expected: the question warns "this build returns to the Portal agenda". 87027 has no
   Portal agenda, so after Yes the build is refused before anything changes: "Cannot build report yet. • Discover or
   select the agenda document." Then switch back: Use or change the selection of the stored workbook → 5.5.7 →
   5.8 / 5.9 → apply (the report is built, so the rebuild box is needed; no Build from Scratch is needed afterwards if
   nothing changed).
4. **Failed Portal list (negative test):**
   - In Configure Meeting, change the TDoc list URL to the list of 87028 (empty) and save.
   - Update Report Now. Expected: refused before the document changes: "The TDoc list was not used: it could not be
     shown to be the list of this meeting (it has no TDoc)". With the list of another meeting that has TDocs, the
     reason is "it has no row for S4aP260183 …".
   - Restore the URL. Update Report Now. Expected: it runs, and nothing changed.

   If Configure Meeting does not let you change the URL, skip this step and note it. The synthetic tests cover HTTP 503
   and swapped lists. The same refusals ran locally on 2026-12-04.

## E. CENTRAL (do not register)

In Agenda Source…, check that the confirmation says: registering with the CENTRAL add-on is **not supported**. In
Linked Meetings…, check that it says the same for linked meetings. Do not try Enable Automatic Updates of the CENTRAL
add-on: the deployed CENTRAL does not know these reports.

## What to send back

For each of A–D:

- pass or fail;
- the text of any unexpected message;
- for C: the headings and the place of the five TDocs.

The Execution log of a failed step (Extensions › Apps Script › Executions) helps.

## Pending, not part of this test

The cross-year flow with two meetings (87022 + 87023, or 87027 + 87028) is pending. Both 2027 lists are empty on
2026-12-04, so the linked meeting cannot be previewed or linked. It runs once one of them lists TDocs, with the plan of
docs/ISSUE36_LINKED_MEETINGS.md. Until then T-2026.10.37 is not cross-year E2E proven.

## Local dry run (2026-12-04)

The same selections ran locally through the real code of this branch: the post-138 workbook (read locally) and the real
TDoc rows of 87022 and 87027 in the test harness. Results:

- 1.7 only: the closing numbers clash with 1.8 / 1.9; proposed 1.10 / 1.11. Built exactly as previewed; 13 TDocs under
  1.7.
- the Audio section: nothing generated (1.9 is the section's close). Built as previewed.
- 5.5.7 only: the closing numbers clash with 5.5.8 / 5.5.9; proposed 5.8 / 5.9. 5.0.4 Documents is predicted and
  built; S4aP260183 is under it and the four others under 5.5.7.
- the 6G section: nothing generated. Built as previewed.
