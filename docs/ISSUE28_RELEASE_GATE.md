# Issue #28 — release gate for PRs #29, #30 and #31 (2026-12-02)

Prepared under the owner directive of 2026-12-02 (issue #28): complete the three PRs with a bounded release gate,
no further full integration loop. **Nothing is merged or deployed by this document.** Production: the five SA4#138
reports run T-2026.10.33 (`b7299c1`); the master template runs T-2026.10.30.

## The candidates

| PR | Phase | Candidate | Product code at | Code since the last real-document run |
|---|---|---|---|---|
| #29 | A: titles from the TDoc list, Heading 2 class lines (opt-in), bounded updates | 2.28.0 | `416875b` | unchanged |
| #30 | B: a revision's decision recorded before 3GU registers it | 2.29.0 | `e12c7f7` | two messages reworded (below) |
| #31 | C: AHG sessions by reservation + 6 h (opt-in), carry-forward (opt-in), plenary agenda sources, Meeting Control | 2.30.0 | `e7fef52` (= `9f90e23` + B's rewording) | unchanged |

The branches are stacked A ← B ← C on `21e0b8e` (T-2026.10.34 / 2.27.2, "handed to the plenary"), which was
dry-run only and never deployed: **merging and deploying #29 also deploys T-2026.10.34's change.**

## Frozen source data and the comparison method

- **Fixture.** `tests/fixtures/tdoc-list-60780/`: the SA4#138 TDoc list of 2026-12-01 (meeting 60780), unchanged,
  SHA-256 `1f578eec…`; every focused test refuses to run on another file. The real AHG lists of meeting 86178
  (`tests/fixtures/tdoc-list-86178/`) are pinned the same way by the C test.
- **Live guards unchanged.** The report's own identity checks (meeting ID, list address and its `www.3gpp.org/ftp/`
  fallback, anchor or agenda TDoc) run on the fixtures as in production; the list of another meeting is refused with
  nothing written. Changed external data is never blessed silently: a different file fails the SHA check.
- **Comparison.** A deterministic dump of the fake document (and its Docs API form and stored state) before and after;
  "identical" means byte for byte. Expected differences are named per scenario (a title, three class lines, previewed
  Session cells). On the real copy (runs 3–5) the integration kit compared Docs REST fingerprints, s5 as historical
  baseline with the one explained difference of 2026-12-01 (docs/ISSUE28_INTEGRATION_TEST.md).

## Evidence and coverage matrix

PASSED = shown; FAILED = a defect seen; NOT TESTED = no evidence; EXTERNAL/BASELINE BLOCKED = a real-document test that
did not reach the candidate for reasons outside its code.

### #29 — phase A (2.28.0)

| Item | Result | Evidence |
|---|---|---|
| Unit and fixture tests | PASSED | `i28a-titles-headings-perf` 86, `i28a-update-journal` 62 checks |
| Focused tests on the real SA4#138 list (MBS report, 70 real TDocs, real Build and update) | PASSED | `i28a-focused-60780` 42 checks: identity guards; second update changes nothing; a changed title written once, typed rows kept; Heading 2 on/off (only the three class lines; off restores the default exactly); budgeted partial updates converge to the uninterrupted document |
| Real document: anchored updates on the SA4#138 6G copy (140 TDoc tables) | PASSED | final run 3, 2026-12-02: 80.5 / 80.2 / 67.3 s, none at the limit; a stopped update found and repaired; update 3 identical to update 2; no TDoc table, Status, Disposition, link or heading changed |
| Real document: "identical to s5" | EXTERNAL/BASELINE BLOCKED | the 3GPP list changed on 2026-12-01; update 2 emptied Undisposed Documents (code byte-identical in T-2026.10.33) |
| Real document: Heading 2, title change, rollback | NOT TESTED | fake document only (above) |
| Rollback to T-2026.10.33, Heading 2 off | PASSED | focused test 5 and test F: clean, typed rows kept, upgrade back stable |
| Rollback to T-2026.10.33, Heading 2 **on** | FAILED by design | the first older update duplicates the summary; upgrading back does not repair it. Prevented by the rollback precondition below (docs/ISSUE28_PHASE_A.md § Rollback) |

### #30 — phase B (2.29.0)

| Item | Result | Evidence |
|---|---|---|
| Unit and fixture tests | PASSED | `i28b-provisional-revisions` 68 checks |
| Focused tests on the real SA4#138 list (6G, MBS, Liaison reports; real pairs) | PASSED | `i28b-focused-60780` 56 checks: waiting; transfer exactly once; conflicts (decided before the transfer; two real revisions of S4-262144); cancel and undo; several pairs and a chain with Goes to Plenary; never registered → information in Close Report; rollback to phase A and T-2026.10.33 (records ignored, nothing damaged) |
| Who recorded or closed a record | best effort | without the `userinfo.email` scope it is normally `dialog` in production; the tests stub an e-mail |
| Two misleading messages | FIXED (wording only; outcomes were safe) | a revision under another agenda item was "not registered yet"; a revision decided before the transfer was "decided by hand" (docs/ISSUE28_PHASE_B.md, last section) |
| No record: nothing more read or written | PASSED | test G |
| Real document | EXTERNAL/BASELINE BLOCKED | the real-document runs never reached stage B (runs 3–5: list change, a kit defect, network errors) |
| Revision Expected dialog (UI) | NOT TESTED | needs the Google Docs editor |

### #31 — phase C (2.30.0)

| Item | Result | Evidence |
|---|---|---|
| Unit and fixture tests | PASSED | `i28c-sessions-agenda` 98 checks |
| Focused tests on real lists | PASSED | `i28c-focused-60780` 53 checks: all real reservation dates parse (616 + 116); the end + 6 h cut-off to the second across the 25 Oct clock change and for Calgary (ABT, UTC-6); the real AHG report (116 TDocs): rule switch only after a preview, switching back restores the document; carry-forward on/off; Meeting Control on SA4#138 MBS with the real plenary folders (one Docs API read, nothing written) and on the AHG report (nothing fetched); rollback to phase B and T-2026.10.33 |
| Meeting Control on a real AHG copy | PASSED | 2026-11-26: 281 s → 64 s / 48 s |
| Previews on the live 86178 list | PASSED | 2026-11-25 runner validation |
| Real document: session rule, carry-forward, Meeting Control on a main report | NOT TESTED | fixtures only |
| Meeting Control dialog (UI) | NOT TESTED | needs the Google Docs editor |

### All three

| Item | Result |
|---|---|
| Full suites | A 135, B 137, C 143 test files: all pass (2026-12-02) |
| Main2 restoration | PASSED: original T-2026.10.33 script byte-identical (read-back of 2026-12-02 09:41 UTC), runner removed (0 triggers, 0 properties); the document content after the last runner snapshot (09:29 UTC, s5 + the explained Undisposed difference) is not re-verified — no step wrote to it afterwards |
| Production reports, master template, CENTRAL, Legacy | untouched |

## Release order and gates (each needs the owner's explicit approval)

1. Merge #29, then #30, then #31 (in this order; each PR's base is the one before).
2. Build the release bundle from the clean merged commit; dry run against each target's last read-back, as
   docs/ROLLOUT_T-2026.10.34.md. Allowed files: `Code.js`, `Release.js`, `template/ReportCreator.js` (phases A, B and C each
   add a menu item); each report's `appsscript.json` stays.
3. Pilot on one disposable copy, then one report (Video, as before), then the others one at a time with a named version
   "before T-2026.10.3x" and "nobody editing". The master template is a separate gate.
4. After deployment the opt-in features stay off until a rapporteur switches them on: Heading 2
   (`DISPOSITION_CLASS_HEADINGS`), the AHG session rule (`ADHOC_SESSION_RULE=reservation-6h`), carry-forward
   (`ADHOC_CARRY_FORWARD_MODE=on`). Title sync lists titles changed before deployment for a one-time review.

## Rollback

- **Code:** push the report's T-2026.10.33 read-back (`--rollback` of the deploy script), byte for byte.
- **Precondition, phase A:** in a report where Heading 2 class lines were switched on, first remove
  `DISPOSITION_CLASS_HEADINGS` and run updates with the new release (or *Update Disposition Summary*) until the three
  class lines show as bold Normal -- one update can defer the summary under its time budget; only then push the older code. Without it the
  summary is duplicated (reproduced on the real list, focused test 5).
- **Phase B:** records (`PROVREV_*`) are ignored by older code; decisions already transferred stay (they are ordinary
  Status values). **First list the records that are pending, in conflict or waiting for an undo** (Revision Expected…):
  older code neither transfers them nor blocks Close Report on them, and never carries out a pending undo; set those
  revisions by hand.
- **Phase C:** the session and carry-forward settings are ignored by older code; the Session cells revert to the upload
  rule on the next older update. Nothing to prepare.

## Unresolved risks

1. Real Google Docs editor behaviour (dialogs, rendering of Heading 2, dropdown chips under concurrent edits) is not
   validated for any phase; B and C have no real-document run.
2. A report without a TDoc-list anchor pays a one-time scan of all TDoc tables (80–305 s measured) on its first update;
   production reports have their anchor. Improvement candidate (not in these PRs): take the TDoc numbers from the
   update's Docs API read.
3. Under the reservation rule, a withdrawn TDoc that was never uploaded gets the session of its reservation (real:
   S4aP260099, 172, 174 → A02), consistent with the rule; "–" may be preferred.
4. The real-document runs were stopped by external causes (list change, network); the kit is kept but no further full
   loop is planned.

## The one owner decision

Accept the fixture-based evidence on real lists for phases B and C, with the opt-in defaults and the guarded pilot of
step 3 as their first real-document validation — instead of another full integration loop on a copy.
