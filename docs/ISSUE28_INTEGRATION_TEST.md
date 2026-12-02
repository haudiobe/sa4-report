# Issue #28: integration test on disposable copies

Test tooling only. Nothing here is part of a release bundle.

## Copies

- **main2**: the clean copy of the 6G Media SA4#138 report (2026-11-25 16:18 UTC). It runs T-2026.10.33. Its bound script was registered on 2026-11-26 after a read-only first read: bound to this document, only its HEAD deployment, no versions, every file equal to the production T-2026.10.33 bundle.
- **main**: the first copy of the same report. Retired: updates killed at the 6-minute limit left a TDoc table twice in it. The tooling refuses it, and it is kept as evidence.
- **ahg**: a copy of the Legacy 6G AH report. It runs T-2026.10.19.

Both are private Google Docs named `DISPOSABLE …`. This repository is public, so the tooling knows the copies and the protected reports only by the SHA-256 digest of their IDs.

## Tools

| File | What it does |
|---|---|
| `tools/integration-test/push-issue28-copy.mjs` | Pushes one stage into a copy's bound script. Dry run by default; `--write` pushes. |
| `tools/integration-test/issue28-copy-rules.js` | The push tool's rules: digests, pins, compare-and-swap, stage files. Tested by `tests/issue28-copy-rules.test.js`. |
| `tools/integration-test/Issue28Check.js` | Editor-side functions. The Run button takes no arguments, so use `it28Preflight`, `it28Snap` (numbered snapshots s1, s2, … each compared with the previous one and with s1), `it28Snapshots`, `it28TimedUpdate` and `it28Candidates`. `it28Fingerprint(label)` and `it28Compare(a, b)` need arguments. Pinned by digest (`CHECK_SHA`). Tested by `tests/issue28-integration-check.test.js`. |

```
node tools/integration-test/push-issue28-copy.mjs --target main|ahg --script <Script ID> --stage <stage> [--write]
```

## Stages

| Stage | What is pushed |
|---|---|
| `base` | The copy's own script as first seen, plus `Issue28Check.js`. Report code is unchanged. |
| `t33` | The T-2026.10.33 code (b7299c1) and the production Release.js, plus `Issue28Check.js`. |
| `A`, `B`, `C` | The phase code at its pinned commit (A 03d7aa4, B 8e2d0f5, C 1ea0c06), plus `Issue28Check.js`. Release.js is marked "NOT RELEASED". |
| `original` | The copy's own script exactly as first seen, without `Issue28Check.js`. |

The sequence is:

- **main:** base → A → B → C → t33 → original
- **ahg:** base → t33 → A → B → C → t33 → original

## Safeguards

Each safeguard refuses before anything is written.

1. **Identity.**
   - The script must be the target copy's bound script, and its parent must be the target copy (checked by digest).
   - The parent must be named `DISPOSABLE` and must not be in the trash.
   - Neither may be the master template, one of the five SA4#138 reports, the Legacy 6G AH report, or the Legacy or CENTRAL project. Legacy and CENTRAL are checked by the digests in `tools/template-release.js`.
2. **Pinned original.**
   - On first sight, every file of the copy's script must equal the pinned original digest. The script is then saved to `dist/integration-test/i28-copies/<target>/original/`, which Git ignores.
   - On every later run, the saved original is checked against the pins again.
3. **Compare-and-swap.**
   - The copy's script must equal the last state the tool recorded (`state.json`), or the original before the first push.
   - This is checked when the run starts, and again, together with the identity, immediately before the push.
4. **Pinned commits.** A phase branch whose code differs from its pinned commit is refused. The pushed code always comes from the pinned commit.
5. **Read-back.**
   - After a push, the script is read back and compared file by file. `state.json` is updated only when everything matches.
   - Evidence is written to `dist/integration-test/i28-copies/<target>/<time>-<stage>/evidence.json`.

`it28Preflight()` reads only. It reports problems:

- triggers;
- scheduler registry or central state in the script properties;
- any protected report named in the script or document properties.

It lists foreign IDs for review, and notes a reference to the template.

## Snapshots (fingerprint v2)

Version 1 was replaced on 2026-11-25 after the first real runs. On the main copy, two reads of the same document were reported as different. It hashed objects from the Advanced Docs service exactly as they came, for example `JSON.stringify` of a colour, and the order of their keys is not guaranteed. On the AHG copy, the service's object graph ran out of memory. Version 1 also saw a Status dropdown chip only as the word "dropdown".

How version 2 works:

- **One read.** It makes one Docs REST call (`documents.get`, `includeTabsContent=true`) with a field mask that asks only for what is fingerprinted, and parses the JSON. The response text is released right after parsing. The Docs API cannot read part of a document; the field mask is what keeps the response small.
- **Normalization.** Keys are sorted recursively. Adjacent runs with the same style and link are merged. `startIndex`, `endIndex` and `headingId` are dropped. A link counts by its URL, or by the kind of internal target it points to.
- **Separate digests per location.** Each TDoc row, summary entry and other paragraph or table row gets digests for its text, its links, and its formatting. Formatting is recorded twice: as the sequence of styles, and with the positions where the styles change. Positions count only where the text is unchanged.
- **Chips** (dropdown, person, rich link, date) are text: their words plus a digest of their full content.
- **Comparison.**
  - TDoc tables are compared by TDoc number, with duplicates kept apart, and rows by label (`Discussion #2` for a repeated label).
  - Headings and the Disposition Summary are compared as sequences.
  - Content outside the TDoc tables is compared by its entries, each with an excerpt (600 characters) and the heading it sits under.
  - The order of the TDoc tables is reported separately.
- **Storage.**
  - The detailed snapshot is a gzip file in a private Drive folder named `DISPOSABLE Issue28 snapshots - <document>`.
  - The document properties hold only an index per snapshot: file, SHA-256, size, content SHA-256 and counts.
  - A snapshot whose file is missing, altered or incomplete is refused.
  - The full list of each comparison is stored next to the snapshots as text.
- **Logs.** Each run logs the read, parse, walk and store times. Two snapshots of an unchanged document give the same content SHA-256.

Measured in Node as a proxy, since Apps Script reports no memory figures:

| TDoc tables | Response | Heap after parse | Walk | Snapshot | as gzip |
|---|---|---|---|---|---|
| 1,500 | 7.6 MB | 17 MB | 2.9 s | 3.5 MB | 0.1 MB |
| 4,000 | 20 MB | 45 MB | 10 s | 8.9 MB | 0.4 MB |

The Apps Script platform limits that apply:

- UrlFetch responses up to 50 MB;
- 6 minutes per run;
- property values up to 9 KB, and 500 KB per store;
- no documented memory limit.

An independent review of version 2 led to these fixes before it was installed:

- A moved paragraph is reported as moved, with its old and new place.
- A changed label cell (its text or links) is reported.
- A document with more than one tab is refused instead of only partly fingerprinted.
- A text change in styled text is shown with style markers, such as `a «b»{bold} c`.
- The content SHA-256 leaves out the revision ID and is recomputed when a snapshot is loaded.
- Links to bookmarks keep their target.
- Cell separators are not mistaken for text.
- Chips are shown by their display value.

What the fingerprint does not see, by design. These are not changed by the report code under test.

- Table cell borders and padding, paragraph borders and tab stops, column widths and row heights.
- List glyph definitions (`document.lists`), named style definitions, and the size or content of inline images.
- Headers, footers and footnote content.
- Pending suggested style changes. Suggested insertions and deletions are seen.
- The target of a link to a heading. Heading IDs change when a heading is rebuilt, so only "link to a heading" is kept.

### Documents with tabs (2026-11-25)

The AHG copy has 4 tabs. Its first probe read 18.8 million characters in 16.9 s and parsed them in 0.17 s. The snapshot then refused it, because version 2 covered only a document of one tab. Every tab is now fingerprinted.

How it reads:

- **Structure first.** A small first request reads only the tab tree: tab ID, title, index and parent, for up to three levels. A tab nested deeper is refused, not left out.
- **Then one request per nesting level.** A field mask cannot recurse, and repeating the content mask for every level would exceed the URL limit. Each level request returns the content of that level's tabs only, at most 1,604 characters of URL.
- **Bounded memory.** Each tab is walked and released at once, so memory stays at one level's response at a time.

When the snapshot is refused (nothing stored):

- **The document changed during the read:** a level request returns another revision than the structure request.
- **A tab is missing:** a tab of the structure is not returned with its whole body.
- **An unknown tab appears:** a tab is returned that the structure did not list.

What it compares:

- **Tabs** are identified by tab ID, with their title, nesting path (`2.1` is the first child of the second tab) and parent. The comparison reports tabs added, removed or renamed, and tabs moved to another parent or another place among their siblings.
- **Content** is compared inside each tab, and every change names its tab. The same TDoc in two tabs is two separate tables.
- **Probe output:** `it28Probe()` lists each tab: TDoc tables, tables, paragraphs, whether it has a Disposition Summary, and its first headings.

## Automated validation (the runner)

Running editor functions by hand at every stage was too much work. The validation now runs by itself after a single editor action per copy.

### Why there is one manual step

There is no supported way to run code in a bound Apps Script project without it. These were checked on 2026-11-25:

- **`scripts.run` (Apps Script API).** It needs the script deployed as an API executable, the caller's OAuth client in the same Google Cloud project as the script, and a token with every scope the script uses. The only credential here is the clasp token. Its OAuth client belongs to clasp's own Cloud project, which is Google's, not the user's. Using `scripts.run` would mean creating a project and OAuth client, moving both copies onto it, and granting broader scopes. That is more manual work, not less.
- **Reading the document locally.** The Docs API is not enabled in clasp's project, and the token has no `documents` or full `drive` scope. Only Drive metadata and the script projects can be read.
- **A web app restricted to its owner.** Calling it needs a token with the full `drive` scope, which the clasp token lacks. A public endpoint is out of the question.

### How it works

1. **Once per copy.** Run `it28InstallRunner()` in that copy's editor. It installs a 5-minute time trigger in that copy only, which runs `it28RunnerTick()`.
   - The trigger runs as the user, with the copy's existing scopes. There is no new permission and no web app.
   - It removes itself after 72 hours, or when an uninstall job runs.
   - It refuses to run in any document not named DISPOSABLE, and in the template, the five reports or Legacy.
2. **Every stage after that** is automatic. `tools/integration-test/run-issue28-validation.mjs` does the following:
   - pushes the stage together with a job file (`Issue28Job.js`) through `push-issue28-copy.mjs --job`, with identity checks, the pinned original, compare-and-swap and read-back;
   - waits for the runner, which runs the job's steps from a fixed list: snapshot, compare, timed update, configure the meeting (Resolve and Discover from the 3GPP Portal, then Save, as the dialog does), save sessions, set test settings, the phase B steps (record and close an expected revision, Close Report check), the phase C steps (Meeting Control, rule and carry-forward previews and switches), and cleanup. A failed step that changes something stops the job;
   - reads the result from the descriptions of its Drive files, using Drive metadata only;
   - checks the result against the rules in `tools/integration-test/issue28-jobs.js`.
3. **The rules checked:**
   - Two snapshots of an unchanged document are identical.
   - A second update changes nothing (idempotency).
   - No update and no stage changes a manual row (Discussion, Decision, Comments, Minutes, Notes).
   - No update or stage removes text outside the TDoc tables, removes a TDoc table, or adds or removes a tab.
   - Switching Heading 2 class lines on or off changes only the Disposition Summary.
4. **Cleanup.** The uninstall job, and the runner itself at its 72-hour limit, remove every trigger of the project and every document and script property except the snapshot index; the copies had none before. The result lists what is left, as proof. The orchestrator runs this cleanup after any failure or timeout. It pushes the original script back only after the cleanup is verified, and the push tool refuses `original` unless the copy's last runner record is "uninstalled" or "expired".

### The plan

```
node tools/integration-test/run-issue28-validation.mjs --target main --script <id> --plan --write
node tools/integration-test/run-issue28-validation.mjs --target ahg  --script <id> --plan --write
node tools/integration-test/push-issue28-copy.mjs --target main --script <id> --stage original --write
```

- **main:**
  1. inventory and determinism at T-2026.10.33;
  2. configure the copy's meeting from the Portal: SA4#138 Calgary, portal 60780, main, 6G Media — a completed meeting, the copy only;
  3. the update stage at T-2026.10.33;
  4. A, with the Heading 2 on/off check;
  5. A+B;
  6. A+B+C;
  7. the rollback to T-2026.10.33;
  8. uninstall.
- **ahg:**
  1. inventory and determinism;
  2. configure "3GPPSA4-e (AH) on FS_6G_MED" (portal 86178, ad-hoc, 6G Media) with its two historical sessions from the meeting's agendas S4aP260098 and S4aP260149: 22 Sep 2026, and 26–28 Oct 2026, each 15:00–18:00. They are not taken from the document's tabs;
  3. the T-2026.10.33 stage, then A, A+B and A+B+C;
  4. phase C: Meeting Control, the reservation rule (only if its preview passes), carry-forward on, then both off;
  5. the rollback, then uninstall.
- **Settling first.** A completed report is not a fixed point of its own release. On 2026-11-26 the first T-2026.10.33 update of the clean main copy (production code, unchanged) added a TDoc registered after the meeting (S4-262470). It dropped the label "(revision of S4aP260150)" of S4-262018 and the meeting-room links (the copy has no meeting-room settings, and that agent stays off). It re-rendered 54 e-mail rows and changed the paragraph settings of two Minutes rows; their text was kept. The second update changed nothing. So each plan first runs the `settle` job: update until an update changes nothing, with no typed text of a manual row and no TDoc table lost, then mark that snapshot (`IT28_SNAP_SETTLED`). The stages A, A+B, A+B+C and the rollback compare with it, not with the untouched copy.
- **The 6-minute limit of T-2026.10.33.** A further T-2026.10.33 update of the settled main copy was ended by the 6-minute limit (2026-11-26; its updates of that copy took 316 s, 187 s, then more than 360 s, with no time budget). The main plan therefore takes its reference without another T-2026.10.33 update (`settled-check`: the copy must still be identical to the settled snapshot of run 1, s5). The rollback to T-2026.10.33 (`rollback`) runs an update ended by the limit once more, as the report's own trigger would, and its result says so. The candidate stages A, A+B and A+B+C keep the strict rule: an update ended by the limit fails the stage.
- **The baseline finding is recorded, not accepted.** The main plan runs `baseline-diff` (reads only): the untouched copy (s1) against the snapshot before the first T-2026.10.33 update (s3; must be identical), that update (s3 -> s4), the second update (s4 -> s5; must be identical), and the untouched copy against the settled one (s1 -> s5), every line. It is reported as a finding about T-2026.10.33 on its own. All snapshots are kept.
- **What a candidate may not touch.** A, A+B, A+B+C and the rollback are compared with the same settled snapshot, after each update and after both. Any of these fails the stage, and the plan stops and cleans up: a change of any field (text, links, formatting) of a Minutes, Discussion, Decision, Comments, Notes, Status or Disposition row; a TDoc table, tab or paragraph outside the tables removed; fewer links in the document. Phase B keeps its manual rows and links.
- **Tables by number.** The compare pairs TDoc tables by the TDoc number alone. A label after the number that changes is a change of the row "TDoc", and the table's other rows are still compared.
- **The Meeting Control benchmark** (`--job mc-benchmark`, ahg at A+B+C) does not use the Portal. It saves the settings Configure Meeting resolved for 86178 on 2026-11-25 through the report's own Save, then the two sessions. It sets the Status mark only if the copy's own Status entries are dropdowns, then runs Meeting Control twice and records its time per part. On 2026-11-25 the Portal's TDoc list for 86178 served another meeting's list. Meeting Control does not read that list.
- **main** also runs phase B on A+B (an expected revision whose successor never comes: it blocks Close Report, and is information once closed with a reason) and Meeting Control on A+B+C.

### What still needs a person or another decision

- The one-time `it28InstallRunner()` in each copy.
- Interactive dialogs (Revision Expected, Meeting Control, Review Title Changes) as a person sees them. Their server functions can be run as `call` steps; the dialogs themselves cannot.

## Run 7: the diagnosis of the update's time (2026-11-26)

Run 6 measured one Phase A update at 347 s, of which only about 95 s were in timed stages. Run 7 measures the same update again, with every significant stage timed (Phase A `46fae8c`, diagnostics only).

- **Plan.** `PLAN['main2:diagnosis']`: inventory, inspect (s5), configure-main, `a-validate` at stage A (the same job as in Run 6), uninstall; then the original script goes back. There is no B, no C, no rollback and no Meeting Control. Start it with `--plan --plan-variant diagnosis`.
- **Evidence per update.**
  - The step result holds a small summary (`timing`): the total, the time in the timed stages, the time outside them, the time outside the update, and the six slowest stages.
  - The whole timeline goes to a result file of its own, `IT28 result <job> timing-<step>`, saved as `<job>.timing-<step>.json`. It holds every stage with start, length and depth, all timings and counters, and every `[PERF]` line uncut.
  - The runner's state is one document property of at most 9 KB, so it keeps only the summary.
- **When the timeline reaches Drive.**
  - The update step keeps the timeline in document properties (`IT28_TIMING_*`, one write). It is written to Drive at the end of an execution that is still within the tick's 4 minutes, or at the start of one that does not begin with an update, never before an update in the same execution.
  - A flush starts no further Drive write past the tick's 4 minutes.
  - The uninstall writes whatever is still kept before its cleanup removes it.
- **A stopped update.** Its whole journal (40 stages with their ends) is a record of its own (`<job> journal-<step>`); the step holds its summary.

## The final run (prepared 2026-11-27, after Run 7)

Run 7 explained the time of the update: a one-off identity check on a copy without a saved TDoc-list anchor (about 166 s; Google does not copy document properties, and the cleanup removes them) and a Disposition Summary without a limit (109 s). Phase A `211a677` leaves the summary to the next update past 170 s. B (`fded9ba`) and C (`480de59`) have it merged; the stage pins point at these commits.

- **Plan.** `PLAN.main2`, unchanged since Run 6:
  1. inventory, inspect (against s5, reads only), configure-main;
  2. A: `a-validate` (three updates, each within 300 s, the copy identical to s5), then `headings`;
  3. B: `stage`, then `phase-b`;
  4. C: `stage`, then `meeting-control`;
  5. T-2026.10.33: `rollback`, then `uninstall`; the original script goes back.
- **On a failure** the orchestrator stops, runs the uninstall at the stage it stopped at, and pushes the original script back. So B runs only after A has passed, and C only after B.
- **The anchor.** The first update of the copy still pays the one-off identity check, as a report's first update after Configure Meeting would. No workaround in the code; the test keeps the stricter case.

## The final run's result and the state of the main2 copy (2026-11-27)

- **Result: NO-GO for #29, #30 and #31.**
  - Phase A's first update took 216.7 s; the copy was identical to s5 after it (s26).
  - The second update reached the Disposition Summary at 135.7 s, under the 170 s limit. The summary then ran more than 223 s and the execution ended at the 6-minute limit.
  - B and C were not run.
- **Recovery.**
  - The uninstall was clean.
  - The guard first refused the original script: the runner's uninstall record was written in two parts. Fixed in `520132f`, which puts the parts together and checks the record more strictly.
  - The original T-2026.10.33 script went back at 08:27 UTC, read back byte for byte equal to the recorded original. The harness is removed.
- **Limitation: the document is not verified against s5 after the stopped update.**
  - The update stopped inside the summary. Its journal shows the summary still reading, and on unchanged content the summary writes nothing. So the document is very probably unchanged, but this is not verified.
  - By decision of 2026-11-27, no runner is installed only for this comparison.
  - Any later run on this copy starts with `inspect` against s5, which settles it. Until then the copy is not taken as an exact s5 baseline.

## The next run (prepared 2026-11-27, after the final run)

- **The code under test.** Phase A `416875b`: the Disposition Summary of an update comes from the update's Docs API read; no DocumentApp read of the TDoc tables. B (`6e77a47`) and C (`9f90e23`) have it merged; the stage pins point at these commits.
- **Plan.** `PLAN.main2`, unchanged:
  1. inventory, inspect (against s5), configure-main;
  2. A: `a-validate`, `headings`;
  3. B: `stage`, `phase-b`;
  4. C: `stage`, `meeting-control`;
  5. `rollback`, `uninstall`; the original script goes back.
- **inspect first.** It settles the open question of the copy after the stopped update of the final run.
  - Any difference from s5 stops the run before anything is written: inspect itself only reads, and the plan stops at its first failure.
  - It is then reported; nothing is repaired without a decision.
- **What it measures for the first time.** phase-b changes a Status, so the summary is rewritten by an update: the cost of the DocumentApp write path.
- **The wait survives a Drive rate limit (2026-11-27).** The first start of this run stopped while waiting for the runner: after about six hours of polling, one Drive answer was HTTP 403, and every 4xx but 429 ended the wait. Nothing had run in the copy; it stayed at the base stage, with no runner.
  - The poll now retries 5xx, 429 and a 403 that Drive marks as a rate limit (`rateLimitExceeded`, `userRateLimitExceeded`): `driveRetryable` in `issue28-jobs.js`, tested in `tests/issue28-jobs.test.js`.
  - Any other 4xx still stops the wait, now with Drive's answer in the message.
  - The harness (`Issue28Check.js`) and the stage pins are unchanged.
- **A result read before Drive has its description (2026-11-29).** The restarted run stopped after configure-main had finished in the copy: Drive listed the result file 0.75 s before its description was set, and reading the empty part threw.
  - `assemble` now treats a part without a description, or parts that are not yet JSON, as incomplete; the next poll reads them again (`tests/issue28-jobs.test.js`).
  - The run went on with `--from 4` after the configure-main result had been read again and checked (`--wait`); the harness and the stage pins are unchanged.

## A production-equivalent baseline: the TDoc-list anchor (prepared 2026-11-30, after the final run of 2026-11-29)

- **The finding.** A main report without an agenda TDoc (main meetings have an agenda document) proves that a downloaded TDoc list is its meeting's by `TDOC_LIST_ANCHOR` (TDOC LIST IDENTITY in `Code.js`, `docs/TDOC_LIST_IDENTITY.md`).
  - An update writes the anchor once: the first update after T-2026.10.16, after every TDoc table of the report was found in the list. Later updates check only that the list still has the anchor's row.
  - A copy of a report has no document properties, and the runner's cleanup removes every test setting, so each run started without an anchor. Each first update then read all 140 TDoc tables through DocumentApp to establish one: 166 s in Run 7, about 305 s on 2026-11-29, where it ran into the 6-minute limit before any of Phase A's time limits applied.
  - Production main reports have their anchor from earlier updates; they do not pay this.
- **The adjustment (test setup only).** One job before Phase A, `tdoc-list-anchor` (`PLAN.main2`: after configure-main, at the base stage, i.e. the T-2026.10.33 code the copy runs):
  1. `tdocListAnchor`: the configured list is downloaded as the update reads it, and the report's own `assertTdocListIdentity_(..., 'update')` decides. No value is given, hardcoded or restored: the anchor is stored only when every TDoc table of the report is in the list of meeting 60780; otherwise the step fails, nothing is stored and the plan stops.
     - Then checked: stored for this meeting ID and TDoc list URL; a second check takes it (`via: 'anchor'`); the real list without the anchor's row is refused.
     - Timed: the download, the first identity check (the measurement asked for), the anchored check.
     - The first step of an execution; ended at the limit, run again once (it only reads the document).
  2. `snap`, `compare s5`: the document is still identical to s5. (Since 2026-12-02: a snapshot before the check and one after it, compared -- the copy need not be s5 any more, see below.)
  3. `props`: the settings as they are.
  - The anchor is a document property of the copy: the uninstall removes it with every other test setting (tested).
  - The identity code is the same in T-2026.10.33 and in A, B and C (byte for byte), so the anchor is the one each stage would find.
- **The unanchored case stays covered** by the deterministic tests (`tests/tdoc-list-identity.test.js`): without an anchor, a list that does not account for every TDoc table of the report is refused and the document and its properties stay as they were; an anchor of another meeting ID or list URL is no anchor; a report without a TDoc table is refused. The harness step is tested against the same real functions (`tests/issue28-integration-check.test.js`).
- **A separate improvement candidate, not part of this work.** The first identity check of a report without an anchor reads every TDoc table through DocumentApp, with no time limit (166-305 s measured on 140 tables). It could take the TDoc numbers from the update's Docs API read instead (as the Disposition Summary does since `416875b`). Not approved; no production code changed for the test setup.
- **Harness.** `CHECK_SHA` re-pinned deliberately to `822309cf` (was `446710d4`); the stage pins are unchanged.
- **Readiness and list format as the update.** The step first runs the update's own readiness check (`assertMeetingReadyToBuild_`: not the template, the meeting configured, the main-meeting number against its folder) and refuses a list without its `TDoc` or `Agenda item` column, as `downloadAndGroupTdocs_` does -- in both cases nothing is stored (independent review, 2026-11-30).
- **Resuming.** `PLAN.main2` has one more job: a-validate is now job 5. A stopped run cleans up, and the cleanup removes the anchor, so a resumed run must start at job 4 (`--from 4`) or earlier, never at a-validate. `PLAN['main2:diagnosis']` (Run 7, kept) has no anchor job.

## The reference of the stages, from the TDoc list of the same day (prepared 2026-12-02, after final run 3)

- **Final run 3 (2026-12-02).**
  - The anchor worked: first identity check 80.0 s (the report scan, once), the anchored check 37 ms, anchor `S4-261871` of meeting 60780; the list without its row was refused; the copy unchanged (s29 = s5).
  - Phase A's updates took 80.5 / 80.2 / 67.3 s, none at the limit; no TDoc table, Status, Disposition, link or heading changed.
  - a-validate stopped on its rule "identical to s5": the second update emptied **11.0.5 Undisposed Documents** (S4-262424 and S4-262018 removed, 2 -> 0).
  - The cause is the source data, not Phase A. The meeting's 3GPP list was changed on 2026-12-01 08:13 GMT: both TDocs are now *agreed* at agenda item 16.7 (in s5: *available* and *reserved* at 11.1). All 27 Undisposed functions are byte-identical in T-2026.10.33 and Phase A.
  - A settled copy is a fixed point of its release only for one version of the list. s5 (2026-11-26) is no longer the reference; it is kept as the historical baseline, with its evidence.
- **The adjustment (test kit only; no report code, no stage pin changed).**
  1. **inspect** (read only, as before) compares the copy with s5, every line. It passes only when the copy is s5, or s5 with exactly the change of final run 3: the release line, the counts of tables and paragraphs, and paragraphs outside the TDoc tables of "11.0.5 Undisposed Documents" (rule `onlyUnder`). Anything else -- a TDoc row, another section, a TDoc table, a heading, a link count -- stops the plan before anything is written.
  2. **tdoc-list-anchor** as before, compared with its own snapshot taken just before the check (not s5).
  3. **reference** (new, `PLAN.main2` job 5, at the base stage = the unchanged T-2026.10.33 code):
     - First, read only: the copy it starts from against s5, every line, with the rule of inspect (s5, or s5 with the explained Undisposed difference). A copy a candidate already wrote to -- e.g. a plan resumed after a stopped candidate stage -- stops here: the reference is never made from a candidate's output.
     - `sourceList record`: the configured list, downloaded as an update downloads it; its SHA-256 (bytes and content), rows, URL and meeting; the report's own identity check, read only (the anchor; no document scan, nothing stored). Recorded as the list of the reference. The list of another meeting, a list without its columns, or an alternative URL instead of the configured one: refused.
     - Two T-2026.10.33 updates (each run again once if it ends at the 6-minute limit, as the report's own trigger would -- T-2026.10.33 has no time budget). The first may bring the copy to today's list (a Status, a TDoc registered later): shown line by line, not failed. It may not change typed text, lose a link, remove a TDoc table, paragraph or tab, or put a TDoc table in twice. The second must change nothing.
     - `sourceList`: the list unchanged since the record.
     - `markReference`: the last snapshot becomes the reference, with the list it was made from. Refused unless the running release is T-2026.10.33 (`b7299c1`): a candidate stage can never define the reference.
     - `compare s5 -> reference`, every line: the difference between the historical baseline and the new reference, kept as evidence.
     - The AHG plan uses `reference-ahg`: the same without the two compares with s5 (s5 is main2's baseline; the AHG copy has its own snapshot labels).
  4. **Every job that updates the copy afterwards** -- a-validate, headings, B stage, phase-b, C stage, rollback (and phase-c on the AHG copy) -- checks the list before its first step and after its last (`sourceList`, rule `sameSource`): the same content digest as the reference's list, the same meeting and URL. A changed list stops the job (the check is a stop step) and the plan cleans up. No new reference is taken silently.
  5. **The stages compare with this reference** (`compare reference`), never with s5: a-validate must be identical to it (Phase A has no intended document change); the stage and rollback jobs keep their strict rule for protected content (no field of a typed or decision row, no TDoc table, paragraph, tab or link lost); Heading 2 may change only the Disposition Summary; Phase B keeps its typed rows and links and shows its Close Report behaviour. a-validate no longer marks a snapshot.
- **Kept apart from the evidence.** The reference (`IT28_REFERENCE`) and its list (`IT28_LIST_REF`) are test settings, not snapshots: the uninstall removes them, the snapshots stay. A compare with the reference, or a list check, without a reference made in the same plan is refused.
- **Source metadata.** The orchestrator's precheck now also logs the list's Last-Modified, ETag and SHA-256 and writes them to `dist/integration-test/i28-copies/<target>/source-list-<time>.json`; each `sourceList` result has the digests, rows and URL Apps Script saw. The content digest is of the cell values (`getValues`, dates as ISO UTC): a change only to links or rich text of the list is not seen by it -- it is seen by the update, which reads the same values. A list that changes and changes back between two checks cannot be seen.
- **Independent review (2026-12-02), applied.** (1) The reference job checks its starting copy against s5 (above), so resuming cannot make a reference from a candidate's output. (2) `reference-ahg` for the AHG copy. (3) The runner's state is one property of at most 9 KB: a compare keeps at most 1500 characters of its lines when every line is asked for (the rest in a record of its own, `<job> diff-<step>`, saved next to the result; `onlyUnder` fails on an incomplete list) and at most 2000 characters of its first lines otherwise. (4) phase-c checks the list as well. (5) A paragraph paired across sections names both sections, so a rule for one section cannot accept it. (6) The list check also requires the configured URL. (7) The precheck's source metadata is written to a file. Second review: the reference's update compare and its s5 -> reference compare keep no lines in the state at all (`keep: 0`; every line in their records), the cap counts UTF-8 bytes, a compare with every line no longer keeps its first lines twice, and kept records are split into parts of 3000 characters (a property holds 9 KB of UTF-8). Estimated state of the reference job: about 6 KB.
- **Harness.** `CHECK_SHA` re-pinned deliberately to `a23bc1c4` (was `822309cf`; `c1787b93` and `f749dcc7` were review states, never pushed).
- **Resuming.** `PLAN.main2` has 13 jobs: the reference is job 5, a-validate job 6. A cleanup removes the anchor and the reference, so a resumed run must start at job 4 (`--from 4`) or earlier. Once a reference update or a candidate stage has changed the copy beyond the explained difference, the reference job refuses it: a new disposable copy is needed then (a decision for the owner).
- **Risk.** The two T-2026.10.33 updates of the reference have no time budget. Final run 3 measured A's updates at 67-81 s with the anchor; on 2026-11-26, without an anchor, T-2026.10.33 updates of this copy took 187-316 s and one ran into the limit. Each reference update is run again once if it ends at the limit; a second time stops the plan. That would be a finding about T-2026.10.33 on this copy, not a candidate.

## Final run 4 (2026-12-02) and the address of the TDoc list

- **The run.** inventory, inspect (s33 = s5 with the explained Undisposed difference, nothing else), configure-main and tdoc-list-anchor passed (first identity check 44.9 s, the anchored one 54 ms, anchor `S4-261871`; s34 = s35). The reference job checked its starting copy (s36 = s5 with the explained difference) and stopped at its third step, `sourceList record`: "the configured list could not be read (an alternative was used)". No T-2026.10.33 update and no candidate stage ran; the copy is as final run 3 left it. Uninstall clean, original restored and read back.
- **The cause: a defect of the kit.** The configured list of the copy is on `ftp.3gpp.org`, which Google does not fetch; the report itself then takes its `www.3gpp.org/ftp/` twin -- the same file (`tdocListDownloadCandidates_`; every update of this copy reads the list that way, and the anchor job did too). The check required the configured address itself.
- **The fix (kit only).** `sourceList` accepts exactly the report's own candidates for the configured list (`tdocListDownloadCandidates_`: the configured address and, for an `ftp.3gpp.org` address, its `www.3gpp.org/ftp/` twin; byte-identical in T-2026.10.33, A, B and C) and refuses any other address, in both modes. The address actually used is recorded with the reference's list; every later check requires the same configured address, the same address used, meeting 60780 and the same content digest. If the configured address starts to answer directly during a plan, the check stops it (another address than recorded) -- strict on purpose.
- **Harness.** `CHECK_SHA` re-pinned to `19be26fd` (was `a23bc1c4`); stage pins unchanged.
