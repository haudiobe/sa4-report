# AHG revisions folder: Inbox/Drafts, never Docs (2026-12-16)

Code.js 2.32.2, release T-2026.10.39. Branch `fix/ahg-revisions-folder`. Tests:
`tests/ahg-revisions-folder.test.js` with the fixture
`tests/fixtures/ahg-revisions-folders-2026-12-16.json`, which holds real Portal and FTP
observations, read only, with contacts left out.

## 1. What was wrong

An ad-hoc (AHG) report has two folders. Before this release it could get the second one wrong.

| Property | Must be | Holds |
|---|---|---|
| `FTP_BASE` | `<series>/Docs/` | The original TDocs (`<TDoc>.zip`) |
| `REVISIONS_URL` | `<series>/Inbox/Drafts/` (SA4_Plenary: `inbox/drafts/`) | The drafts and revisions |

**Root cause 1: the drafts folder was never found automatically.** The Portal's `MtgDocURL`
for every SA4 AHG series names the host `ftp.3gpp.org`. That host answers every folder with
HTTP 301, redirecting to the same path under `https://www.3gpp.org/ftp/`. The derived candidate
stayed on `ftp.3gpp.org`. Its check, `validateRevisionsUrlCandidate_()`, does not follow
redirects, by design. So no AHG report of any SWG was ever given `REVISIONS_URL` automatically,
and the folder had to be typed in Configure Meeting.

**Root cause 2: a Docs/ folder typed there was accepted.** With `Docs/` as the revisions folder,
the draft parser takes any file whose name contains a TDoc number. Every TDoc therefore listed
its own original as a "revision". With the released parser, on the real listings:

| Meeting | Affected TDocs |
|---|---|
| 86172 MBS | 47 of 47 |
| 87020 RTC | 16 of 16 |
| 87022 Audio | 19 of 19 |
| 87027 6G | 35 of 35 |

The per-TDoc cache `REVIS_<tdoc>` only accumulates, so those entries stayed even after the
folder was corrected. Configure Meeting could not clear a stored folder, and the creator always
kept a stored one. A wrong value therefore also blocked automatic discovery for good.

**Root cause 3: originals sit in the drafts folders too.** `SA4_RTC/Inbox/Drafts/S4aR260159.zip`
is byte for byte the same file as `SA4_RTC/Docs/S4aR260159.zip` (same SHA-256). Bare
`<TDoc>.<ext>` files were found in the drafts folders of these series:

| Series | Bare files in drafts |
|---|---|
| MBS | 3 |
| Audio | 2 |
| Video | 1 |
| RTC | 6 |

## 2. What the release does

- **Derivation.** The drafts folder is derived on the served host (`https://www.3gpp.org/ftp/`,
  https only). The real check confirms it, so a report created from the meeting ID alone stores
  it. This is tested for MBS 86172 and 87018, RTC 86173 and 87020, Audio 87022, and 6G 87027.
  `FTP_BASE` is unchanged.
- **A Docs/ folder is never read as the revisions folder.** This applies in any spelling:
  either host, any letter case, any slashes, or the meeting's own `FTP_BASE`.
  - `updateRevisions_()` and `updateRevisionsFast_()` log a refusal and return. The e-mail
    collection and the rest of the update go on.
  - A linked meeting's Docs/ folder is not read either.
  - There is no fallback to Docs/.
- **An original is never a revision of itself.** A file name that is exactly the TDoc's own
  number plus one extension is left out wherever it lies. That covers any extension and every
  family: `S4-`, `S4aA`, `S4aI`, `S4aP`, `S4aR`, `A4aR`, `S4aV`.
  - Drafts keep their suffixes (`r01`, `_NOK`, `-rev1`, titles).
  - A successor's files stay under the successor's own number.
  - The bare file of another TDoc typed into a cell is not touched.
- **Cache.** On every revisions run, `REVIS_<tdoc>` loses these entries, and only these:
  - entries linked into the document folder;
  - the TDoc's own original;
  - 3GPP files outside the folders the report reads now (its revisions folder plus the drafts
    folders of its linked meetings).

  The cleanup does not drop entries outside the folders when the linked meetings cannot be read.
  It never touches meeting-room-server links or entries without a link. A second run removes
  nothing.
- **Cells.** In the Revisions cell, only the TDoc's own original goes. Drafts and typed text
  stay. Minutes, Disposition, E-mail Discussion and every other cell are not touched.
- **Configure Meeting.**
  - A typed Docs/ folder is not stored. The rest of the Save is stored.
  - A stored Docs/ folder is removed on Save, and the drafts folder is then found and stored with
    one request.
  - Clearing the field and saving removes a stored folder, which also triggers rediscovery. A
    blank field from any other caller still keeps the stored folder (ARCH-012).
  - A manual drafts folder stays.
  - The dialog proposes the drafts folder instead of a stored Docs/ value.
  - Check Connections names a Docs/ folder as an error.
- **Main meetings are unchanged.** Their folder is still `Inbox/Drafts/<SWG>` by formula. The
  real Calgary RTC drafts listing (128 files) gives the same index as the previous release, and
  every cached draft stays.

## 3. Affected reports and how to find them

The settings of a report cannot be read from outside the document: clasp gets 403. The owner
checks each AHG report in two places:

1. **Configure Meeting › Revisions / Drafts URL.** Affected if it ends in `/Docs/` or equals the
   document folder.
2. **Revisions cells.** Affected if a cell lists the TDoc's own `<TDoc>.zip` (or `.docx`, `.pdf`,
   …) as a revision.

AHG reports in production, status 2026-12-16 (the local inventory with document IDs is kept with the release evidence):

| Report | Release | Minutes | Migration |
|---|---|---|---|
| MBS SWG post 138/1 (87018) | **T-2026.10.39** | None (owner) | **Done 2026-12-16**: rebuilt and validated in production |
| RTC SWG post 138/1 (87020) | T-2026.10.38 | To be confirmed | Separate confirmation: Save + Update (rebuild only without minutes) |
| Audio SWG post 138/1 (87022) | To be read | To be confirmed | Save + Update |
| 6G Media FS_6G_MED-1 (87027) | To be read | To be confirmed | Save + Update |

Earlier builds and copies of the same meetings, closed meetings, tests and the legacy 6G report get no adoption.

Main-meeting reports are not affected.

## 4. Migration procedure

### A. Report without manual minutes: rebuild (MBS post 138/1)

1. Deploy T-2026.10.39 to the report (`clasp push`, after a backup of the deployed files).
2. Back up the document: File › Make a copy, or a .docx export.
3. Configure Meeting:
   1. Clear the Revisions / Drafts URL field if it is set.
   2. Leave the meeting ID, sessions, uploaded agenda and other settings as they are.
   3. Save.
   4. The Save message must say "Drafts folder found and stored:
      `https://www.3gpp.org/ftp/TSG_SA/WG4_CODEC/3GPP_SA4_AHOC_MTGs/SA4_MBS/inbox/drafts/`".
   5. Reopen the dialog to check that the folder is shown.
4. Build from Scratch. Saved reallocations, meeting settings, the uploaded agenda and the session
   configuration are document properties, and a rebuild reads them again.
5. Verify (from a .docx export):
   - every TDoc of the Portal list is present, under its agenda item;
   - the revision links point into `Inbox/Drafts/`;
   - no TDoc lists its own original;
   - the registration tables and the Disposition Summary are correct.
6. Run Update Report Now once more. Nothing changes except new drafts.

### B. Report with manual minutes: no rebuild

1. Deploy T-2026.10.39.
2. Configure Meeting › Save. If a Docs/ folder was stored, keep the field as it is or clear it.
   The Docs/ folder is removed and the drafts folder is found and stored.
3. Run Update Report Now once. The cached originals leave the cache and the cells, the drafts are
   shown, and typed text, minutes and dispositions stay (tested: one Save plus one update repair
   a report).
4. A second update changes nothing.

### C. Master template

**Done.** The master template runs T-2026.10.39 since 2026-12-16 15:44 UTC: guarded push with compare-and-swap,
byte-for-byte read-back, and an independent check (14/14). Rollback: Apps Script version 4 "before T-2026.10.39". New reports
created from the master find their drafts folder from the meeting ID alone. Existing reports keep their release until they
are migrated one by one (A or B above).

## 5. Independent review (2026-12-16) and known limits

The independent review found no high-severity defect. Fixed after it, with tests:

- A revision marker after a dot (`S4-261234.r01`, `.rev2`, `.v2`) is no longer taken for an
  extension.
- Folder names are compared percent-decoded (`Video%20SWG`, `SA4%5FMBS`).

Known limits. They are accepted because the migration procedure covers them:

- **The repair needs the drafts folder.** If the Save cannot confirm it (a timeout or 403), the
  report has no revisions folder. Updates then leave the cells alone, including old originals.
  The Save message says "Drafts folder still to set up". Save again, or type the drafts folder.
- **Refusals are logged only.** A refused Docs/ folder shows only in the log and in Check
  Connections. Template reports correct it at the next Save.
- **Two places use a stored Docs/ value until the next Save.** The upload destination named in
  discussion e-mails and the Meeting information block still use a Docs/ value stored before
  this release.
- **Main meetings: bare original files are hidden too.** A bare `S4-xxxxxx.<ext>` in a drafts
  folder or in the meeting-room listing is the original of that TDoc. It is no longer listed as
  its own revision. This is the owner's rule for every family. Successor TDocs keep their own
  rows.
- **Resolve refills a cleared field.** Clearing the field and then pressing Resolve fills it
  with the stored value again. To clear the field, clear it and Save without Resolve.
- **Central (add-on) documents.** In registered documents, a Save does not run the
  rediscovery: set the drafts folder there by hand.

## 6. Open points (separate issues)

- **Directory listing check (#41).** The check of a directory listing accepts the 3GPP page only
  through its five breadcrumb links: file links are `<a class="file" href=`, and the title reads
  "Directory Listing", not "Index of". A layout change of the page would make every candidate
  "not a listing".
- **agenda.csv (#42).**
  - `SA4_MBS`, `SA4_Audio` and `SA4_VIDEO` serve the same `Agenda/agenda.csv` (3,010 bytes,
    Audio items).
  - `SA4_RTC` answered 522.
  - `SA4_Plenary` has none (403).
- **TDoc prefix recognition (#44).** These gaps remain from the S4aR hotfix: successor validation for S4aR/A4aR,
  mixed A4aR/S4aR lists, legacy regexes, and the Audio numbering.

## 7. Evidence

The raw observations are the Portal answers, the FTP listings, the TdocList pages, the SHA-256 of
the drafts and Docs copies, and simulations against the release before. They are kept outside
Git, in the local evidence store `_assets/sa4-report/ahg-revisions-folder-20261216/` of the
owner's machine, with `MANIFEST.csv` (path, bytes, SHA-256, source). The test fixture is the reduced form of them.
