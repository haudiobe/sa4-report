# The 3GPP TDoc list of SA4#138 (meeting 60780), frozen

`TDoc_List_Meeting_SA4#138-2026-12-01.xlsx` is the public list of SA4#138 Calgary (3GPP Portal meeting 60780), unchanged, as the report downloads it:

| | |
|---|---|
| Configured address of the report | `https://ftp.3gpp.org/tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Docs/TDoc_List_Meeting_SA4%23138.xlsx` |
| Address it is fetched from | `https://www.3gpp.org/ftp/tsg_sa/WG4_CODEC/TSGS4_138_Calgary/Docs/TDoc_List_Meeting_SA4%23138.xlsx` (the report's own fallback, `tdocListDownloadCandidates_`) |
| Last-Modified | Tue, 01 Dec 2026 08:13:16 GMT (ETag `"fe4990d16b81dd1:0"`) |
| SHA-256 of the file | `1f578eec96a8e82775d2cf37ea4ddee292cd80cef731eedfe6abb3471e29c0ff` |
| Rows | 616 TDocs; the TDoc-list anchor the report established from it on the real report copy: `S4-261871` |

This is the version the issue #28 real-document runs of 2026-12-02 read (final runs 3-5). The previous version, read until 2026-11-30, differed: on 2026-12-01 S4-262424 and S4-262018 became *agreed* at agenda item 16.7 (they were *available* and *reserved* at 11.1), which is why an update of a settled copy of that day emptied "11.0.5 Undisposed Documents" (docs/ISSUE28_INTEGRATION_TEST.md, final run 3).

The file is a fixture, not a live source: the focused tests of issue #28 (`tests/i28*-focused-60780.test.js`) refuse to run on it unless its SHA-256 is the one above, so a changed list is never taken silently. The live identity guards of the report (meeting ID, list address, anchor) are tested on it unchanged.
