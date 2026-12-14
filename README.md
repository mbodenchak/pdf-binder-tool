# PDF Binder Tool — browser-only MVP v0.22.7

## v0.22.7 — Atypical index refinements

- Accept explicit 24-hour email timestamps in either index column. Consistent redundant meridiem (such as `13:09 pm`) becomes `1:09pm` with a normalization notice and preserved original index wording/date. Contradictory notation, invalid times, and conflicting timestamps still require review. Bare times after an explicit `@` or `at` are interpreted as 24-hour notation; no timestamp is inferred from a subject line.
- Recognize punctuation immediately after document-type prefixes (`IEP-`, `IEP NOM-`, `IEP(…`, `AP-`, etc.). IEP NOM remains separate from IEP; matching exported prepIndex classification formulas preserve the IEP-last chronological rule.
- Split PDF: **Auto filename limit** offers 120 (default), 160, or 200 characters including `.pdf`. Generated names update immediately. Truncation appears next to the output filename and in the revision validation report. The complete description is retained in the workbook; safe locked/manual filenames remain unchanged. Longer names may require short destination paths, especially on Windows.
- Retain bracketed and multiline descriptions as ordinary metadata. The PDF index extraction geometry is unchanged from v0.22.6.
- All 76 Node tests pass, including 71 prior tests. A local comparison of an actual two-page index's PDF text coordinates with the source ODT recovered 40/40 rows and all eight email timestamps with no metadata discrepancies under normalization. Synthetic regression fixtures, not user records, are included. Workbook tests cover formulas and cached values; actual Excel recalculation, live PDF.js parsing and end-to-end PDF assembly still require local verification. Dependencies were unavailable in the offline package cache, so run the production build locally.
- No dependency declaration changes. Preserve your existing `package-lock.json`, `.git`, `.github`, and `.nvmrc`; use Node 22 before installing/building.

## v0.22.6 — Enhanced index compatibility

- PDF index analysis accepts email times in the Description or Date cell (including a second line such as `@ 3:26 p.m.`). The shared normalizer derives a 24-hour time and preserves the original index wording/date when moving a timestamp into the standard description. No time is invented for untimed emails. Conflicts and malformed times require review; differences in time or date do not pass reconciliation.
- Split recovery produces canonical names, e.g. `25.08.15 Email @ 3^26pm - RE Attendance.pdf`; the Date field is date-only, and the full original metadata remains available in revision exports. The original supplied index PDF is not visually rewritten. The 120-character automatic filename limit still applies.
- All PDF index readers use the same page-aware parser, with top-aligned and centered row geometry. Multiline descriptions/date cells are kept together. A numbered row visibly continuing into the next numbered page can be joined when the layout and text indicate continuation; ambiguous continuations are flagged. The first-page link region is retained. A continuation-only page with no numbered rows, scanned image-only indexes, unusual table layouts and ambiguous geometry still require manual review/mapping. This is not general-purpose table OCR.
- Prepare Records adds an optional **Same-day email times** checkbox for chronological sorting: only timed emails sharing a calendar date and priority are reordered among their existing slots. Untimed documents retain their slots; the IEP-last rule and manual priorities are preserved. Insert Documents and Excel's default chronological formulas retain their prior ordering rules. Exported Final order preserves the optional time sort.
- **Email time in** selects Description or Date for Prepare Records clipboard output; HTML uses a line break in the Date cell, plain text uses a space to avoid creating extra rows. The default workbook Index Output remains time-in-description. Optional Binder Manifest fields record original index description/date and email time at export; the time is derived again from current metadata on reimport, rather than treating the exported time as an independent editable authority.
- Tested all 71 Node tests (62 previous plus 9 new). Also compared all 90 rows of a converted four-page index with the source table using real PDF text coordinates adapted to PDF.js-shaped input; 16 timestamped entries and a cross-page row recovered. An older 20-row index was checked for centered row geometry. These are not live PDF.js/Word/Excel tests. No user records or original index files are included in this release. Full production build and real-browser round-trip remain to be verified locally.
- No dependency changes. Preserve existing package-lock.json, .git, .github, and .nvmrc. Use Node 22 before running npm ci --include=optional, npm test, and npm run build.

## v0.22.5 — Trailing empty tab capacity

- Insert, Reorder, Sync and Volumes distinguish populated document sections from physical dividers. Adjacent trailing TAB pages with no intervening content are spare capacity, not document/index rows. Interior empty tabs block editing; verify the source instead of renumbering it. A blank content page is still a page and is never automatically discarded.
- Insert and Sync reuse existing physical divider pages before requesting additional tab PDFs. In Options & reset, **Preserve unused trailing tabs** defaults to on. It copies remaining source dividers unchanged, with optional bookmarks, and no document index destinations. Sync may also retain positional dividers freed by explicitly approved document omissions.
- Volume split selection is based on populated documents. Unused source tabs go at the end of Volume 2 by default; the option can omit them. Index reconciliation still requires one row per populated document.
- Split metadata recovery accepts trailing empty dividers. Split PDF emits no empty content PDFs; the existing preserve-tab-PDFs checkbox controls divider extraction, including placeholders. Interior gaps block automatic metadata recovery. Changing even an empty divider marker invalidates the metadata association.
- JSON manifests separately record tab capacity / divider assets; prepIndex document rows exclude placeholders. Build Binder continues using only the tab PDFs needed for populated documents.
- Preserve your existing package-lock.json. Use Node 22, `npm ci --include=optional`, `npm test`, `npm run build`.

## v0.22.4 — Flexible date prefixes and visible insertion diagnostics

- Shared filename parsing accepts one- or two-digit months/days (`26.4.08`, `26.4.8`, `26.4`) and consecutive four-digit school-year ranges (`2026-2027`, including `2099-2100`). The original filename is preserved for exact matching. Display dates and generated filename templates remain canonical (`04/08/2026`, `04/2026`, `2026-2027`; `26.04.08`, `26.04`, `26-27`). Invalid dates and nonconsecutive ranges still require review.
- All new exported prepIndex workbooks use corresponding flexible date formulas. Older standalone workbooks are not modified automatically.
- Insert Documents retains the all-or-nothing chronological proposal and preserves existing document order. Errors identify each blocking new PDF or original tab, or the first out-of-order pair of original tabs. A local status panel directly above the operation table displays proposal success or failure; changing inputs clears obsolete feedback. Manual insertion and replacement are unchanged.
- No dependency changes. Retain the existing package-lock.json, .git and .github; use Node 22 before npm ci --include=optional. All 55 Node tests, JavaScript syntax and HTML ID checks passed. Workbook tests verify formula construction and cached values, not live Excel recalculation. Full Vite build and live browser/PDF tests require local verification.

## v0.22.3 — Reusable filenames from recovered indexes

- Recover original index automatically selects `{date} {description}.pdf` for reconstructed source names, instead of locking `[Recovered TAB n]` placeholders. The recovered description and display date stay unchanged; later edits regenerate the automatic filename. Real names supplied by prepIndex remain locked unless Apply template to all is used.
- Split record filename generation, bulk-paste previews, and unsafe manual filename cleanup encode `/` as `_` and `:` as `^` before other safety rules. Prepare Records decodes these placeholders. General binder and volume output names are unchanged.
- Duplicate output names remain a blocking issue; review and distinguish the files manually. Missing/unsupported dates still require review, and long automatic filenames may be shortened. Exported manifests use actual extraction names, retaining provenance and document identity.
- No dependency changes. Preserve your existing package-lock.json and use Node 22 before installing. All 51 Node tests and JavaScript syntax checks passed. The full Vite build and real browser extraction require local verification.

## v0.22.2 — Filename template date prefixes

- Split PDF's `{date}` token converts display dates into prepIndex filename prefixes: `01/10/2023` → `23.01.10`, `01/2026` → `26.01`, `2025-2026` → `25-26`, `2026` → `2026`, and `Undated` → `[undated]`.
- Date metadata remains unchanged. Both automatic filenames and the bulk-paste preview use the same formatter. Manually locked filenames remain unchanged until Apply template to all is clicked.
- Blank dates remain blank. Unsupported or malformed dates are retained for existing sanitization and flagged for review when used in an automatic template; no date is invented. Exact/month/range prefixes use the existing 2000–2099 two-digit year convention (a consecutive range may end in 2100). Earlier exact dates are not shortened because the parser would misinterpret the century.
- No dependency changes. Preserve the existing package-lock.json and use Node 22. All 47 Node tests and JavaScript syntax checks passed; the full Vite build and real browser/PDF workflow were not run in the packaging environment.

## v0.22.1 — Calendar-year filenames

- `2026 IEE Service Logs.pdf` produces description `IEE Service Logs` and display date `2026`. Four-digit calendar years 1901–2099 are recognized.
- Calendar-year-only records sort after the preceding school-year range and before January-only records and exact January dates. This is a sorting convention, not an actual document date.
- Prepare, Build, Insert, Reorder, Sync, Split and volume validation recognize the year-only date; recovered filenames and exported prepIndex formulas retain it. Corrected partial dates still require an explicit sort-date override.
- No dependency changes. Preserve the existing package-lock.json when updating; use Node 22.


## v0.22.0 — UI consolidation

This release focuses on a compact desktop productivity interface, not new PDF manipulation features. All seven workspaces use a shared visual theme with square panels, compact controls, blue primary actions, subdued secondary actions, red destructive controls, and green/amber/red validation states. Existing PDF processing, manifest rules, and build gates are unchanged.

- The active mode is underlined in a sticky, horizontally scrollable navigation strip. The non-sticky version footer is retained. The workspace uses the full available width.
- Toolbars group sources, index/metadata, operation-specific controls and output. Less frequently used clearing/resetting and configuration controls are under **Options & reset** (or **Utilities** in Prepare Records). Open that disclosure to find the same controls and original defaults. Split PDF keeps its preserve-tabs checkbox visible. Longer static explanations are under **Help**.
- Primary output and transfer actions use blue when enabled, and a clear gray disabled state. Status messages remain visible beside or immediately below the toolbar; error messages are highlighted. File-selection and output controls have small local CSS/SVG icons, with text retained. File inputs are visually hidden but keyboard-focusable; focus styling is visible.
- Preparation check issue tables in Build, Insert, Reorder, Sync and Volumes are expandable. New or changed issues open the details automatically; clearing issues collapses them. The summary remains visible, and details can be opened manually. Collapsing details never clears issues or bypasses a build gate. A pending/unverified index is not represented as verified. The explicit override and its existing limitations remain unchanged.
- Record tables have compact rows, sticky column headers and local scrolling. Prepare Records additionally freezes the position column when scrolling horizontally. Select **Show → Needs review** or **PDF not attached** to isolate relevant rows. Filtering affects display only: positions, sort, copy, workbook export, validation and transfer still apply to the complete record set. An actively edited row remains visible until focus leaves it.
- No dependencies were added or changed. PDF data stays browser-local. Dark mode, additional mode-specific filters, and spreadsheet-style keyboard navigation are deferred.

### Deployment and checks

Use Node 22 (`nvm use`). Preserve your existing `.git`, `.github`, and `package-lock.json` when overlaying this release; the source archive does not contain your locally repaired lockfile. Run `npm install --package-lock-only`, `npm ci`, `npm test`, and `npm run build` before pushing. All 39 existing tests passed. JavaScript syntax and original HTML control IDs/input defaults were checked. Chromium smoke tests with PDF/Excel dependency stubs exercised all seven navigation modes, Prepare filtering and full-order transfer, keyboard focus, sticky headers and narrow-window scrolling, validation expansion/collapse, and the existing Build gate. Actual PDF assembly and the complete Vite production build were not run in the packaging environment; verify locally. 

## v0.21.0 — Prepare Records

Prepare Records is a new browser-local workspace for organizing loose source PDFs before building a student records binder. It uses the shared manifest engine; the existing six modes remain available.

### Typical workflow

1. Select **Prepare Records** and **Add source PDFs**. Select the renamed records from Explorer. The PDF filenames are retained exactly, including repeated spaces. No PDF bytes are read during preparation; there is no OCR or automatic verification of dates inside the PDFs.
2. Review the automatically parsed descriptions and display dates. Edit either value directly. The original PDF file is never renamed. `^` and `_` are translated to `:` and `/` in automatically derived descriptions. A malformed prefix keeps the description available for editing and requires a valid display date.
3. Click **Sort chronologically**. The existing conventions apply: exact dates, month-only immediately before the first day of that month, consecutive school-year spans between December and January, undated last, and IEP/IEP Amendment after other records on the same day (IEP NOM is distinct). Equal priorities retain current order. Optional integer priority (-999 to 999) and sort-date overrides are available. A corrected exact display date automatically changes the sort anchor unless overridden. A corrected month/year or range needs an explicit exact sort date because the existing workbook uses an integer Excel serial date for manual overrides. Use **Reset** on a row to restore filename-derived metadata.
4. Optionally type a final position or use the up/down controls. The displayed chronological rank stays distinct from the actual final order. Changing metadata does not silently reorder rows: click Sort again when desired.
5. Click **Copy Description + Date** to copy two columns without headers into the existing Word index. **Copy numbered rows** includes the position as a third column (first column). The browser attempts an HTML table and plain tab-separated clipboard data; if clipboard permissions are blocked, a selectable TSV box appears. Word's paste behavior depends on the selected cells and clipboard support. Export prepIndex and copy its Index Output B:C as a fallback.
6. Optionally **Export prepIndex draft**. The existing formula-driven v3 workbook format preserves final positions, chronological rank, overrides and persistent document identities. Review rows block copying, export and transfer.
7. Click **Send to Build Binder**. The source File objects and an authoritative in-memory manifest snapshot transfer together, in the reviewed order. If the Build workspace already has content or a manifest, confirmation is required. Existing positional tab PDFs and index PDF are retained, manual link mappings and mismatch overrides are cleared, and existing reconciliation runs again. Add the tabs and Word-generated index PDF as usual. Prepare Records and Build are separate snapshots: changes in one do not silently update the other. Resend explicitly after changes.

### Optional Excel and filename-only workflows

- Import a saved prepIndex v2/v3 workbook, then attach PDFs by exact filename. The imported order, descriptions, dates, IDs and overrides are restored; unmatched previously prepared records are kept at the end, with confirmation. Duplicate names or case-only conflicts are not silently merged. If an old workbook is incomplete, add the remaining files and sort/review.
- Paste one quoted Copy as path line or bare PDF filename per line into the optional expandable field. This allows index preparation without the PDFs present. Copy/export works after metadata review; transfer requires attaching all actual PDFs. Source paths are not exported.
- Metadata is session-local, not persisted to disk or browser storage. Export prepIndex before refreshing or closing the browser.
- Prep outputs use the shared v3 format, not a new competing workbook format. Prepared record data is independent of prior PDF page ranges: this mode prepares loose files for a new build, not a previously assembled binder.

### Deployment / validation

Use Node 22 (`nvm use`). No dependency declarations changed. Preserve the existing repository's `.git`, `.github`, and `package-lock.json`; the supplied source archive has no lockfile because the locally repaired lockfile was not supplied. Run `npm install --package-lock-only`, `npm ci`, `npm test`, and `npm run build` before pushing.

39 automated tests pass (32 prior tests + 7 new preparation tests). Chromium smoke testing used the actual UI and modules with PDF/XLSX dependency stubs, verifying record validation, sorting, clipboard fallback, transfer and snapshot isolation. Full Vite build, real XLSX processing and Microsoft Word clipboard behavior need local verification.

## v0.20.0 — Split PDF and volume prepIndex lifecycle

All six workspaces now offer prepIndex output, with original metadata recovery when an original binder and/or workbook is available. PDF and workbook processing stays local. The compact header and version footer are unchanged.

### Split PDF

1. Open a source PDF and mark its divisions (Detect tab pages, or manual markers). Automatic detection now deduplicates repeated numeric tab candidates as the other editing modes do. Verify physical boundaries before importing original metadata.
2. For a tabbed binder with one content section per tab and no additional normal cuts, choose **Recover original index** or **Import original prepIndex**. The latter checks the original index when possible; partial workbooks match uniquely by description/date. Confirm recovered/unverified metadata when prompted. An inconsistent imported workbook is rejected without applying its metadata. Ordinary splitting and manual cuts still work without recovery.
3. Review/edit filenames, descriptions and dates. Safe original filenames are preserved exactly (including repeated spaces); unsafe names are sanitized. Changing divisions after recovery blocks output until metadata is reapplied or its association is cleared. Clearing a stale association also clears section metadata to avoid assigning it to different page ranges.
4. Export a draft or split. The ZIP still includes `documents/`, optional `tabs/`, and the legacy JSON/CSV/Excel manifests. It additionally includes `prepIndex.xlsx`, `revision-manifest.json` and `change-log.csv`. prepIndex filenames refer to the actual extracted files. Original source filenames are tracked where known; otherwise provenance identifies reconstruction. Unknown/malformed dates are flagged for review, not guessed. A manually chosen output filename without a date prefix may require a manual sort override, particularly for month-only, school-year or undated records. The JSON distinguishes source-binder page ranges from page ranges within each separate extracted file.

### Split into Volumes

1. Open a completed binder; optionally import its **original** prepIndex v2/v3. A complete workbook is checked against original index metadata. Missing records can be recovered from unique original index rows; ambiguous workbook matches are blocking errors until corrected or cleared. Edit source descriptions and dates in the detected structure table. Source filenames that cannot be recovered are placeholders.
2. Choose the split point using the source binder's local position. The app preserves consecutive printed TAB numbers, including an offset such as 26–49, when the detected numbers agree. If OCR does not establish a reliable sequence, the tool warns and falls back to positional labels. The physical pages themselves are not renumbered.
3. **Export prepIndex drafts** downloads the two separate volume workbooks and master workbook before assembly, even if replacement indexes have not been supplied. Each volume's `Index Output` starts at 1, while `Binder Manifest` includes original physical tab numbers, source positions, volume membership, and source page references. Use Word to create either local or original-numbered indexes. The master workbook is for tracking both volumes, not for importing as the source workbook of a single volume.
4. Supply either/both volume indexes. The tool checks both numbering and normalized descriptions/dates against the proposed volume contents, independently of prepIndex. Review issues before building. An explicit review override is available; unresolved index mismatches or unverified original source metadata suppress automatic index links. Invalid source/workbook matching and unreadable replacement indexes remain blocking. An override resets when relevant inputs change. Detected original index pages are omitted; non-index front matter may be retained in Volume 1 (old link annotations on these pages are removed to avoid stale navigation).
5. Build & download volumes: ZIP contains both PDFs, per-volume prepIndex workbooks, JSON manifests and change logs, plus the master prepIndex, master manifest and master CSV. The built workbook tracks actual page ranges within the corresponding output volume, while source ranges remain separate. The per-volume workbook can be reimported by its own local positions; the original printed numbering convention is preserved in this splitter, not guaranteed by older editing modes that use local positional numbering.

### Node / deployment

The archive adds `.nvmrc` (22) and a `package.json` engines requirement (Node 22.12+ within the 22.x series). No dependency declarations changed. **Overlay the archive without deleting your existing package-lock.json, .git, or .github.** The locally repaired lockfile and your deployment workflow are not in the source archive. If copying hidden files manually, include `.nvmrc`. Ensure GitHub Actions uses Node 22 as well. From the repository, run `nvm use`, `npm install --package-lock-only`, `npm ci`, `npm test`, `npm run build`. Commit the updated lockfile with the source. Avoid deletion-based directory sync.

### Testing and limitations

32 automated tests pass (dependency-free); Chromium smoke test verified split metadata association invalidation, exact safe filenames, volume draft availability, mismatch blocking, override/reset and suppressed automatic links with simulated parsed records. New workbook column caches and formulas were tested via the SheetJS-shaped test adapter; no live Excel recalculation or real PDF/Excel assembly was performed. The npm dependency cache is unavailable, and the original repaired lockfile is not present, so a full production build remains a local verification step. As with prior versions, metadata reconciliation is not a proof of document identity or a cryptographic audit.

---

## v0.19.0 — Reorder, Sync and incomplete prepIndex recovery

Reorder Binder and Sync to New Index now use the shared manifest engine. The compact navigation and version footer remain unchanged. All processing stays local to the browser.

### Reorder

1. Open the original binder. Optionally import its ORIGINAL prepIndex (v2/v3), not the proposed draft for the new binder. Complete workbooks are checked against original numbered index metadata and associated by original position. Review source metadata in the expandable table; edit descriptions or display dates against the actual records when needed.
2. Move records using the existing drag/arrows/position controls. Original filenames (when known), document IDs and manual Excel overrides follow the source document, not the tab position. Physical TAB assets stay positional.
3. Export prepIndex draft, copy Index Output B:C into Word and load the revised index PDF. A stale index is checked against the proposed order even without a workbook. Normal Build is blocked for description/date/structure discrepancies. Explicit override is recorded; unverified automatic index links are not generated. Valid manual link mappings may be used after review and are cleared when actual order changes. Existing replacement-index structural checks still apply.
4. Build revision ZIP (default) or uncheck Revision ZIP for separate PDF and XLSX downloads. The ZIP includes the completed PDF, reusable prepIndex v3 workbook, JSON manifest (original/final positions and actual page ranges) and CSV change log.

### Sync

1. Open the original binder and optionally its original prepIndex. Load the replacement index, any new documents and extra positional tabs as needed.
2. The new index defines final order. Unique normalized description AND date matches are proposed first (including moves across old positions). The previous sequence/fuzzy matcher fills remaining candidates. Select sources manually for ambiguous matches; edit source metadata separately from the new index. The tool checks each selected source against the new index, not simply the index against itself. Similar descriptions, dates and repeated metadata may still need human review. Approval of omitted originals remains separate; unused new PDFs and duplicate source assignments block Build.
3. Export a draft when the mapping is complete, even before extra tabs are supplied or reconciliation is resolved. Revise the Word index if necessary and load it again (review assignments again after replacement). Build only when ready, or explicitly review/override unresolved metadata discrepancies. Automatic links are suppressed for unresolved index/identity issues. Revisions carry retained IDs, new IDs for new PDFs, position and page ranges, and changes compared with the original source records.

### Incomplete workbooks

- Reorder, Sync and Insert accept a consistent subset of an original prepIndex. Partial records match uniquely on the original index description + date, **not** on their potentially renumbered spreadsheet positions. Ambiguous or unmatched workbook records block until the workbook is corrected or cleared. Missing records are reconstructed using the original index and marked with placeholder filenames. Explicit review is required before building a recovered partial workbook. A full workbook without a readable original index also requires review.
- In Build, load all original PDFs and the incomplete workbook. Review the loaded order and metadata. If every workbook filename is loaded exactly once and additional PDFs are present, choose **Complete prepIndex from loaded PDFs** and confirm to adopt the current order/metadata, including additional records. This is a deliberate new draft baseline, not an automatic chronology sort or a cumulative audit log. A missing expected file cannot be silently discarded using this action. Export the updated draft before revising Word.
- The original filenames cannot be recovered from a merged PDF; `[Recovered TAB n]` names are placeholders. A matched index is a metadata check, not proof of underlying source content. A partial spreadsheet must be internally consistent and recalculated/saved in Excel. A manifest-only sheet may retain gaps in original positions; partial matching does not trust them. Missing or ambiguous source metadata still requires human review. Insert does not yet have a full editor for original source metadata; correct its source workbook if needed.

### Deployment and verification

**Overlay this release on your existing Git repository without deleting package-lock.json, .git or .github.** The repaired lockfile is not present in the supplied source archive; dependency declarations are unchanged. Run `npm install --package-lock-only`, `npm ci`, `npm test`, `npm run build`, then commit including the updated lockfile. Do not use a deletion-based sync.

25 dependency-free automated tests pass, including partial recovery, ambiguous matches, exact date-aware Sync matching, ID/override retention and stale index checks. Chromium smoke testing used simulated parsed records with PDF/XLSX libraries stubbed; verified Reorder/Sync build gates, draft availability and override/link behavior. No complete real PDF/Excel round trip or production build was performed in the packaging environment; test locally. Split PDF and Split into Volumes remain the v0.20 milestone.






## v0.18.1 — Independent Build Binder index reconciliation

- Preparation check now compares detected index descriptions and dates directly against the current content PDF order, with or without prepIndex. Imported prepIndex still adds authoritative exact-filename, order and metadata checks. Matching descriptions/dates are not proof of document contents.
- Same-count row swaps, date mismatches, missing/extra/duplicate index numbers, unknown dates and indistinguishable metadata require review. The Index & links table explicitly marks Match, MISMATCH or REVIEW. Metadata comes from filenames initially, or imported/user-edited values; the tool does not verify document content or silently change order from the index.
- The Final binder order table now allows editing display dates as well as descriptions. Correct these against the actual source documents, not merely to force a match. Export the draft workbook and reimport it to adopt intentional changes when a prepIndex is active.
- Ordinary Build is blocked while discrepancies remain, even if index linking is unchecked. A mismatch override is explicit and resets when the index, order, metadata or manual mappings change. Loading an index cannot be overridden while analysis is in progress. If a new index replaces one still being analyzed, stale results are ignored. Automatic links are omitted on an overridden unverified index; manual mappings remain available with explicit review. Existing structural link checks still apply (turn off automatic linking or use valid manual mappings for atypical indexes).
- Revision validation records index/content issues and whether automatic links were suppressed. No prepIndex is required to run the check; partial workbook recovery and Reorder/Sync lifecycle integration remain future milestones.

### Updating an existing Git repository

This archive is a source overlay, not a replacement for the entire repository. Keep your existing `.git`, `.github`, and especially **package-lock.json**. No dependency declarations changed from v0.18.0; only the package version changed. The working lockfile generated locally after v0.18.0 deployment is not included in the supplied source archive, so do not delete it. After copying the release over your existing repo, run `npm install --package-lock-only`, `npm ci`, `npm test`, `npm run build`, and commit the changes including the synchronized lockfile. Do not use a copy command that deletes destination-only files.

### Verification

18 dependency-free automated tests pass, including seven new Build reconciliation tests. Chromium smoke testing with simulated parsed index rows verifies the actual UI gate, red mismatch rows, override reset, suppressed links, metadata edits, reordering and clearing the index. A complete production bundle and real PDF/XLSX round trip still require local verification with the installed dependencies.

## v0.18.0 — Insert Documents manifest lifecycle and compact workspace

The introductory header has been removed. The mode navigation is at the top, and a non-sticky footer displays the current version. All PDF, workbook and ZIP processing stays within the browser; files are not uploaded to a server.

### Insert Documents workflow

1. Open the existing tabbed binder. Import **the original binder's prepIndex** (v2 or v3) under Preparation check. The workbook must have the same number of records as the binder has detected physical tabs. When its original numbered index is readable, the app also checks each description/date against the workbook before assigning metadata by position. An actual source mismatch blocks the operation; an unparseable original index requires explicit confirmation via the mismatch override. Matching index text is not a cryptographic verification of the underlying document bytes.
2. Add new PDFs. Description and display date are derived from filenames using the prepIndex rules. Edit Description, Display date and the optional exact Sort date override if necessary. Replace and Insert & shift still use **final** positions. For a chronologically arranged binder, choose **Propose chronological positions** to calculate positions for all new Insert & shift operations. Review the proposal. This deliberately preserves the relative order of existing documents and refuses to reorder an existing nonchronological binder, mix automatic insertions with replacements, or guess unresolved dates. Same-date IEPs remain last, excluding IEP NOM; existing equal-priority records precede new ones. Replacements remain manual.
3. Export **proposed prepIndex** before generating a PDF. Use Index Output B:C to update the Word index, then save the revised index as a PDF. The draft represents the proposed final order, not the original source binder. Do not import this draft into the original-workbook control; make operation edits in the Insert UI and export again if needed. Extra tabs need not be loaded to export the draft.
4. Load the replacement index and any required additional positional TAB PDFs. The Preparation check compares its numbered description/date rows to the proposed manifest. A mismatch blocks ordinary Build even if the row count matches. An explicit override is available for unresolved metadata and atypical indexes; it resets when the unresolved issues or proposal change. A mismatched automatic index is not relinked. Manual mappings may still be used deliberately. The existing structural checks for valid positions, required tabs, and usable replacement-index link mappings remain in effect. Duplicate final filenames must be resolved before building a reusable manifest.
5. Build. The default revision ZIP includes the finished PDF, updated formula-driven prepIndex v3 workbook, `binder-manifest.json` with actual page ranges and `change-log.csv`. Turn off Revision ZIP for separate PDF and XLSX downloads. The new workbook defaults to Final order and can serve as the original prepIndex for the next revision. Retained documents keep their IDs and overrides; replacements receive a new ID even if the filename is unchanged. The change log records added, removed, moved, replaced and metadata-changed records against the original manifest (not a cumulative, tamper-proof audit trail).

Without a supplied prepIndex, existing metadata is reconstructed from detected index rows. Original filenames cannot be recovered reliably from a merged PDF, so the generated workbook uses clearly marked `[Recovered TAB n]` placeholder filenames and a Filename provenance column. These are not verified original filenames; incomplete metadata is flagged. New PDFs use their actual filenames. Keep the actual source workbook whenever possible.

### Verification

`npm test` runs the shared manifest tests and new insertion tests. The Chromium UI was smoke-tested using injected parsed record/index data, not actual PDF or XLSX parsing. A full production build and real PDF/XLSX round-trip require the installed dependencies (`npm install`, `npm run build`). Reorder, Sync, Split PDF and Split into Volumes have not yet been migrated to the lifecycle engine.

## v0.17.0 — shared manifest engine and Build revision output

This is the first lifecycle milestone. Build Binder now creates a reusable, formula-driven prepIndex v3 workbook and revision manifest. Insert, Reorder, Sync, Split and Volumes are not yet migrated to the new engine.

### Workflow

1. Continue importing existing prepIndex v2 workbooks, or import a newly exported v3 workbook. Header-row detection now handles the title row above the actual Binder Manifest headers. For v2, the exact raw basename is recovered if Excel TRIM collapsed repeated spaces, provided that the mapping is unambiguous.
2. Load PDFs and tabs; the imported workbook remains authoritative. Editing a content description as well as changing order now triggers preparation reconciliation.
3. If intentionally changing order or descriptions, choose **Export prepIndex draft** to capture the current arrangement. Review the workbook, update Word using Index Output columns B:C, save/reimport the revised workbook and load the revised index PDF. Draft export does not generate a PDF and is marked as draft.
4. Build. The default **revision ZIP** contains the completed PDF, a prepIndex v3 workbook, `binder-manifest.json` (including actual 1-based page ranges) and `change-log.csv`. Turn off the ZIP checkbox for separate PDF and workbook downloads (browser may prompt to allow multiple downloads). The old Export order to Excel remains available.

### Workbook

- Prep, Index Output, Binder Manifest and Rules are retained; Change Log and Validation are added. The exported workbook is newly generated, not a byte-for-byte copy of the original. Input filenames are basenames only, not full workstation paths; manual display/sort/tie overrides are carried forward when a matching imported record exists. Manual description edits are supported in column V. SheetJS CE writes formulas and cached values but not the original custom visual styling.
- Final Position (T) and Chronological Rank (R) are independent. By default `Prep!B3` is `Final`, so the workbook preserves actual positions. Change B3 to `Chronological` for chronological output, or edit T to a unique consecutive 1–N sequence. Recalculate and save in Excel before reimport. New inputs in Final mode need an explicit position. Invalid positions are flagged and omitted from output until corrected; the importer checks that the same set of records remains present.
- Standard filename formats, school year between December and January, month-only before day 1, undated at end, IEP-last tie rule (not IEP NOM), and manual exceptions are supported. Invalid prefixes and duplicate filenames are flagged. Without a prior prepIndex, the app derives metadata from filenames; review nonstandard filenames, and do not interpret an unchecked index as verified.
- Persistent document IDs are retained across reimports when available; initial IDs identify session records, not cryptographic fingerprints. The change log compares against the imported manifest only; it is not cumulative or tamper-proof. A mismatch override is recorded in the Validation sheet and JSON.
- ZIP generation uses a snapshot of the order, metadata, tab files and index at Build start. Draft export works even when the Build gate is blocked. To adopt the draft as authority, import it again; it does not silently replace the active manifest.

### Development and verification

`npm test` runs dependency-free Node tests of the shared engine (including formula construction/cached-value round trips with a SheetJS-shaped adapter). `npm install` then `npm run build` verifies the production bundle. Real Excel recalculation and the full browser/SheetJS integration should be smoke-tested locally. The engine lives in `src/manifest-engine.js` and is designed for reuse in upcoming Insert/Reorder/Sync/Volume changes.

## v0.16.0 — prepIndex v2 authoritative Build workflow

Build Binder can now import the upgraded `prepIndex_v2.xlsx` directly with **Import prepIndex v2**. The app reads the workbook's `Binder Manifest` sheet and treats its exact filenames/order as authoritative for the current Build session.

- Loaded content PDFs are exact-matched by filename and automatically reordered to the prepIndex `Order`.
- prepIndex Description and Date metadata populate the Build table.
- **Reapply prepIndex order** restores manifest order after a manual drag/order edit.
- The new **Preparation check** panel reports missing PDFs, extra PDFs, duplicate filenames, order drift, and unresolved `REVIEW` statuses from prepIndex.
- When an index PDF is loaded or replaced, its numbered Description/Date rows are automatically compared against prepIndex row-by-row. A correct row count alone is no longer enough: changed or reordered index text is surfaced as a mismatch.
- The normal Build button is blocked while an authoritative prepIndex/content/index mismatch remains unresolved. An explicit **Allow build despite unresolved prepIndex/index mismatch** checkbox is available for unusual cases.
- Build's final-order table now displays the prepIndex Date next to each Description, and exported final-order Excel files record the Date plus prepIndex source/override state.
- Existing **Match PDFs to index** remains available, but if it produces an order that conflicts with authoritative prepIndex, Preparation check catches the conflict before build.
- Generic JSON/Excel manifests remain supported through **Import other manifest**; using that path clears prepIndex authoritative/reconciliation state.

The intended normal workflow is now: `rename/date PDFs → prepIndex v2 → load PDFs/tabs → import prepIndex v2 → load Word-generated index PDF → verify green Preparation check → Build`.


## v0.15.3 — Protected/encrypted loose-PDF fallback

Loose PDFs added in Build Binder, Insert Documents, or Sync now use a three-step compatibility path: normal pdf-lib copy, a best-effort `ignoreEncryption: true` retry when pdf-lib identifies encryption, and (only if copying still fails) an explicit **Flatten & continue** prompt. Flattening is opt-in and affects only the problem file. It renders each page locally in the browser with PDF.js at approximately 200 DPI using printable annotation appearances, then inserts those rendered pages into a fresh metadata-neutral PDF. This is intended to automate the common “print signed PDF to PDF, then insert it” workflow.

Flattening preserves the visible rendered page appearance when PDF.js can display it, but intentionally sacrifices cryptographic signature verification, interactive form fields/links, vector/editable structure, and may sacrifice searchable OCR text. Password-required PDFs are not bypassed; they must still be unlocked/printed by the user. No document bytes are sent to a server.

## v0.15.2 — Positional TAB detection hardening

- Fixes occasional Insert/Reorder/Sync/Volumes position drift caused by ordinary content pages that merely mention text such as `TAB 26` being mistaken for physical divider pages.
- Physical TAB detection now favors sparse pages dominated by a TAB label and deduplicates competing candidates for the same printed tab number.
- Handles OCR/text-layer digit fragmentation such as `TAB 3 4` as printed `TAB 34` (similarly for other multi-digit tab numbers).
- Existing-binder editing workflows now generate TAB bookmark titles from the final positional number (`TAB 34`) rather than trusting an OCR-derived label that may have been truncated.
- The actual PDF tab pages and document content are still copied unchanged; this only hardens structural detection and generated navigation labels.

## v0.15.1 — Manual mapping preview fix

- Fixes the manual-index mapper opening with a black/empty preview on some PDFs by explicitly rendering against a white PDF-page background.
- Resolves the mapper's PDF source explicitly for both separately supplied/replacement indexes and indexes embedded in an existing binder.
- Validates embedded-binder page references before rendering and reports a visible preview error instead of leaving an unexplained black canvas.
- Keeps **Draw link region** available when the index renders successfully even if zero automatic regions are detected.
- Existing automatic mappings and raw-link reuse behavior are unchanged.

## v0.15.0 — Split a completed binder into two volumes

A sixth top-level **Split into Volumes** workflow can now divide an existing tabbed binder into two finished PDFs without first extracting every document.

- Open a completed binder and choose **Split after TAB N**.
- Existing physical green tab pages are preserved exactly, so original TAB numbering remains intact in both outputs.
- The app omits detected old master-index pages by default, since those entries would usually be stale after the binder is divided.
- Optional non-index front matter can be preserved in Volume 1.
- Supply an optional separate PDF index for Volume 1 and/or Volume 2. The app analyzes each supplied index, removes stale link annotations, and creates new links to the first content page after the corresponding TAB.
- A volume index may keep original numbering (for example rows 26–49 in Volume 2) or use volume-local numbering (1–24); the app detects either clean sequential convention.
- When enabled, each supplied volume index becomes the first bookmark named `INDEX`, followed by the original positional `TAB` bookmarks. All generated destinations use Fit Page.
- The two completed PDFs are downloaded together in a ZIP.

### OCR note

The tool does **not** OCR source PDFs. PDF.js reads text that already exists in the PDF's text layer for tab/index detection, while pdf-lib copies the original page content when splitting or rebuilding. Image-only scanned pages therefore remain image-only unless they were OCR'd before being opened in this app.


## v0.14.0 — Match loose content PDFs to a supplied index

Build Binder now includes an optional **Match PDFs to index** assistant. This is intended for building a binder from loose PDFs when the supplied index already defines the desired final order.

- Load the content PDFs and the finished index PDF as usual.
- Click **Match PDFs to index** in the Index & links panel.
- The app compares each numbered index Description/Date against the loaded PDF filenames and current descriptions.
- Matching is globally one-to-one: the proposal cannot assign the same PDF to two index rows.
- Common date-prefixed filenames such as `26.05.15 Email ...` are recognized for matching; the date prefix is compared separately when possible rather than being treated as part of the document title.
- Proposed matches are labeled Strong, Good, Review, or Uncertain.
- Every row has a PDF dropdown for manual correction. Choosing a PDF that is already assigned elsewhere swaps the two assignments so the mapping stays one-to-one.
- Nothing is reordered until **Apply order** is clicked. The Final binder order remains editable afterward with drag-and-drop, arrows, or direct position entry.
- The assistant currently requires exactly one sequential numbered index row per loaded content PDF. Atypical indexes should continue to use Manual mapping for links and manual content ordering.

This feature changes only content order. It does not alter the index artwork, the supplied tab PDFs, or the source content PDFs.

## v0.13.1 index-number detection fix

Automatic index parsing now infers the actual number-column alignment before accepting numeric row markers. This prevents numeric text at the beginning of a Description, such as `504 Plan`, from being misidentified as an extra index row.


## v0.13.1 — Sync Binder to New Index

This release adds a fifth top-level workflow, **Sync to New Index**, for updating an existing tabbed binder from a newly revised index and a set of new PDFs. The new index is treated as the intended final order; the old binder supplies existing content; newly supplied PDFs fill rows that do not align to old content.

- Open the existing binder, then load the new index PDF and any newly added documents.
- The app compares the old and new numbered index descriptions with sequence-aware fuzzy matching, so large blocks shifted by inserted rows remain aligned instead of being treated as unrelated documents. Date matches are used as an additional signal when available.
- Unmatched new-index rows are compared to the filenames of the supplied new PDFs. Existing filename conventions (`^` for `:` and `_` for `/`) are normalized for matching.
- Every proposed row remains editable through a Source dropdown. Automatic matches are labeled Strong, Good, Review, or Uncertain; manual overrides are labeled Manual.
- Each source PDF/content block can be used only once. Build is blocked for unassigned final rows, duplicate source assignments, unused newly supplied PDFs, missing positional tabs, or an index whose numbered rows are not sequential and unique.
- Existing binder documents that do not appear in the new index are never silently deleted. The app lists them and requires an explicit omission approval before Build is enabled.
- The new index replaces detected old index pages while unrelated front matter is preserved. Its Description links are regenerated to the first content page after each final positional tab, using Fit Page.
- INDEX is regenerated as the first bookmark followed by positional TAB bookmarks.
- If the new index creates positions beyond the original binder's tab count, extra tab PDFs are required just as in Insert Documents.

### Typical sync workflow

1. Open the old completed binder.
2. Add the updated index PDF.
3. Add the PDFs for newly inserted index entries.
4. Add any extra positional tab PDFs required by the larger final binder.
5. Review the proposed mapping. Correct any Review/Uncertain row with the Source dropdown.
6. If the new index intentionally removes old documents, review the omission list and approve it.
7. Build the synced binder.

This first Sync implementation intentionally requires parseable sequential numbered rows in both the old and new indexes because those descriptions are the evidence used for automatic structural comparison. Atypical/manual index mapping remains available in the existing Build, Insert, and Reorder workflows.



## v0.12.0 — Manual mapping for atypical indexes

This release adds a fallback index-link editor for indexes that do not fit the usual sequential No. / Description / Date table. Automatic parsing remains the default. Use **Manual mapping** only when the index structure is unusual or the automatic destinations need correction.

Manual mapping is available in **Build Binder**, **Insert Documents**, and **Reorder Binder**. It can:

- render the actual index/front-matter PDF page in a mapping dialog;
- start from automatically detected rows and, when available, raw existing link rectangles even when the numbered-row parser cannot understand the index;
- reassign a detected entry to any final tab position;
- mark a detected region as **Heading** or **Ignore** so no PDF link is created there;
- draw a new clickable rectangle directly over index text when no row was detected;
- extract the text inside a newly drawn rectangle when PDF text is available;
- allow non-sequential mappings and multiple entries pointing to the same tab position;
- preserve the normal Fit Page destination behavior;
- use manually identified existing index pages when creating the top-level `INDEX` bookmark.

The automatic parser and existing-link rectangle reuse behavior are unchanged when manual mapping is not applied. To return to the automatic interpretation while the mapper is open, use **Reset to automatic regions**.

### Manual mapping workflow

1. Load the index or existing binder as usual.
2. Click **Manual mapping** in the relevant Index panel.
3. Review the highlighted regions.
4. Change a region's Type to Link, Heading, or Ignore and choose the desired final position for links.
5. If an entry was not detected, click **Draw link region** and drag over the desired index text.
6. Click **Apply manual mapping**.
7. Build the binder normally.

Manual mapping is intentionally permissive. It does not require rows 1 through N or a one-to-one relationship between index entries and tabs. The only hard requirement is that every active Link region point to a valid final binder position.

## v0.11.1 — Text-sized index link geometry

- Existing index link rectangles are still reused exactly when the supplied index already contains usable link annotations.
- When a supplied/replacement index has no usable links, generated Description links now use the actual detected Description text footprint rather than approximately filling the entire middle table cell.
- Multi-line descriptions use the union of all detected Description text fragments, with small click-friendly padding. The generated rectangle is clamped to the detected row and kept out of the Date column.
- This is intentionally a narrow, reversible experiment; PDF splitting, tab positioning, bookmarks, Fit Page destinations, and binder ordering are unchanged.

## v0.11.0 — Reorder Binder workflow

A fourth top-level mode, **Reorder Binder**, supports rearranging the existing document blocks inside an already assembled tabbed binder without first splitting them to disk.

- Open an existing tabbed binder; the app detects physical TAB pages, front matter, content ranges, and numbered index rows using the same analysis used by Insert Documents.
- Existing content blocks can be reordered by drag-and-drop, ↑/↓ controls, or by typing a new final position. Moving original position 40 to final position 13 shifts the intervening content automatically.
- TAB pages remain positional assets. Moving the content originally under TAB 40 to final position 13 pairs that content with the existing physical TAB 13 page; the old TAB 40 page does not travel with it.
- Original positions and source page ranges remain visible in the reorder table for verification. A **Reset order** button restores the source order.
- The number of positions does not change, so no extra tab PDFs are required.
- An updated index PDF can be supplied with **Replace index PDF**. Its rows must reconcile exactly with positions 1 through N; detected old index pages are replaced while unrelated front matter is preserved.
- Existing or replacement Description-cell links are regenerated to the first content page after each final positional tab and use Fit Page destinations.
- INDEX remains the first bookmark when an index is detected/supplied, followed by fresh positional TAB bookmarks.
- If the original index is kept after content has been reordered, the app warns that its visible descriptions/dates are still in the old order even though its internal links can be refreshed.



## v0.10.1 — Replacement index in Insert Documents

Insert Documents can now accept an updated index PDF directly.

- Use **Replace index PDF** after defining the insertion/replacement operations.
- The replacement index is analyzed with the same numbered-row and Description-cell detection used by Build Binder.
- Its numbered rows must reconcile exactly with the finished binder positions (1 through N); a mismatch blocks the build rather than creating a plausible but incorrect index.
- When old index pages are detected in the existing binder, those pages are removed and the replacement index is inserted at the same front-matter location. Other front matter is preserved.
- If no old index pages are detected, the replacement index is inserted after the preserved front matter and immediately before TAB 1, with a warning.
- Existing link annotations in the supplied replacement index are removed and recreated against the finished binder. Each Description row points to the first content page after its positional tab and uses Fit Page.
- When bookmark rebuilding is enabled, the replacement index becomes the first top-level bookmark named `INDEX`; positional TAB bookmarks follow it.
- **Use existing index** clears the replacement and returns to the original v0.10.0 behavior.

## v0.9.1 filename-placeholder cleanup

- Imported filename/path descriptions now interpret the office-safe placeholders `^` → `:` and `_` → `/`.
- Generated PDF filenames remain Windows/macOS-safe because the existing filename sanitizer converts those restored description characters when producing a filename.
- Dotted date prefixes such as `26.05.15` are no longer mistaken for removable numeric ordering prefixes.

## v0.9.0 index/order workflow update

- A supplied Build Binder index PDF now becomes the **first top-level bookmark**, always titled `INDEX`, pointing to the first index page with Fit Page. Positional TAB bookmarks follow it when tab bookmark generation is enabled.
- The Split PDF bulk metadata dialog is now **Paste/import index** and accepts Word or Excel clipboard tables.
- Two-column `Filename/Description | Date` tables are supported without an explicit number column. When numbering is absent, row order is treated as positions 1 through N and must still reconcile exactly with the current output-section count before Apply is enabled.
- Two-column filename/path input is cleaned for the Description preview: surrounding quotes and folder paths are removed, `.pdf` is removed, `^` is restored to `:` and `_` is restored to `/`, and a simple leading numeric ordering prefix is removed. Dotted date prefixes such as `26.05.15` are preserved. The preview remains the verification step before applying anything.
- The same bulk metadata dialog can directly import `.xlsx`, `.xls`, `.csv`, or `.tsv`; the first worksheet/table is used.
- In Build Binder, the Order column is editable. Type a destination position (for example change item 40 to `13`) and press Enter or leave the field; that PDF moves to position 13 and the intervening PDFs shift automatically. Drag-and-drop and arrow controls remain available.


## v0.8.2 metadata cleanup

- Generated split PDFs, preserved tab PDFs, and rebuilt binders are created with pdf-lib automatic metadata updates disabled.
- The output no longer intentionally includes pdf-lib in the PDF `Creator` or `Producer` fields.
- Creation and modification timestamps are still written to generated PDFs.
- Source PDFs are loaded with metadata updates disabled as well; source metadata is not used to brand the generated binder.

## v0.8.1 usability update

- Added **Next tab** in the Split PDF preview. It jumps to the next marked/detected tab divider and scrolls that thumbnail into view.
- Compacted the desktop header, toolbar, panel headings, and current-section editor.
- Made the split workspace use the available browser viewport height, so the PDF preview grows on larger screens instead of staying fixed at 500px.
- The current section's Label, Description, Date, and Filename fit on one row on wider desktop screens.


A client-side PDF workspace for splitting combined PDFs, extracting physical tab divider pages, editing a document manifest, rebuilding binders with positional tabs, and adding clickable links from a supplied index PDF to the final document contents.

The intended deployment is a static website. Users do not need Python, Node, or any desktop installation. The PDF files selected by the user are read and modified in browser memory; this project does not include a server-side upload endpoint.

## Current workflows

### Split PDF

1. Open a local PDF.
2. Review pages in the thumbnail rail and preview pane.
3. Create divisions in either of two ways:
   - **Split after page** — makes a normal document boundary and retains the selected page.
   - **Mark as tab divider** — excludes that physical divider page from the content PDFs.
4. Optionally use **Detect tab pages** to find text such as `TAB 1` or `TAB A`.
5. Name the resulting documents in the current-section editor or manifest table.
6. Download a ZIP containing:
   - `documents/` — clean split content PDFs
   - `tabs/` — separately preserved divider PDFs, when enabled
   - `binder-manifest.json`
   - `binder-manifest.csv`
   - `binder-manifest.xlsx`

Tabbed-binder behavior intentionally omits unmarked front matter before the first tab divider. If leading pages should be retained as documents, make a normal split cut in that leading material.

### Manifest editor

Version 0.5 added a more complete editor layer:

- Edit Label, Description, Date, and Output Filename.
- The preview pane shows the manifest fields for the currently selected output section.
- Automatic filenames use the configurable template:

  `{order:02} - {description}.pdf`

- Supported filename tokens:
  - `{order}`
  - `{order:02}`
  - `{label}`
  - `{description}`
  - `{date}` (prepIndex-style filename prefix; display date is unchanged)
  - `{startPage}`
  - `{endPage}`
  - `{original}`
- Auto-generated filenames renumber when section order changes because a new split is inserted.
- Manually editing an individual filename locks that filename. **Apply template to all** clears those manual locks.
- Validation warns about blank descriptions, filename sanitization, unusually large sections, duplicate content filenames, and duplicate preserved-tab filenames. Duplicate filenames block splitting because they would collide inside the ZIP.
- Auto-generated filenames are normalized for conservative Windows/macOS compatibility and capped at 120 characters including `.pdf`. Descriptions themselves are never shortened.

### Excel round trip

The app can export the split manifest as `.xlsx` and import edited `.xlsx` or `.json` manifests.

When a source PDF is already open, spreadsheet import updates the current sections by **Order** and applies Label, Description, Date, and Filename. Spreadsheet edits to page/boundary columns do not alter source-PDF split points. This is deliberate: page extraction remains controlled by the visual markers in the app.

The workbook includes a `Manifest` sheet and an `Instructions` sheet.

### Build Binder

1. Add content PDFs.
2. Optionally add supplied tab PDFs.
3. Tabs are positional assets: first tab = position 1, second tab = position 2, etc.
4. Reorder content PDFs with the arrow buttons or drag handles.
5. Edit the content description for future index/manifest use.
6. Import a JSON or Excel manifest to restore filename order and descriptions when filenames match.
7. Export the final binder order to Excel if desired.
8. Build and download the merged binder PDF.

If positional tab insertion is enabled, the app requires at least as many tab PDFs as content PDFs. Extra tab PDFs are allowed and ignored.

### Tab bookmarks (v0.6)

When supplied positional tabs are loaded, the app uses PDF.js to inspect each tab PDF for an existing document-outline/bookmark title. The Build Binder table shows the title it found.

- If an existing bookmark title is readable, that title is reused.
- If the tab PDF has no readable bookmark, the filename without `.pdf` is used as the fallback title.
- **Create bookmarks for positional tabs** is enabled by default when tab insertion is active.
- On rebuild, the app creates a fresh top-level bookmark for each inserted positional tab, pointing to the exact tab page in the newly merged binder.
- The original bookmark object/destination is not copied, because its page reference belongs to the source PDF; only the useful title is reused.
- The final-order Excel export includes a `Bookmark Title` column and records whether tab bookmarks were enabled.

This bookmark creation uses pdf-lib's low-level PDF outline objects because pdf-lib does not expose a high-level bookmark API.

### Supplied index PDF + internal links (v0.7.1)

The Build Binder screen can now accept a separate index PDF that is inserted at the very front of the final binder. The intended index layout is the office's regular three-column Word/PDF table: numbered row, Description, and Date.

- PDF.js extracts positioned text from every index page and looks for numbered table rows.
- If the supplied index already contains link annotations, their rectangles are reused when they line up with detected rows; otherwise the app sizes the clickable rectangle to the detected Description text footprint, with small click-friendly padding.
- The mapping is positional: index row 1 -> content PDF at binder position 1, row 2 -> position 2, etc.
- The link destination is the **first page of the content PDF**, not the green positional tab immediately before it.
- Any existing Link annotations on the copied index pages are removed before new links are written. This avoids carrying stale destinations from an older binder into the rebuilt binder.
- For this first version, linked-index creation requires exactly one detected row numbered 1 through N for each of the N loaded content PDFs. If detection/counts do not match, Build is disabled until index linking is turned off or the inputs are corrected.
- Multi-page indexes are supported as long as the numbered rows can be extracted as text. Scanned/image-only index pages are not yet supported because this version does not include OCR.

The Index & Links table previews the detected Description/Date text and shows which current binder position each index row will target. Reordering content PDFs updates those destinations automatically.


## Paste/import index metadata (expanded in v0.9.0)

The Split PDF manifest includes **Paste/import index** for bulk naming. It supports the office's three-column Word index (`No.`, `Description`, `Date`) and simpler two-column Excel lists (`Filename/Description`, `Date`).

- Copy table rows in Word or Excel, open **Paste/import index**, click the paste box, and use Ctrl+V/Cmd+V; or import an Excel/CSV/TSV file directly.
- The browser reads the clipboard's HTML table structure when Word supplies it. If that is unavailable, it falls back to tab-delimited or numbered plain text.
- Explicit numbering is validated when present. For two-column lists without numbers, positions 1 through N are inferred from row order. In either case, the preview must reconcile exactly with the N current output sections; missing, duplicate, extra, or blank-description rows block **Apply entries**.
- `Description` and `Date` populate the corresponding manifest fields. Positional tab labels remain `TAB 1`, `TAB 2`, etc.
- By default, filenames are regenerated from the current filename template after the descriptions are applied. This can be unchecked if existing filenames should remain untouched.
- The preview shows the proposed filename for each row and flags filenames that required cross-platform character replacement, Windows reserved-name handling, or truncation.
- The app uses a conservative 120-character filename limit (including `.pdf`) even though common filesystems may permit longer names, reducing problems with longer folder paths, ZIP extraction, sync folders, and document-management systems.
- Pasted descriptions are never truncated or sanitized; only filenames are modified.

## Libraries

- PDF.js — browser PDF rendering and text extraction
- pdf-lib — PDF page copying, splitting, and merging
- JSZip — ZIP output
- SheetJS (`xlsx`) — Excel import/export
- Vite — development and static production build

## Development

```bash
npm install
npm run dev
```

Production build:

```bash
npm run build
```

The static site is produced in `dist/`. `vite.config.js` uses a relative base so the build can be hosted under a subdirectory.

## Manifest schema

The current JSON manifest identifies itself as:

```json
{
  "schema": "pdf-binder-tool/6",
  "tabSemantics": "position"
}
```

Each section records its source-page range, boundary type, label, description, date, filename, and whether the filename came from the template or was manually set.

## Suggested next increments

- Manual correction tools for index-row/link rectangles when automatic table detection is imperfect.
- Automatic index-page generation from the final binder order and calculated pagination.
- Optional front-matter preservation as a named component rather than relying on a leading normal cut.
- Page-count calculation for loaded build PDFs so the final-order view can preview final binder pagination before assembly.
- Optional saved tab-library handling using the browser File System Access API where supported, while retaining download-based fallback behavior.



## v0.7.2 — Fit Page destinations

Generated navigation now uses the PDF `/Fit` destination type:

- Clicking a generated index Description link opens the first content page after its positional tab using **Fit Page**.
- Clicking a generated positional TAB bookmark opens that tab page using **Fit Page**.
- This controls the destination page zoom so the whole page fits in the viewer window; it does not force the PDF application into full-screen mode or hide its panels/toolbars.

No split, merge, ordering, index-detection, or bookmark-title behavior changed in this release.

## v0.7.1 fix

- Updated PDF.js cleanup to call `PDFDocumentLoadingTask.destroy()` rather than `PDFDocumentProxy.destroy()`.
- Cleanup failures are now isolated from index/bookmark analysis, so a cleanup API mismatch cannot falsely report that index detection failed.

## v0.10.0 — Insert Documents workflow

A third top-level mode, **Insert Documents**, supports editing an already assembled tabbed binder without first downloading all of its component PDFs.

1. Open the existing binder. The app scans for physical `TAB 1`, `TAB 2`, etc. divider pages using PDF.js text extraction.
2. Pages before the first detected TAB are preserved as front matter. Each TAB page remains a positional asset; the pages following it through the next TAB become that position's existing content.
3. Add one or more new content PDFs. For each PDF, choose a **final position** and one of two actions:
   - **Replace** — replaces the content occupying that final position while retaining that position's tab.
   - **Insert & shift** — creates a new position and shifts later existing content down.
4. Multiple operations are resolved against the finished binder, not sequentially against changing intermediate positions. Duplicate target positions are blocked.
5. Existing source tab pages are reused positionally. If insert-and-shift operations make the finished binder longer than the original, add extra tab PDFs named/mapped by position, such as `TAB 21.pdf`.
6. The Proposed Final Binder table shows the resolved order, source page ranges for retained content, whether a row is new/replaced/shifted, and the tab asset that will be used.
7. On rebuild, the app recreates top-level TAB bookmarks using Fit Page. If numbered index rows are detected in preserved front matter, an INDEX bookmark is also recreated at the detected index page.

### Index handling in Insert Documents

Existing internal index links are treated conservatively because edits can invalidate their destinations.

- Link annotations on detected existing index pages are removed during rebuild rather than copied blindly.
- If the existing index still has exactly rows 1 through N for the finished binder, **Create/refresh index links** can recreate the Description-cell links so they point to the first content page after each final positional tab.
- For changed indexes, use **Replace index PDF**. The replacement is validated against the finished binder, substitutes for the detected old index pages, receives fresh internal links, and becomes the `INDEX` bookmark.
- If an Insert & shift operation changes the number of positions, supplying a replacement index with the new row count is the recommended workflow.
- Replacement-only edits can still reuse the existing index when its visible Description/Date text remains accurate.

This first Insert Documents version intentionally requires extractable TAB labels. If a binder's physical tabs are image-only or cannot be reliably detected, use the existing Split PDF / Build Binder workflow where divider pages can be marked manually.
