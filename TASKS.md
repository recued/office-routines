# OfficeRoutines implementation tasks

OfficeRoutines should let someone combine data from CSV files, Excel workbooks,
and live Excel tables, then use the result in a workbook, document, or report.
Existing OfficeCLI users can install OfficeRoutines alongside their current
binary and choose a saved job for work they currently script or repeat by hand.

## Bootstrap completed

- [x] Initialize the independent Go repository and MIT license.
- [x] Check argument and stream passthrough on macOS with an installed
  OfficeCLI, including JSON reads, batch stdin, and a native failure.
- [x] Implement a saved shipment comparison with CSV/XLSX reads, multiple
  mapped sources, per-job input reuse, and a checked XLSX result.
- [x] Build three saved-file benchmark tasks with two versions of the inputs.
  Check all reference artifacts and pair the comparison job with OfficeRoutines.
- [x] Run the invoice and report jobs through OfficeRoutines. Check named targets
  across template changes, and publish all verified results in a new directory.

## Command compatibility

- [x] Qualify OfficeCLI passthrough with JSON reads, UTF-8 batch stdin, paths
  containing spaces, native failures, and interruption on macOS arm64 and
  Linux arm64. Cross-build for arm64 and amd64 on macOS, Linux, and Windows.
- [x] Qualify Windows ARM64 passthrough, Ctrl+Break, wrapper termination,
  and quoted writes through a batch launcher with OfficeCLI 1.0.163.
  The November 26 follow-up used the earlier 0.1.0-rc.14 build.
- [x] Extend the versioned saved job format beyond comparison to compose
  multiple operations and outputs. Keep job commands in the `job` namespace.
- [x] Expose a typed job tool over stdio MCP. Test side-by-side discovery
  with the installed OfficeCLI's MCP server on macOS.

## Multi-file data operations

- [x] Import CSV, saved XLSX worksheets or named tables, and folders of
  similarly structured exports. Save column mappings that can be applied to
  new files and support explicit types for identifiers, dates, and amounts.
- [x] Compose append, keyed join, unmatched records, filter, deduplication,
  grouped totals, and split outputs with documented duplicate behavior.
- [x] Carry optional source coordinates through typed tables and exports.
- [x] Add a shared, byte-bounded RAM cache keyed by saved file contents and
  projection. Offer a fresh read and reuse identical imports within jobs.
- [x] Consolidate different projections of the same saved file into one
  source read. Each live workbook now has one snapshot per job.
- [x] Spill the pipeline's table data to a byte-capped temporary database
  during import or transformation and remove it before publishing results.
- [x] Bound the pipeline's SQLite allocations, disposable files, and row
  buffers. Measure process-tree RSS and scratch use on large sequential
  and simultaneous jobs.

## Finished Office outputs

- [x] Create and update editable XLSX tables from combined data. Qualify
  comparison jobs with missing, fully matched, and partially matched records.
- [x] Bind typed fields and repeating rows to designated regions in existing
  Word templates. Generate one document per group and a register workbook
  from the same data.
- [x] Refresh a designated Word table and figure and a named PowerPoint chart.
  Test saved outputs against expected data and check that user-authored
  notes, paragraph styles, and unrelated tables and charts are retained.

## Live Excel

- [x] Implement an optional TypeScript Office.js add-in and a workbook-bound
  connection to the Go companion. Exercise mixed-source jobs and keyed
  writes with simulated Office hosts and the real transport.
- [x] Take a fresh live snapshot at the beginning of a job. Invalidate
  affected data on edits, recalculation, a write, or connection loss.
- [x] Enroll the Excel host once and automatically connect selected local
  workbooks whose panes start when the workbook opens. Verify opening a
  second workbook and restarting the companion on macOS arm64.
- [x] Use full file paths as workbook IDs with optional aliases. Add status,
  Disconnect, and Reconnect controls. Store enrollment and per-workbook
  preferences across restarts. Verify a fresh live read and write after
  relaunching Excel and the companion on macOS arm64.
- [x] Open a closed file with its OfficeRoutines pane when a change is kept
  on screen: name the add-in in the file's task pane part through the
  verified working copy, then open it. Verified with Word and PowerPoint
  16.115 on macOS arm64.
- [ ] Qualify native workbook path changes before relying on unattended
  replay across Save As. A file already open without its pane still needs
  the pane opened by hand: Office has no call that opens a task pane from
  outside it.
- [ ] Qualify supported desktop Office versions with two open workbooks,
  unsolicited changes, large-range reads, and an unattended run with Excel
  open. Include deployment and recovery instructions.

## Excel recipe recording and replay

- [x] Record edits in a selected named table through the Excel pane. Capture
  typed values before and after recording so multi-cell pastes and clears can
  be reviewed together. Resolve changes by row key and column name. Let the
  user save recorded values or expose them as recipe parameters.
- [x] Keep a versioned recipe library in the companion. From the pane, let
  users review and save recordings, manage recipes, select targets, preview
  matched rows, start runs, and inspect per-workbook results. Export recipes
  as versioned JSON for reuse on another machine.
- [x] Add named replay under `ofrt job apply`. Use the same recipe
  library and deterministic runner for the pane, CLI, and MCP so Recued can
  invoke saved recipes from schedules. Resolve paired workbooks through
  Office.js and selected saved XLSX files through OfficeCLI.
- [x] Support typed value updates and clears in existing named tables through
  both replay routes. Verify values after each write. Publish checked copies
  by default for saved files. An explicit `--in-place` run stages and verifies
  one closed workbook and checks its version under an OfficeRoutines file lock
  before replacing it.
- [x] Qualify capture of a single-cell edit, a multi-cell edit, and a clear in
  desktop Excel on Mac. Replay the same recipe against reordered tables in a
  paired workbook and saved files. Check output parity, repeat runs, missing
  and duplicate keys, changed inputs, and publication after a verified
  in-place edit.

## Mac release candidate

- [x] Preserve the source Excel date system in new recipes. Guard numeric
  runs before writing to a workbook with a different date system.
- [x] Add table and key selection, native file selection, durable pane run
  receipts, and an owner control that revokes Excel enrollment.
- [x] Qualify the signed Apple Silicon package with an isolated setup and
  upgrade. With 0.1.0-rc.2, verify desktop Excel recording in both date
  systems, a pane-started saved replay with a durable receipt, and four
  independently checked saved copies with Excel closed. Check that a batch
  with mismatched date systems publishes no copies.
- [ ] Exercise the native file chooser interactively and verify first-time
  certificate approval and pane activation from a clean macOS user account.
- [x] Choose the deployment method: the add-in is sideloaded on both
  platforms, from the Mac package and from the PowerShell install on
  Windows. Windows binaries are not code-signed.

## Comparison and release

- [x] Run all four saved-file workflow tasks with OfficeRoutines and with
  batched OfficeCLI reference jobs against the same versioned inputs.
- [x] Record verified outputs, setup time and calls, repeat time and calls,
  and sampled process-tree peak RSS in the saved-file benchmarks. Record
  tool digests and host details.
- [x] Run cold and repeated saved-file cases. Open the reference input
  workbooks in OfficeCLI resident mode in the session benchmark.
- [x] Run the independent desktop Excel fixture on macOS arm64 and record
  initial and repeat live timings and saved-file checks.
- [x] Verify the saved jobs on an initial and a changed second batch.
- [x] Assign the Recued pack to the peer session.
- [x] Package unsigned Windows x64 and ARM64 ZIPs with the per-user
  PowerShell installer.

Power Query provides examples of reusable file discovery, column mappings,
and merge operations. DuckDB provides a reference for processing larger data
with bounded memory and temporary disk. Office.js provides range access and
events for a connected workbook.

- [Power Query folder import](https://support.microsoft.com/en-us/excel/import-data-from-a-folder-with-multiple-files-power-query)
- [Power Query joins](https://support.microsoft.com/en-us/excel/get-started/merge-queries-and-join-tables)
- [DuckDB Excel support](https://duckdb.org/docs/current/core_extensions/excel)
- [DuckDB memory management](https://duckdb.org/2024/07/09/memory-management)
- [Excel add-in events](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-add-ins-events)
