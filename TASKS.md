# OfficeRelay implementation tasks

OfficeRelay should let someone combine data from CSV files, Excel workbooks,
and live Excel tables, then use the result in a workbook, document, or report.
Existing OfficeCLI users can install OfficeRelay alongside their current
binary and choose a saved job for work they currently script or repeat by hand.

## Bootstrap completed

- [x] Initialize the independent Go repository and MIT license.
- [x] Check argument and stream passthrough on macOS with an installed
  OfficeCLI, including JSON reads, batch stdin, and a native failure.
- [x] Implement a saved shipment comparison with CSV/XLSX reads, multiple
  mapped sources, per-job input reuse, and a checked XLSX result.
- [x] Build three saved-file benchmark tasks with two versions of the inputs.
  Check all reference artifacts and pair the comparison job with OfficeRelay.
- [x] Run the invoice and report jobs through OfficeRelay. Check named targets
  across template changes, and publish all verified results in a new directory.

## Command compatibility

- [ ] Qualify OfficeCLI passthrough with existing JSON readers, batch stdin,
  paths containing spaces, native failures, and interruption on Windows,
  macOS, and Linux. Keep OfficeCLI as the owner of legacy command behavior.
- [x] Extend the versioned saved job format beyond comparison to compose
  multiple operations and outputs. Keep job commands in the `job` namespace.
- [ ] Expose typed job tools over local MCP. Test side-by-side use with an
  existing OfficeCLI MCP installation.

## Multi-file data operations

- [x] Import CSV, saved XLSX worksheets or named tables, and folders of
  similarly structured exports. Save column mappings that can be applied to
  new files and support explicit types for identifiers, dates, and amounts.
- [x] Compose append, keyed join, unmatched records, filter, deduplication,
  grouped totals, and split outputs with documented duplicate behavior.
- [ ] Carry source provenance through the tables into jobs that need it.
- [ ] Reuse imported data within each job and add a shared, byte-bounded RAM
  cache keyed by input version and projection. Provide a fresh read option.
- [x] Spill the pipeline's table data to a byte-capped temporary database
  during import or transformation and remove it before publishing results.
- [ ] Bound and measure query scratch, read/write buffers, and overall
  working memory and disk during large and simultaneous jobs.

## Finished Office outputs

- [ ] Create and update editable XLSX tables from combined data. Qualify
  comparison jobs with missing, fully matched, and partially matched records.
- [x] Bind typed fields and repeating rows to designated regions in existing
  Word templates. Generate one document per group and a register workbook
  from the same data.
- [x] Refresh a designated Word table and figure and a named PowerPoint chart.
  Test saved outputs against expected data and check that user-authored
  notes, paragraph styles, and unrelated tables and charts are retained.

## Live Excel

- [ ] Implement an optional TypeScript Office.js add-in and a workbook-bound
  connection to the Go companion. Run the same supported table jobs against
  a reconnected workbook and a saved file.
- [ ] Take a fresh live snapshot at the beginning of a job. Invalidate
  affected data on edits, recalculation, a write, or connection loss.
- [ ] Qualify supported desktop Office versions with two open workbooks,
  unsolicited changes, large-range reads, and an unattended run with Excel
  open. Include deployment and recovery instructions.

## Comparison and release

- [x] Run all three saved-file workflow tasks with OfficeRelay and with
  batched OfficeCLI reference jobs against the same versioned inputs.
- [ ] Record artifact correctness, initial setup and repeat effort, wall time,
  backend calls, and process-tree peak memory. Freeze tool versions and the
  host environment for each paired result.
- [ ] Run cold and repeated saved-file cases and an independent live Excel
  qualification. Keep live results separate from the saved-file timings.
- [ ] Verify the same job succeeds on a fresh and a second batch, then assess
  whether trial users choose it for their next real run.

Power Query provides examples of reusable file discovery, column mappings,
and merge operations. DuckDB provides a reference for processing larger data
with bounded memory and temporary disk. Office.js provides range access and
events for a connected workbook.

- [Power Query folder import](https://support.microsoft.com/en-us/excel/import-data-from-a-folder-with-multiple-files-power-query)
- [Power Query joins](https://support.microsoft.com/en-us/excel/get-started/merge-queries-and-join-tables)
- [DuckDB Excel support](https://duckdb.org/docs/current/core_extensions/excel)
- [DuckDB memory management](https://duckdb.org/2024/07/09/memory-management)
- [Excel add-in events](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-add-ins-events)
