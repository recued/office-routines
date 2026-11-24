# Saved data pipelines

A pipeline combines tables from saved files and produces editable workbook
or CSV outputs. Save the input mappings, steps, and output names in one JSON
job. Use the same job with the next batch of files.

```sh
./bin/officerelay job run --inputs ./week-2 --output ./results benchmarks/jobs/combine-files.json
```

[The example job](../benchmarks/jobs/combine-files.json) joins a named Excel
catalog with a folder of CSV exports and a second CSV layout. It keeps the
latest transaction for each ID, finds unknown SKUs, sums known shipments by
branch, and saves a summary workbook and separate branch files.

## Sources and types

A source declares column names and types. Each entry in `files` supplies a
file path or a folder path with a filename `glob`. Files from a folder are
loaded in filename order. Use `columns` to map the declared names to the
headers in that file. An Excel source can name a `sheet` or a `table`. A
named table can move to a different range while the job keeps the same
selection. Its totals row is excluded.

Add `"provenance":{"file":"source_file","sheet":"source_sheet","table":"source_table","row":"source_row"}`
to a source to include those coordinates in its rows. The names on the right
become output columns. A `workbook` field records the connection name for
live input. Saved file paths use `/` separators and are relative to the input
directory when the resolved file is inside it. Rows are one-based with the
header included. Saved Excel rows use worksheet coordinates, CSV rows count
records, and live rows count from their table header. Unavailable fields are
null. Provenance travels with each row through filters and deduplication, and
joins apply the usual right-column prefix. A grouped result can include these
columns as grouping keys.

| Type | Input and export |
| --- | --- |
| `text` | Exact text including leading zeros and case. |
| `integer` | Signed 64-bit whole numbers. |
| `decimal` | Exact scaled integers. Set `scale` to the number of decimal places. Values that exceed the configured precision or integer range fail the job. |
| `date` | ISO date text or whole Excel date serials using the workbook's date system. Exports use ISO dates. |
| `boolean` | True/false or 1/0. Excel exports use boolean cells. |

Use `nullable` to treat a blank source field as null. Excel outputs store
amounts as formatted numeric cells when the scaled number fits 15 digits
and as exact text for larger scaled values. CSV writes fixed-scale decimal
text. The companion reopens each result to check its saved values.

## Steps

Each step names its output table. Later steps and exports can refer to any
named result.

- `append` takes `inputs` with the same declared schema and preserves their
  order.
- `join` takes `left`, `right`, and `keys` made of left and right column
  names. Types and decimal scales must match. Join kinds include `inner`,
  `left`, `full`, `left_only`, and `right_only`. Matching duplicates
  produce all pairs and null keys have no match. Joined output prefixes the
  right columns with `right_` by default.
- `filter` takes an `input` and a list of `where` conditions. Specify each
  condition's `column`, `test`, and string `value`. Use `eq`, `ne`, `lt`,
  `le`, `gt`, `ge`, `is_null`, or `not_null`. A row must satisfy every
  condition. Null tests take no value.
- `deduplicate` takes an `input`, `keys`, and optional `keep` of `first`
  or `last`.
- `group` takes an `input`, optional key columns in `by`, and named
  `totals`. Use `count` for rows and `sum` with an integer or decimal column.
  An empty `by` produces a grand total. Sums are exact and use the declared
  scale. A total outside the 64-bit range stops the job.

Use `outputs` to save a named table to a `file` ending in `.xlsx` or `.csv`.
A split output specifies `folder`, `format`, and `split_by` columns. Its
`groups.json` maps group keys to files and row counts. All output paths are
new. Relative source paths start at the job file's directory or `--inputs`.

## Update a table in a saved workbook

Use an `update` output to put combined data into a named table in a copy of
an existing workbook. Identify the result keys and map the other result
columns to the target headers. The table can move or reorder its columns
between runs. Each result key must match exactly one existing table row.

```json
{
  "table": "totals",
  "file": "updated-report.xlsx",
  "update": {
    "path": "report-template.xlsx",
    "table": "Totals",
    "keys": ["branch"],
    "columns": {"branch":"Branch","shipments":"Shipments","total":"Amount"}
  }
}
```

Add `sheet` inside `update` to require a specific worksheet. Keys identify
rows. The other result columns supply values, and a null clears a cell.
Formula cells and duplicate or missing matches cause the job to fail before
the results directory is published. OfficeCLI applies one batch to the copy.
OfficeRelay reopens it to check the matched rows, typed values, cell styles,
and table location. The batch accepts up to 20,000 result cells and 8 MiB of
serialized result rows. Dates use ISO text and large exact decimals use text.

## Storage and repeat runs

The job opens each resolved saved file once. It streams each requested
worksheet once and distributes its rows to all the projections that need
them. Named tables on the same sheet share that scan. Large XLSX shared
string tables use a disk-backed index. Small files in an MCP session can
reuse cached projections after checking one content snapshot per file.

The `storage` block can choose `auto`, `memory`, or `disk`. Set
`memory_bytes` for the initial SQLite page budget and `disk_bytes` for
the temporary workspace. The defaults are 64 MiB and 512 MiB. In `auto`, a
full page budget moves the existing tables to disk. Sorts and temporary
query tables can use disk in any mode. SQLite has a separate allocation
limit that includes a 16 MiB reserve over the page budget. In disk mode,
it uses at most 8 MiB of page cache in that calculation. The memory page
budget accepts up to 1 GiB.

The disk budget covers the temporary database, sort files, shared strings,
and live snapshots together. CSV records and XLSX row data have a 4 MiB
record limit. XLSX results stream into the final archive and split indexes
stream one entry at a time. Published output files occupy their own space.
The companion removes the temporary workspace before publishing.

Receipts report `source_reads`, `worksheet_reads`, `scratch_peak_bytes`,
and `sqlite_memory_limit_bytes`. The SQLite limit covers its engine memory.
The [benchmark](../benchmarks/README.md#large-saved-inputs) also samples
process-tree RSS to capture the Go runtime, parsers, cache, and runner.
