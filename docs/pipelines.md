# Saved data pipelines

A pipeline reads tables from saved files, transforms the data, and writes
workbooks or CSVs. A JSON job defines the sources, steps, and outputs. Run
the same job with each new batch of inputs.

```sh
./bin/ofrt job run --inputs ./week-2 --output ./results benchmarks/jobs/combine-files.json
```

The example joins a named Excel catalog with two CSV layouts. It keeps
the latest transaction for each ID, finds unknown SKUs, and sums known
shipments by branch. It writes a summary workbook and separate branch
files. [Example job](../benchmarks/jobs/combine-files.json)

## Sources and types

1. Declare the source's column names and types.
2. Add entries under `files`. An entry can point to a file or to a folder
   with a filename `glob`. Folder entries read files in filename order.
3. In each entry, use `columns` to match the declared names to the file's
   headers.

For Excel, select a `sheet` or a named `table`. A table can change
location between runs. The job reads its data rows and skips the totals row.

| Type | Input and export |
| --- | --- |
| `text` | Exact text including leading zeros and case. |
| `integer` | Signed 64-bit whole numbers. |
| `decimal` | Exact scaled integers. Set `scale` to the number of decimal places. Values that exceed the configured precision or integer range fail the job. |
| `date` | ISO date text or whole Excel date serials using the workbook's date system. Exports use ISO dates. |
| `boolean` | True/false or 1/0. Excel exports use boolean cells. |

Use `nullable` to treat blanks as null. Excel exports write decimals as
formatted numbers when the scaled value fits 15 digits. Larger values
use exact text. CSV exports write fixed-scale decimal text.
OfficeRoutines reopens each result to check the saved values.

### Track where rows came from

Add a `provenance` mapping to the source. The mapping values become
column names.

```json
{
  "provenance": {
    "file": "source_file",
    "sheet": "source_sheet",
    "table": "source_table",
    "row": "source_row"
  }
}
```

- Saved paths use `/` separators. A file inside the input directory gets
  a path relative to that directory.
- Row numbers start at one and include the header. Saved Excel rows use
  worksheet coordinates. CSV rows count records. Live rows count from the
  table header.
- For live input, use `workbook` to include the connection name.
  Unavailable fields are null.

Filters and deduplication carry these fields through. Joins use the
right-column prefix for provenance fields from the right table. To keep
a provenance field in a grouped result, include it in the grouping keys.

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

### Write the results

In `outputs`, choose a named table and a new output path.

| Format | Settings |
| --- | --- |
| One workbook or CSV | Use a `file` ending in `.xlsx` or `.csv`. |
| One file per group | Set `folder`, `format`, and the `split_by` columns. The resulting `groups.json` maps group keys to files and row counts. |

Relative source paths start at the job file's directory or the supplied
`--inputs` path.

## Update a table in a saved workbook

Use an `update` output to write to a named table in a copy of a workbook.
The table can move or reorder its columns between runs.

### Update existing rows by key

Choose the result keys and map the result columns to the target table's
headers. Each result key must match exactly one row.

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

Add `sheet` inside `update` to require a specific worksheet. The mapped
values supply the edits. A null clears a cell. Formula cells and
duplicate or missing matches stop the job before publication.

OfficeCLI applies one batch to the copy. OfficeRoutines reopens it to
check the matched rows, typed values, styles, and table location. A batch
accepts up to 20,000 result cells and 8 MiB of serialized result rows.
Dates use ISO text. Large exact decimals use text.

### Fill a table with one row per record

Set `fill: true` in an `update` target and omit `keys` to replace the
table body with one row per result record. The named table in the master
provides the column names, cell styles, calculated columns, and totals.
The affected table area uses the same 20,000-cell limit. This applies to
saved XLSX copies.

### Add images to cells

Use `image_columns` inside `update` to write PNG or JPEG images as Excel cell
values. Each listed column is a non-key text column containing a path relative
to the input directory. The job stages the images within its scratch budget.
It follows the saved cell's image references and checks the embedded bytes and
cell style before publishing the new workbook. [Inspection job](../benchmarks/jobs/inspection-photos.json)

## Storage and repeat runs

The job opens each resolved saved file once. It streams each requested
worksheet once and distributes its rows to all the projections that need
them. Named tables on the same sheet share that scan. Large XLSX shared
string tables use a disk-backed index. Small files in an MCP session can
reuse cached projections after checking one content snapshot per file.

The `storage` block supports `auto`, `memory`, and `disk`. In `auto`,
the job moves its existing tables to disk when it fills the page budget.
Sorts and temporary query tables can use disk in any mode.

| Budget | Default | Covers |
| --- | ---: | --- |
| `memory_bytes` | 64 MiB | Initial SQLite page budget, up to 1 GiB. |
| `disk_bytes` | 512 MiB | Temporary database, sort files, shared strings, and live snapshots. |

SQLite has a separate allocation limit that adds a 16 MiB reserve to
the page budget. In disk mode, it counts at most 8 MiB of page cache
in that limit.

CSV records and XLSX rows have a 4 MiB record limit. The job streams XLSX
results into the final archive and split indexes one entry at a time.
Published files use separate space. The companion removes the temporary
workspace before publishing.

Receipts report `source_reads`, `worksheet_reads`, `scratch_peak_bytes`,
and `sqlite_memory_limit_bytes`. The SQLite limit covers its engine memory.
The [benchmark](../benchmarks/README.md#large-saved-inputs) also samples
process-tree RSS to capture the Go runtime, parsers, cache, and runner.
