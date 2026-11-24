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
  An empty `by` produces a grand total.

Use `outputs` to save a named table to a `file` ending in `.xlsx` or `.csv`.
A split output specifies `folder`, `format`, and `split_by` columns. Its
`groups.json` maps group keys to files and row counts. All output paths are
new. Relative source paths start at the job file's directory or `--inputs`.

## Storage and repeat runs

The job reads each identical file projection once. The default SQLite
workspace starts in memory and moves its loaded tables to disk as needed.
The `storage` block can choose `auto`, `memory`, or `disk` and set
`memory_bytes` and `disk_bytes`. The defaults are 64 MiB of database pages
in memory and 512 MiB for the temporary database file. The companion removes
the workspace before it publishes the results directory.

The page limits cover the workspace database. Query scratch, Office file
reader and writer buffers, and the total process memory are separate
qualification targets. The pipeline receipt records the actual workspace
mode, database size when staged on disk, and number of input projections
read.
