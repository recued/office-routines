# OfficeRelay

OfficeRelay is an independent, MIT-licensed Go companion for repeatable jobs
that combine several data sources and produce editable Office files. It uses
an installed OfficeCLI for compatible commands and template edits. The
[optional Excel add-in](docs/live-excel.md) connects open workbooks to the
same pipeline jobs.

## Build and use the wrapper

Building from source requires Go 1.26 or later.

```sh
go build -o bin/officerelay ./cmd/officerelay
./bin/officerelay --version
./bin/officerelay get report.xlsx /Sheet1 --json
```

OfficeRelay passes ordinary OfficeCLI commands through to the installed
`officecli`. Set `OFFICERELAY_OFFICECLI` to use a specific executable. The
wrapper installs alongside OfficeCLI. Local data pipelines can read and
write their results directly. This repository's MIT license covers
OfficeRelay's own code and fixtures.

## Run a saved job

Use a saved job file and set its input directory and new output path. Each
source declares the column headers it needs. CSV and saved XLSX worksheets
are supported.

```sh
./bin/officerelay job run --inputs ./week-2 --output ./outstanding.xlsx benchmarks/jobs/compare-exports.json
./bin/officerelay job run --inputs ./inventory --output ./combined-results benchmarks/jobs/combine-files.json
./bin/officerelay job run --inputs ./billing --output ./invoices benchmarks/jobs/generate-invoices.json
./bin/officerelay job run --inputs ./month-end --output ./updated-report benchmarks/jobs/refresh-report.json
```

- [Compare exports](benchmarks/jobs/compare-exports.json) joins an order
  master with multiple shipment files and writes an editable XLSX.
- [Combine files](docs/pipelines.md) composes typed table operations over
  saved XLSX sources and folders of CSVs. It can save several checked
  workbooks and split files from the same loaded tables. It can also update
  a named table in a copy of an existing workbook.
- [Generate invoices](benchmarks/jobs/generate-invoices.json) fills the
  `{{invoice_id}}`, `{{customer}}`, `{{date}}`, and `{{total}}` fields
  in a Word template. It adds line items to a captioned table with a header
  row and creates an Excel register. Use whole cents for unit prices and
  ISO date text for the issued date. Common invoice IDs become filenames.
  Other IDs receive deterministic portable names.
- [Refresh a report](benchmarks/jobs/refresh-report.json) sets a Word
  bookmark, updates a captioned Word table by row key, and refreshes a series
  in a named PowerPoint chart. The existing rows and chart categories
  identify the source keys to update.

Relative input paths use the job file's directory or the supplied input
directory. XLSX input reads saved worksheet values. Comparison publishes a
single checked file. Pipelines, invoice jobs, and report jobs publish a new
directory after checking the complete set. Create the destination's parent
directory first.

## Run jobs from a local MCP client

Start OfficeRelay as a stdio MCP server with `officerelay job mcp`. For a
client that uses `mcpServers`, configure the two servers side by side.

```json
{
  "mcpServers": {
    "officerelay": {
      "command": "/path/to/officerelay",
      "args": ["job", "mcp"],
      "env": {"OFFICERELAY_OFFICECLI": "/path/to/officecli"}
    },
    "officecli": {"command": "/path/to/officecli", "args": ["mcp"]}
  }
}
```

Call `officerelay_run_job` with the `job_path` and optionally with
`input_directory`, `output_path`, and `fresh`. It returns the same verified
receipt as `job run`. Use a new output path per run. The MCP process runs one
job at a time under the local account that starts it.

For live tables, give `job mcp` the connection file produced by `job serve`
using `--excel`. The same flag enables live tables in `job run`.

The MCP process retains parsed projections of small saved inputs in a 16 MiB
RAM cache. It checks the file contents before replaying a projection with
matching headers, worksheet, and named table. Source snapshots and cached
projections are individually limited to 2 MiB. Larger inputs use the normal
reader. Set `--cache-bytes 0` to disable the cache or pass `fresh: true` in a
tool call to parse the inputs again. Standalone `job run` starts with a fresh
reader every time.

Job receipts count `saved_snapshots` captured for cache version checks,
`source_reads` parsed, and `cache_hits` replayed. Jobs read saved workbook
values. Use `officecli save workbook.xlsx` to flush resident edits before a
saved-file job reads them.

## Implementation and measurements

The [implementation tasks](TASKS.md) define the initial release and the
requirements for saved files, live Excel, and qualification. The
[benchmark guide](benchmarks/README.md) describes the tasks and how to run
the OfficeCLI baselines.
