# OfficeRelay

OfficeRelay is an independent, MIT-licensed Go companion for repeatable jobs
that combine several data sources and produce editable Office files. It uses
an installed OfficeCLI for saved-file operations. A planned Office.js adapter
will let the same table operations use an open Excel workbook.

## Build and use the wrapper

Building from source requires Go 1.26 or later.

```sh
go build -o bin/officerelay ./cmd/officerelay
./bin/officerelay --version
./bin/officerelay get report.xlsx /Sheet1 --json
```

OfficeRelay passes ordinary OfficeCLI commands through to the installed
`officecli`. Set `OFFICERELAY_OFFICECLI` to use a specific executable. The
wrapper installs alongside OfficeCLI and depends on the separately installed
binary. This repository's MIT license covers OfficeRelay's own code and
fixtures.

## Run a saved comparison job

The first job joins an order master with multiple shipment files. It accepts
CSV sources and saved XLSX worksheets. Each source declares its ID and
quantity headers. The job pools repeated shipment IDs and produces one
editable XLSX showing matched, open, and unexpected shipments. It verifies
the saved workbook before creating the requested output path.

```sh
./bin/officerelay job run --inputs ./week-2 --output ./outstanding.xlsx benchmarks/jobs/compare-exports.json
```

Use the [comparison job](benchmarks/jobs/compare-exports.json) as an example
of the input mappings. Source paths are relative to the job file or the
supplied input directory. XLSX input uses saved values from the named sheet.
The output path must be new.

## Implementation and measurements

The [implementation tasks](TASKS.md) define the initial release and the
requirements for saved files, live Excel, and qualification. The
[benchmark guide](benchmarks/README.md) describes the tasks and how to run
the OfficeCLI baselines.
