# OfficeRelay and OfficeCLI workflow benchmarks

The benchmark checks saved artifacts from four jobs using a first batch and
a changed second batch. The [versioned fixtures](fixtures/v3.json) describe
the source rows and expected outputs. Independent checks read the saved
Office packages after the process exits.

| Task | Inputs | Saved outputs and checks |
| --- | --- | --- |
| Compare exports | An XLSX order master and a folder with two CSV layouts | An XLSX workbook with exact order balances and statuses, including partial, missing, excess, and unknown shipments. The checker verifies that text keys keep their leading zeros. |
| Combine files | A named XLSX catalog table and a folder and file with different CSV layouts | One typed Excel summary, a CSV of unknown SKUs, and separate branch totals. The repeat inputs move the catalog table and replace a duplicate transaction. |
| Generate invoices | A Word template, an invoice CSV, and a line-item CSV | One named DOCX per invoice and an XLSX register. Check scalar fields, the number and content of item rows, exact cent totals, and the template's payment terms and paragraph styles. The repeat template moves the line table and reorders its columns. |
| Refresh an existing report | A CSV export and an existing Word report and PowerPoint deck | Update a named Word value and table and the referenced PowerPoint chart. Check both outputs, notes, styles, chart labels, and the other table and chart in the repeat template. |

## Run

```sh
python3 benchmarks/run.py --out .benchmarks/officecli-baseline.json
python3 benchmarks/run.py --task compare-exports --case repeat --rounds 3
```

The reference uses the installed OfficeCLI and small Python table operations.
It uses a batch per workbook or document edit. Use `--officecli` to pin the
executable. The timed portion includes reading, processing, and writing.
Fixture setup and saved-output checking occur outside the timed portion.
Each attempt receives a fresh copy of the same inputs. A receipt includes
input and output hashes, artifact checks, wall time, and reference OfficeCLI
call counts. The baseline uses standalone processes with the OfficeCLI
resident disabled. The repeat fixture tests reuse of the workflow with new
data. Both cases currently use cold processes.

## Candidate adapter

```sh
go build -o bin/officerelay ./cmd/officerelay
python3 benchmarks/run.py --task compare-exports --candidate ./benchmarks/relay.py --rounds 3
python3 benchmarks/run.py --candidate /path/to/relay-bench-adapter --rounds 3
```

The checked-in adapter runs all four jobs. Set `OFFICERELAY_BINARY` to
select a different candidate binary. Use fixture v3 for the current checks.
The preceding commits contain the v1 and v2 harnesses for earlier comparisons.

The adapter receives `--task TASK --inputs DIRECTORY --output DIRECTORY`.
It must run the corresponding OfficeRelay job and write the named results to
the requested new output directory. It receives the same OfficeCLI path in
`OFFICERELAY_OFFICECLI` and the same resident setting as the reference.
It can report its OfficeCLI call count in a JSON object on stdout. The runner
checks the independent expected outputs and records failed attempts. It uses
both execution orders across multiple rounds.

The input layout is documented by `prepare` in [run.py](run.py). The
candidate should use the same mappings and destinations for initial and repeat
inputs. The source workbook and CSV examples vary ordering and shape across
the two cases.

## Qualification work

Extend the same tasks with larger, independently generated cases. Report
process-tree peak memory, temporary disk, and candidate backend counts when
those measurements are implemented. Compare initial setup and repeat effort
on real jobs with their current OfficeCLI scripts or Power Query workflows.
Attribute time to the whole job and classify failed or incorrect outputs
before comparing speed.

A warm lane should run both tools with their supported reuse paths and record
input versions and cache hits. A separate native Excel lane should exercise an
open workbook with unsaved inputs, a write and fresh readback, and reconnect
invalidation. Use a freshly saved snapshot for the comparable OfficeCLI file
route and report any save, reopen, or import steps separately.
