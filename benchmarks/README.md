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

## OfficeCLI passthrough

```sh
python3 benchmarks/passthrough.py --out .benchmarks/passthrough.json
```

The checker compares exit codes, stdout, and stderr byte for byte. It uses
a path with spaces, a missing workbook, and a UTF-8 batch on stdin. It
compares the saved workbook parts after both edits and normalizes the
OfficeCLI modification timestamp. On Unix, it also compares process status
for `SIGINT` and `SIGTERM` after the legacy OfficeCLI MCP server initializes.
On Windows, run the same checker from an attached console. It sends
`Ctrl+Break` to the test process group and compares the direct and wrapped
OfficeCLI results. A second probe checks that the wrapper collects both
streams and the custom exit status from a child that handles the event.

This passed with OfficeCLI 1.0.143 on macOS arm64 and in a Debian 13 arm64
container. In the same Debian runtime, all 16 paired saved-job attempts
passed the v3 artifact checks. Go cross-builds succeeded for arm64 and amd64
on macOS, Linux, and Windows. Windows runtime checks are pending.

## Repeat a job in one session

```sh
python3 -m pip install -r benchmarks/requirements.txt
python3 benchmarks/reuse.py --rounds 5 --out .benchmarks/reuse-v3.json
python3 benchmarks/run.py --candidate ./benchmarks/relay.py --sample-rss --out .benchmarks/cold-v3.json
```

The session benchmark runs export comparison and file combination against
three routes. The reference opens the input workbook in an OfficeCLI resident
and runs its ordinary commands and batches. The other two routes use one MCP
session each with the OfficeRelay cache enabled or disabled. All three run
the same sequence of inputs. They run the original files, rerun them, replace
the contents at the same paths with the repeat fixture, then rerun that
version. The checker opens every saved result and verifies the expected
values. Input hashes let you match the three routes.

After configuration, each OfficeRelay attempt is one tool call with the job
file, input directory, and destination. The reference uses the prepared
Python script with the same inputs, one workbook open per input version,
and a close before replacement and at session exit. The receipt records MCP
startup, fixture replacement and the reference's resident setup separately
from each timed job. OfficeCLI call counts inside jobs exclude this setup.
Cache counters distinguish content checks, parsed sources, and replayed
projections. Use the two OfficeRelay lanes to isolate cache performance.

RSS is sampled at approximately 5 ms intervals during timed jobs. It sums the
benchmark runner and child processes, including the explicit resident even
when it runs separately. This includes interpreter overhead and can miss
short-lived peaks. Record results for the host and tool digests in the
receipt. Fixture checks and test data setup happen outside timing and RSS
sampling.

### Fixture v3 on macOS arm64

With OfficeCLI 1.0.163 and two cold rounds per input version, the independent
checker passed all 32 saved artifacts. The median job times were as follows.

| Cold job | OfficeCLI | OfficeRelay | OfficeCLI calls per job |
| --- | ---: | ---: | --- |
| Compare exports | 1,241 ms | 833 ms | 3 and 2 |
| Combine files | 1,092 ms | 34 ms | 3 and 0 |
| Generate invoices | 2,568 ms | 2,485 ms | 6 and 6 |
| Refresh a report | 1,108 ms | 1,197 ms | 2 and 2 |

Five session rounds per task passed all 120 saved artifact checks. Each
round ran the four input states on all three routes. The table reports
medians on the two unchanged repeat states and the highest sampled RSS
across each lane.

| Job | Route | Repeat median | Peak sampled RSS |
| --- | --- | ---: | ---: |
| Compare exports | OfficeCLI resident | 851 ms | 164.2 MiB |
| Compare exports | OfficeRelay cache off | 723 ms | 129.8 MiB |
| Compare exports | OfficeRelay cache on | 726 ms | 129.8 MiB |
| Combine files | OfficeCLI resident | 939 ms | 132.2 MiB |
| Combine files | OfficeRelay cache off | 3.55 ms | 51.5 MiB |
| Combine files | OfficeRelay cache on | 3.30 ms | 50.6 MiB |

Every unchanged repeat hit all three comparison or all four combination
projections. After replacement, all projections were read and the new
expected outputs passed. The cache saved parsing across these fixtures. The
timings showed a 0.25 ms difference when combining files and the export
comparison still made two OfficeCLI calls to produce its workbook. A small
fixture establishes the job and cache behavior. Larger inputs will measure
the value of keeping parsed data in memory.

### Saved jobs across two Macs

Build `38f97e6` passed all 16 paired saved-job attempts on each Mac. Each
median covers the initial and changed fixture once per route. The first Mac
used OfficeCLI 1.0.143 and `m1max` used its installed OfficeCLI 1.0.160.

| Job | First Mac OfficeCLI | First Mac OfficeRelay | m1max OfficeCLI | m1max OfficeRelay |
| --- | ---: | ---: | ---: | ---: |
| Compare exports | 772 ms | 647 ms | 1,077 ms | 902 ms |
| Combine files | 735 ms | 34 ms | 1,081 ms | 56 ms |
| Generate invoices | 1,651 ms | 1,637 ms | 2,333 ms | 2,361 ms |
| Refresh a report | 681 ms | 784 ms | 960 ms | 1,039 ms |

In the one-round session check on the first Mac, all 24 artifacts passed.
OfficeCLI opened the resident workbook in 295–334 ms. OfficeRelay started
its MCP sessions in 7–8 ms. Both routes reuse their prepared workflow. A
repeat from OfficeRelay MCP takes one tool call with the job path, source
directory, and a new output path. The reference also takes one script
invocation with the input and output paths.

## Large saved inputs

```sh
python3 benchmarks/large_pipeline.py --out .benchmarks/large-stream-v1.json
```

The [large fixture](fixtures/large-v1.json) uses an 8,000-row shared-string
catalog and 50,000 and 60,000 transactions. OfficeRelay reads four input files
per run and shares one worksheet scan between two distinct catalog projections.
Both routes produce the same typed summary, unmatched SKU export, branch files,
and catalog count. The job uses a 1 MiB initial SQLite page budget and a
128 MiB combined scratch budget. The runner checks both sequential routes
and runs the two OfficeRelay cases simultaneously to sample their total RSS.

On the first Mac with OfficeCLI 1.0.143 and OfficeRelay build `38f97e6`, all
six runs passed the independent artifact checks. Each sequential figure
is one observed run.

| Input | OfficeCLI time | OfficeRelay time | OfficeCLI sampled RSS | OfficeRelay sampled RSS | OfficeRelay peak scratch |
| --- | ---: | ---: | ---: | ---: | ---: |
| 50,000 transactions | 4.17 s | 0.78 s | 265.0 MiB | 126.7 MiB | 34.4 MiB |
| 60,000 transactions | 7.23 s | 0.90 s | 289.0 MiB | 127.4 MiB | 41.1 MiB |

OfficeCLI made three calls per job and OfficeRelay made zero. The parallel
runs overlapped for 2.36 seconds and peaked at 161.1 MiB total sampled RSS
including the runner. Both stayed within their respective scratch budgets.

## Update an existing workbook

```sh
python3 benchmarks/workbook_update.py --out .benchmarks/workbook-update.json
```

The [job](jobs/update-workbook.json) applies the latest CSV change for each
item to a named table in a copy of the workbook. The second input moves the
table, reorders the columns, and changes the rows. The independent checker
verifies styles, formulas, unrelated cells, and the original template. It
checks booleans, a cleared cell, text with a leading equals sign, and an
amount that requires exact text storage.

With build `38f97e6`, both cases passed on both routes on two Macs and in the
Debian arm64 container. OfficeRelay made one OfficeCLI call per run. The
reference read the table and then ran a batch, for two calls. Each case ran
once per route. The first Mac recorded these times and process-tree samples.

| Input | OfficeCLI time | OfficeRelay time | OfficeCLI sampled RSS | OfficeRelay sampled RSS |
| --- | ---: | ---: | ---: | ---: |
| Initial layout | 656 ms | 310 ms | 156.1 MiB | 173.1 MiB |
| Changed layout | 553 ms | 299 ms | 156.6 MiB | 173.0 MiB |

## Qualification work

Compare setup and repeat effort on real jobs with the user's current
OfficeCLI scripts or Power Query workflows.
The [desktop Excel fixture](../docs/live-excel.md#check-against-the-saved-file-route)
compares the same exports from a connected catalog and a matched saved input.
It also checks a keyed report write with a fresh snapshot and checks the
saved report independently after Excel Save. Record the desktop results
alongside the separate saved-file receipts.
