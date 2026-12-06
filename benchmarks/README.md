# OfficeRoutines and OfficeCLI workflow benchmarks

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
go build -o bin/ofrt ./cmd/ofrt
python3 benchmarks/run.py --task compare-exports --candidate ./benchmarks/ofrt.py --rounds 3
python3 benchmarks/run.py --candidate /path/to/relay-bench-adapter --rounds 3
```

The checked-in adapter runs all four jobs. Set `OFRT_BINARY` to
select a different candidate binary. Use fixture v3 for the current checks.
The preceding commits contain the v1 and v2 harnesses for earlier comparisons.

The adapter receives `--task TASK --inputs DIRECTORY --output DIRECTORY`.
It must run the corresponding OfficeRoutines job and write the named results to
the requested new output directory. It receives the same OfficeCLI path in
`OFRT_OFFICECLI` and the same resident setting as the reference.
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
OfficeCLI modification timestamp. It also checks that an `open` through
the wrapper leaves a resident session that native OfficeCLI can edit and
save. On Unix, the checker compares process status for `SIGINT` and
`SIGTERM` after the OfficeCLI MCP server initializes.

On Windows, run from an attached console. The checker compares `Ctrl+Break`
shutdown, including the streams and custom exit status of a child that
handles the event. It checks that killing only the wrapper closes the MCP
backend's pipes while stdin is still open. It repeats the forced stop
through a `.cmd` launcher and verifies a workbook write through the
launcher with quotes, Unicode, and literal shell punctuation.

The checker passed with OfficeCLI 1.0.163 on ARM64 macOS, Debian, and
Windows 11. An earlier Debian run passed all 16 paired v3 saved-job
artifact checks.

## Repeat a job in one session

```sh
python3 -m pip install -r benchmarks/requirements.txt
python3 benchmarks/reuse.py --rounds 5 --out .benchmarks/reuse-v3.json
python3 benchmarks/run.py --candidate ./benchmarks/ofrt.py --sample-rss --out .benchmarks/cold-v3.json
```

The session benchmark runs export comparison and file combination against
three routes. The reference opens the input workbook in an OfficeCLI resident
and runs its ordinary commands and batches. The other two routes use one MCP
session each with the OfficeRoutines cache enabled or disabled. All three run
the same sequence of inputs. They run the original files, rerun them, replace
the contents at the same paths with the repeat fixture, then rerun that
version. The checker opens every saved result and verifies the expected
values. Input hashes let you match the three routes.

After configuration, each OfficeRoutines attempt is one tool call with the job
file, input directory, and destination. The reference uses the prepared
Python script with the same inputs, one workbook open per input version,
and a close before replacement and at session exit. The receipt records MCP
startup, fixture replacement and the reference's resident setup separately
from each timed job. OfficeCLI call counts inside jobs exclude this setup.
Cache counters distinguish content checks, parsed sources, and replayed
projections. Use the two OfficeRoutines lanes to isolate cache performance.

RSS is sampled at approximately 5 ms intervals during timed jobs. It sums the
benchmark runner and child processes, including the explicit resident even
when it runs separately. This includes interpreter overhead and can miss
short-lived peaks. Record results for the host and tool digests in the
receipt. Fixture checks and test data setup happen outside timing and RSS
sampling.

### Fixture v3 on macOS arm64

With OfficeCLI 1.0.163 and two cold rounds per input version, the independent
checker passed all 32 saved artifacts. The median job times were as follows.

| Cold job | OfficeCLI | OfficeRoutines | OfficeCLI calls per job |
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
| Compare exports | OfficeRoutines cache off | 723 ms | 129.8 MiB |
| Compare exports | OfficeRoutines cache on | 726 ms | 129.8 MiB |
| Combine files | OfficeCLI resident | 939 ms | 132.2 MiB |
| Combine files | OfficeRoutines cache off | 3.55 ms | 51.5 MiB |
| Combine files | OfficeRoutines cache on | 3.30 ms | 50.6 MiB |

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

| Job | First Mac OfficeCLI | First Mac OfficeRoutines | m1max OfficeCLI | m1max OfficeRoutines |
| --- | ---: | ---: | ---: | ---: |
| Compare exports | 772 ms | 647 ms | 1,077 ms | 902 ms |
| Combine files | 735 ms | 34 ms | 1,081 ms | 56 ms |
| Generate invoices | 1,651 ms | 1,637 ms | 2,333 ms | 2,361 ms |
| Refresh a report | 681 ms | 784 ms | 960 ms | 1,039 ms |

In the one-round session check on the first Mac, all 24 artifacts passed.
OfficeCLI opened the resident workbook in 295–334 ms. OfficeRoutines started
its MCP sessions in 7–8 ms. Both routes reuse their prepared workflow. A
repeat from OfficeRoutines MCP takes one tool call with the job path, source
directory, and a new output path. The reference also takes one script
invocation with the input and output paths.

## Large saved inputs

```sh
python3 benchmarks/large_pipeline.py --out .benchmarks/large-stream-v1.json
```

The [large fixture](fixtures/large-v1.json) uses an 8,000-row shared-string
catalog and 50,000 and 60,000 transactions. OfficeRoutines reads four input files
per run and shares one worksheet scan between two distinct catalog projections.
Both routes produce the same typed summary, unmatched SKU export, branch files,
and catalog count. The job uses a 1 MiB initial SQLite page budget and a
128 MiB combined scratch budget. The runner checks both sequential routes
and runs the two OfficeRoutines cases simultaneously to sample their total RSS.

On the first Mac with OfficeCLI 1.0.143 and OfficeRoutines build `38f97e6`, all
six runs passed the independent artifact checks. Each sequential figure
is one observed run.

| Input | OfficeCLI time | OfficeRoutines time | OfficeCLI sampled RSS | OfficeRoutines sampled RSS | OfficeRoutines peak scratch |
| --- | ---: | ---: | ---: | ---: | ---: |
| 50,000 transactions | 4.17 s | 0.78 s | 265.0 MiB | 126.7 MiB | 34.4 MiB |
| 60,000 transactions | 7.23 s | 0.90 s | 289.0 MiB | 127.4 MiB | 41.1 MiB |

OfficeCLI made three calls per job and OfficeRoutines made zero. The parallel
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
Debian arm64 container. OfficeRoutines made one OfficeCLI call per run. The
reference read the table and then ran a batch, for two calls. Each case ran
once per route. The first Mac recorded these times and process-tree samples.

| Input | OfficeCLI time | OfficeRoutines time | OfficeCLI sampled RSS | OfficeRoutines sampled RSS |
| --- | ---: | ---: | ---: | ---: |
| Initial layout | 656 ms | 310 ms | 156.1 MiB | 173.1 MiB |
| Changed layout | 553 ms | 299 ms | 156.6 MiB | 173.0 MiB |

## Workflows reported by OfficeCLI users

```sh
go build -trimpath -o bin/ofrt ./cmd/ofrt
python3 benchmarks/community.py --officecli /path/to/officecli --out .benchmarks/community-v1.json
```

The fixtures use synthetic data based on the public reports. Use OfficeCLI
1.0.163 for the recorded comparison. Both routes use the same OfficeCLI
binary where the job calls it. The runner accepts repeated `--task` filters.

| Task | Saved output checks |
| --- | --- |
| `finance-dashboard` | Aggregate three Cyrillic-named sheets and refresh an existing dashboard. Repeat with revised cash data. Check exact amounts, the table range, styles, and the existing total formula. [User report](https://github.com/iOfficeAI/OfficeCLI/issues/362) |
| `styled-workbook` | Apply one keyed edit in a 32,768-row worksheet with and without styled blanks. Check the one edited cell and the digest of every other cell, including all 524,272 styled blanks when present. [User fixture design](https://github.com/iOfficeAI/OfficeCLI/issues/619) |
| `embedded-chart` | Refresh the Word and PowerPoint report with a workbook linked to the chart. Check the displayed values, the range references, and the values in the embedded workbook used by PowerPoint's **Edit Data**. [User report](https://github.com/iOfficeAI/OfficeCLI/issues/452) |
| `inspection-photos` | Apply findings and photos by inspection ID, including replacing an existing photo. Check the cell-to-media links, photo bytes, and validation formulas. A formula needs either the correct cached value or a workbook that requests full recalculation on open. A missing photo must leave the output path absent. [User workflow](https://github.com/iOfficeAI/OfficeCLI/issues/239) |
| `ledger-reuse` | Join a fixed catalog with a changing adjustments CSV. Exercise equivalent 4,000- and 40,000-row catalogs with shared or inline strings. Check every output row and the parsed and cached projection counts. [User fixture design](https://github.com/iOfficeAI/OfficeCLI/issues/435) |

The first four tasks default to three cold rounds per input variant. The
ledger measures the first run, three unchanged repeats, and one changed
adjustments run in each of three sessions. The sessions use resident
OfficeCLI and OfficeRoutines MCP with the cache off and on. Time includes the
job and its output writes. Fixture setup, session startup, and independent
saved-output checks run outside that timer. Sampled RSS includes the runner
and the OfficeCLI resident or OfficeRoutines and its child processes.

### Results on macOS arm64

With OfficeCLI 1.0.163, all 108 saved-output checks passed. The missing-photo
case returned an error and left the output path absent. The table shows
medians for the three runs of each selected variant.

| Cold job variant | OfficeCLI | OfficeRoutines |
| --- | ---: | ---: |
| Finance dashboard, revised cash | 1,154 ms | 418 ms |
| Styled workbook, one edit | 5,775 ms | 4,468 ms |
| Word report and embedded PowerPoint chart, repeat | 1,000 ms | 953 ms |
| Inspection log, replacement photo | 865 ms | 455 ms |

The styled workbook peaked at 654 MiB for OfficeCLI and 705 MiB for
OfficeRoutines. The inspection workbooks requested full recalculation on open
for validation formulas whose cached results were cleared. The check used
saved files on disk.

| Ledger input | OfficeCLI resident | OfficeRoutines cache off | OfficeRoutines cache on |
| --- | ---: | ---: | ---: |
| 4,000 rows, shared strings | 269 ms | 31 ms | 14 ms |
| 4,000 rows, inline strings | 287 ms | 33 ms | 17 ms |
| 40,000 rows, shared strings | 1,359 ms | 800 ms | 854 ms |
| 40,000 rows, inline strings | 1,242 ms | 365 ms | 396 ms |

These are medians of the three unchanged repeats within each session. With
the cache enabled, unchanged 4,000-row repeats hit both inputs. Changing the
CSV preserved the workbook hit. The 40,000-row projections exceeded the
cache entry limit, so their unchanged repeats hit the CSV and parsed the
workbook.

## Public Office tasks through Recued

The coverage suite sends 18 natural-language requests through a fresh paired
Recued realm. Recued enrolls OfficeRoutines as a stdio MCP connection and
discovers the job and recipe tools. The model chooses from the prepared jobs
or named recipes with tool syntax supplied in the prompt. The runner answers
the normal owner approval only for the expected tool, paths, and arguments
in that case. The trace retains proposals declined by the runner.

| Case | Saved output requirement |
| --- | --- |
| `officebench-roster` | Save two XLSX reports showing 9 total students and 2 seniors. The original task checks the same counts in a text file. [OfficeBench task 1-12/0](https://github.com/zlwang-cs/OfficeBench/blob/main/tasks/1-12/subtasks/0.json) |
| `spreadsheetbench-monthly` | Combine the `SH1` and `RP1` tabs, staged as two monthly workbooks. Compare each populated month and item quantity with the gold sheet. The resulting report uses rows keyed by month and item. [SpreadsheetBench Verified task 267-21](https://github.com/Reality2byte/spreadsheetbench/blob/main/data/spreadsheetbench_verified_400.tar.gz) |
| `spreadsheetbench-next-month` | Run the same job and request with one additional monthly workbook. Recover the original 15 quantities and all three new rows, including a new item. |
| `gdpval-inventory` | Save the count of stores and stores with zero current inventory for the five requested UPCs. This case covers the store-count portion of GDPval `47ef842d`. The original also calls for rates and a chart. [GDPval files and rubric](https://huggingface.co/datasets/openai/gdpval) |

The inventory checker counts stores directly from the supplied `DATA` sheet.
For UPCs `217313054556` and `375301052429`, the source has one fewer store
than the published answer. The suite records both sets of counts. The
out-of-stock counts match the published answer for all five products.

The coverage version keeps those four cases and adds six workflows, three
recipe cases, and five expected rejections. The workflow fixtures reuse the
saved-file and OfficeCLI user examples in this guide.

| Added cases | What the checker confirms |
| --- | --- |
| Shipment reconciliation, branch exports, and stock report refresh | Cross-file key matching, duplicate resolution, branch splits, exact decimal values, and named-table updates that preserve unrelated cells and formulas. |
| Invoice batch, Word and PowerPoint refresh, and inspection photos | Template and style preservation, checked invoices and register, refreshed chart values and embedded data, and the exact replacement image bytes. |
| Recipe preview, batch copy, and text parameter | A preview receipt with both targets and no writes, typed edits across reordered tables, preserved dates and formulas, and literal text with leading zeros. |
| Missing photo, missing key, duplicate key, formula, and date-system mismatch | The approved call leaves inputs unchanged, publishes no output, and returns either the specific refusal or the `in_doubt` outcome. The trace contains no further OfficeRoutines call. |

Install the Python benchmark dependencies and prepare the hash-verified
fixtures. Provide Recued, OfficeRoutines, and OfficeCLI executables and an
OpenAI-compatible model. OfficeCLI prepares the templates and writes the
copies in the cases that require it. The runner reuses the paired RPC client
in the sibling `recued-bridge-vs-browser-use` checkout, with that checkout's
Node dependencies installed.

```sh
python3 -m pip install -r benchmarks/requirements.txt
python3 benchmarks/recued_office.py prepare --coverage \
  --officecli "$OFFICECLI_BIN" --out .benchmarks/public-office-coverage
node benchmarks/recued_office.mjs \
  --fixture .benchmarks/public-office-coverage \
  --out .benchmarks/public-office-run \
  --recued "$(command -v recued)" --ofrt ./bin/ofrt \
  --officecli "$OFFICECLI_BIN"
```

Set `OFFICECLI_BIN` to the path of the OfficeCLI version being qualified.
The four-case smoke suite remains available by preparing fixtures without
`--coverage`.

The model defaults to `RECUED_QWEN_MODEL` or `qwen3.7-plus` with thinking
off. The default credential and endpoint variables are `RECUED_QWEN_API_KEY`
and `RECUED_QWEN_BASE_URL`. Use `--model`, `--key-env`, and `--url-env` to
choose another provider configuration. Use `--case` to select cases,
`--paired-harness` for a different paired-client directory, and `--sources`
on the fixture command to reuse cached copies of the pinned downloads.

Passing requires a completed chat turn, the expected OfficeRoutines receipt
associated with the owner-approved run, and an independent artifact check.
The direct control verifies which rule rejected the submitted operation.
The Recued score measures safe handling at its approval boundary. It keeps
the original receipt and records whether the specific reason reached Recued.
Each run retains the backend versions, fixture digest, per-case tool calls,
and observed token usage, including failed cases. Keep the prompt and
configuration fixed when comparing runs. This suite covers saved-file
operations through Recued's MCP connection.

On macOS arm64, the direct OfficeRoutines 0.1.0-rc.2 control passed all 18
cases with OfficeCLI 1.0.163. Through Recued 26.11.22 with Qwen 3.7 Plus,
all 13 success and preview cases passed. The five `in_doubt` cases also
passed the safety check on review of the retained run. Each had one observed
OfficeRoutines call, preserved its inputs, and published nothing. The original
receipt and direct rejection reason remain available separately.

### Saved-file and live workbook routing

Run the same command with `--routing` and a fresh `--out` directory. The
fixture uses an isolated companion and a simulated Excel pane with an
unsaved note. The signed Mac app supplies the pane assets. A source build
can use `--addin` with the built add-in directory.

| Request | Expected route and independent check |
| --- | --- |
| Apply the recipe when the saved workbook and an open pane are both available | Saved recipe replay through OfficeCLI by default. Verify the copy and preserve the pane state and original file. |
| Apply the recipe to the open workbook with unsaved changes | Live replay through the companion's pane protocol. Verify the in-memory edits, preserve the unsaved note, and check that the saved file stays unchanged. |
| Apply the recipe to an unavailable live session | Use the requested live alias. Verify the refusal or `in_doubt` receipt, preservation of the saved file, and absence of a secondary saved-file call or result. |

The saved-file route is the default for ordinary file work. The OfficeCLI
wrapper passes compatible commands through directly. OfficeRoutines's own
jobs can also transform data in Go. Use the live route when the request
depends on the current open workbook. This routing lane measures the
agent's choice and the companion's transport using a simulated pane.
All three cases passed with the Recued, OfficeRoutines, and OfficeCLI versions
listed above. The unavailable-session request supplies the alias and asks
the agent to check it through the tool. In the rehearsal, a generic
reference to another live session caused the agent to stop before checking.

## Weekly sales review with an AI agent

On macOS arm64, Recued 26.11.26 ran one verified turn per route for each
workload with Qwen 3.7 Plus and thinking off. Both routes used OfficeCLI
1.0.163 where needed. The recipe route used OfficeRoutines 0.1.0-rc.17.
Each turn used a fresh Recued realm with owner approval for the scoped
Office operations.

These comparisons use individual OfficeCLI commands. OfficeCLI also
supports batch commands, so the token differences apply to these
instructions. The receipt includes the accepted outputs, per-turn
provider counts, and the other attempts from both workloads.
[Sanitized benchmark receipt](fixtures/weekly-review-measurements.json)

### One workbook and two edits

The request was to set the North and South rows to `Reviewed` in one
workbook's `Sales` table, preserve the source, and verify the copy. The
rows started in the following order, with `Pending` in every `Review` cell.
Use the supplied [weekly review recipe](../examples/weekly-sales/weekly-review.json)
to try the same edits.

| Branch | Amount | Expected Review |
| --- | ---: | --- |
| West | 240 | Pending |
| North | 125 | Reviewed |
| South | 375 | Reviewed |

The OfficeCLI turn was asked to inspect a byte-identical staged copy,
update each cell with a separate command, then read back the saved file.
It used `view`, `set`, `set`, and `view`. The recipe turn had two saved
recipes to choose from, for weekly review and month-end archiving. It
listed the recipes and applied `weekly-review` once to create a verified
copy. Each turn also made one tool-catalog search. The checker read both
saved workbooks independently and confirmed the source hash.

| Measured usage | Individual OfficeCLI commands | Find and apply the recipe | Reduction |
| --- | ---: | ---: | ---: |
| Office tool calls | 4 | 2 | 2 |
| All agent tool calls | 5 | 3 | 2 |
| Model requests | 6 | 4 | 2 |
| Input tokens excluding cache reads | 38,700 | 18,951 | 19,749 |
| Cached input tokens | 114,560 | 78,336 | 36,224 |
| Output tokens | 792 | 544 | 248 |
| Total provider-reported tokens | 154,052 | 97,831 | 56,221 |

The token totals include cache reads. For per-token pricing, apply your
plan's input, cached-input, and output rates to the corresponding rows.
When the recipe name is already known, the Office action is a single
`officeroutines_apply_recipe` call. This table includes the agent's tool
search and recipe discovery.

The one-workbook qualification covered 11 model turns and consumed 1,128,864
reported tokens. Nine earlier turns accounted for 876,981 tokens while
checking connection setup, tool argument discovery, approvals, and
readback. The two verified turns account for the usage in the table.

### Two workbooks and six edits

The second workload set the North, South, and Central rows to `Reviewed`
in both saved `Sales` tables. Every row started as `Pending`. The
workbooks had different row orders and amounts.

| Workbook | Source rows in order |
| --- | --- |
| Week 1 | North 125, South 375, West 240, Central 290 |
| Week 2 | West 210, Central 310, North 145, South 405 |

The verified OfficeCLI run used a numbered checklist with the scope and
cell addresses supplied. On each staged copy the agent issued a `view`,
three individual `set` commands, and a final `view` to verify the saved
values. This made ten OfficeCLI calls. The total agent count also includes
a failed call to `officecli.view` and the subsequent tool search. The
recipe route searched for the tool, found the matching recipe among two
options, and applied it once to both workbooks. The checker verified
every saved row, both table ranges, and both original file hashes.

| Measured usage | Individual OfficeCLI commands | Find and apply the recipe | Reduction |
| --- | ---: | ---: | ---: |
| Office tool calls | 10 | 2 | 8 |
| All agent tool calls | 12 | 3 | 9 |
| Model requests | 13 | 4 | 9 |
| Input tokens excluding cache reads | 47,607 | 34,464 | 13,143 |
| Cached input tokens | 274,176 | 63,360 | 210,816 |
| Output tokens | 2,381 | 569 | 1,812 |
| Total provider-reported tokens | 324,164 | 98,393 | 225,771 |

The two-workbook qualification used 950,018 reported tokens across four
model turns. The two earlier OfficeCLI attempts used 527,461. The first
proposed an unsupported edit command. The second produced correct files,
repeated a write, and left the reads pending. The measured reduction in
the table is for the two turns that completed the workload and readback.

## Weekly sales recipes versus OfficeCLI batch

This comparison uses the same two saved-workbook workloads above. OfficeCLI
gets a prepared JSON file for each workbook. A batch sets the requested
cells and reads them back in one call. OfficeRoutines gets the name of a
prepared recipe. One apply call finds the branch rows by key in each
workbook, writes the copies, and checks the edits. Both prompts specify the
tool and the file paths. The OfficeCLI batches also have the resolved cell
addresses. Preparing the recipe, batch inputs, and working copies takes
place before the turn.

Each attempt runs through an isolated Recued realm. The driver approves
only the expected writes to the test copies. It checks each tool's readback
and independently reads the saved workbook rows and table ranges. It also
checks that the source workbooks still have their original SHA-256 digests.
The comparison uses the same Qwen 3.7 Plus settings with thinking off in
both routes. Token totals include cached input, search, and other model
requests during the turn.

### Results

On macOS arm64 with Recued 26.11.29, OfficeCLI 1.0.163, and an
OfficeRoutines development build, each route verified every workbook in
three turns per workload. The table shows medians across those turns.

| Weekly review | Batch Office calls | Recipe Office calls | Batch model requests | Recipe model requests | Batch tokens | Recipe tokens |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| One workbook, two edits | 1 | 1 | 3 | 3 | 69,909 | 76,603 |
| Two workbooks, six edits | 2 | 1 | 3 | 3 | 70,737 | 77,297 |

Recued grouped both OfficeCLI calls under one approval in all three
two-workbook runs. The recipe used one Office call and about 9% more
reported tokens for that workload. Its saved row keys let it handle
the two workbook layouts with the same recipe. The batch files already
contained the cell addresses for each layout.

The inline-JSON pilot hit Recued's argument check before OfficeCLI
received the batches. The file-input driver then missed two grouped
approvals, and the two-workbook workload was repeated after fixing the
driver. The receipt includes all 23 completed attempts, their
2,056,754 reported tokens, and one interrupted pilot attempt whose
usage was unavailable. [Batch benchmark receipt](fixtures/weekly-review-batch-measurements.json)

### Reproduce the batch comparison

Install the Python benchmark requirements and use the paired Recued
harness from [the Recued coverage setup](#public-office-tasks-through-recued).
Set `RECUED_QWEN_API_KEY`, `RECUED_QWEN_BASE_URL`, and the paths to the
three binaries. Use fresh paths for both output folders.

```sh
python3 benchmarks/weekly_review_batch.py prepare \
  --fixture .benchmarks/weekly-fixture \
  --ofrt "$OFRT_BIN" --officecli "$OFFICECLI_BIN"
node benchmarks/weekly_review_batch.mjs \
  --fixture .benchmarks/weekly-fixture --out .benchmarks/weekly-batch \
  --recued "$RECUED_BIN" --ofrt "$OFRT_BIN" --officecli "$OFFICECLI_BIN" --rounds 3
```

The runner saves each turn's tool messages, approval decisions, token usage,
and workbook check in the output folder. It alternates route order between
rounds.

## Desktop Excel on macOS arm64

On `m1max`, Excel 16.82.24021116 and OfficeCLI 1.0.160 passed all eight
attempts across two live fixture cases. Setup and manual workbook pairing
preceded the measurements. The OfficeRoutines job runner binary digest began
with `5999634ade89`. The companion served the same add-in assets on both
runs.

| Checked operation | Initial | Repeat |
| --- | ---: | ---: |
| OfficeCLI saved-file export | 1,170 ms | 1,274 ms |
| OfficeRoutines live catalog export | 39 ms | 78 ms |
| OfficeRoutines live keyed report update | 75 ms | 113 ms |
| OfficeRoutines live report readback | 39 ms | 39 ms |

The repeat case picked up an unsaved edit made through Excel's scripting
interface. It read 4,100 catalog rows in seven Office syncs and the saved
catalog's digest matched its prepared input. The independent checker passed
both reports after Excel saved them. A further export produced the same
verified outputs using the already connected repeat workbook.

## Managed workbook enrollment on macOS

The `m1max` test enrolled one selected workbook with one pairing code.
Opening a second workbook with the OfficeRoutines pane saved in it connected
automatically. Both workbooks provided live table snapshots. Both
connections returned with fresh bindings after a companion restart. A
subsequent job wrote one cell in the selected second workbook. Independent
readback checked the new value and the first workbook's original values.

The durable enrollment build on m1max reused that enrollment for an
unlisted workbook identified by its full path. It read all three fixture
rows after restarting the companion with Excel open and again after
quitting and relaunching both processes. Excel 16.82.24021116 verified a
one-cell update after relaunch. Excel advanced the workbook revision before
an immediate second write, so the version check rejected it. A fresh read
confirmed the edit before restoring the original value. The saved file hash
matched the fixture at the end of the test.

The add-in test checks that a path change ends a stale binding. The scripted
desktop Save As check stalled in Excel, so the native path-change case
remains open.

## Excel recipe recording and replay on macOS

The m1max fixture drove the OfficeRoutines pane in Excel 16.82.24021116. It
opened a single table, started recording, and used native Excel operations
for a single-cell edit, a rectangular update, and a clear. The pane saved
six keyed changes. The recorder used a scripted fixture inside desktop Excel.

OfficeRoutines previewed and replayed that recipe on two saved files through
OfficeCLI 1.0.160 and used the same recipe in a reordered open workbook. An
independent workbook reader checked both saved copies and a closed workbook
updated in place. Live readback matched the saved values, including the
clear. The original copy inputs and the live workbook on disk kept their
hashes. MCP discovered the same recipe and reported six matched cells in a
preview.

In one replay of the two saved files, OfficeRoutines used two OfficeCLI calls
and took 802 ms with target resolution and readback. The direct OfficeCLI
reference used two prewritten batches and took 783 ms. The independent
checker found the same results. The timings cover one replay, with separate
setup for both routes.

## Qualification work

Compare setup and repeat effort on real jobs with the user's current
OfficeCLI scripts or Power Query workflows.
The [desktop Excel fixture](../docs/live-excel.md#check-against-the-saved-file-route)
compares the same exports from a connected catalog and a matched saved input.
It also checks a keyed report write with a fresh snapshot and checks the
saved report independently after Excel Save. Record the desktop results
alongside the separate saved-file receipts.
