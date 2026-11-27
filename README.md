# OfficeRoutines

Record edits in Excel, Word, or PowerPoint and replay them on the next batch
of files. Run a recipe from the terminal, the Office add-in, or an AI agent.
OfficeRoutines works with your existing OfficeCLI installation.

[Install](#install-and-check-your-setup) · [Try an example](#apply-the-weekly-sales-review-to-two-workbooks) · [Use with Recued](#use-officeroutines-with-recued) · [Remote MCP](#remote-mcp)

## Install and check your setup

Choose the package for your computer or build the CLI from source. The
Office add-in and desktop setup are in preview. Start with the CLI and
MCP for saved-file jobs and recipe replay.
[Apple Silicon Mac](docs/macos-release.md) · [Linux and Windows](docs/portable-install.md) · [Build from source](docs/getting-started.md#build-the-cli-from-source)

Once `ofrt` is on your PATH, check the build and the OfficeCLI executable
it found.

```sh
ofrt job version
ofrt job doctor
```

## Already use OfficeCLI?

Use `ofrt` with the same arguments you pass to OfficeCLI. It forwards the
command to your installed executable. [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI)

```sh
ofrt get report.xlsx /Sheet1/A1 --json
```

Existing scripts can keep calling `officecli` with an optional drop-in
alias. [Set up the alias](docs/getting-started.md#keep-an-existing-scripts-command-name)

### Apply the weekly sales review to two workbooks

The `weekly-review` recipe finds North and South by branch name, even
when their rows move between exports. Run the sample setup to create the
two workbooks and import the recipe, then apply it to both.
[Prepare the weekly sales example](docs/getting-started.md#replay-the-weekly-sales-example)

```sh
ofrt job apply --recipes office-example/recipes \
  --output office-example/checked-sales weekly-review \
  office-example/week-1.xlsx office-example/week-2.xlsx
```

The two verified copies in `office-example/checked-sales` show North and
South as **Reviewed**. The receipt reports the output files and the number
of cells checked. This command runs with Office closed.

### One apply call for a known recipe

An agent that knows the recipe name and file paths can apply it in one
tool call, including verification. In these examples, the recipe route
used one discovery call and one apply call through Recued with Qwen 3.7
Plus. Both routes produced the same verified cell values under the
workload's instructions.

| Weekly review | Individual OfficeCLI calls | Recipe tool calls with discovery | OfficeCLI tokens | Recipe tokens | Tokens saved |
| --- | ---: | ---: | ---: | ---: | ---: |
| One workbook, two edits | 4 | 2 | 154,052 | 97,831 | 36.5% |
| Two workbooks, six edits | 10 | 2 | 324,164 | 98,393 | 69.6% |

The two-workbook review took **4 model requests** with the recipe and
**13** with individual OfficeCLI commands. Each row compares one verified
run per route, with earlier attempts reported separately. The baseline
uses one OfficeCLI command per edit. OfficeCLI also supports batch commands.
The token totals include cached input.
[Workloads and measurement details](benchmarks/README.md#weekly-sales-review-with-an-ai-agent) · [Benchmark receipts](benchmarks/fixtures/weekly-review-measurements.json)

## Record and replay edits

Open the OfficeRoutines pane and record changes to a named Excel table
or to named text fields in Word or PowerPoint. Save the edits as a recipe,
then preview how it will apply to another document.
[Record in Excel](docs/live-excel.md#record-and-replay-edits) · [Record in Word and PowerPoint](docs/live-documents.md#record-and-replay-named-text)

## Repeat a job with new data

| Task | Where to start |
| --- | --- |
| Refresh an Excel report from a new export or fill a report template | [Reports and templates](docs/macos-release.md#refresh-a-report-or-create-one-from-a-template) |
| Highlight amounts that need review across sheets or workbooks | [Compare amounts](docs/macos-release.md#compare-two-amount-columns) |
| Fill Word templates, generate slides, or refresh a PowerPoint chart | [Word and PowerPoint jobs](docs/live-documents.md#fill-a-word-template-or-populate-a-deck) |
| Join, group, and transform data from CSV and XLSX files | [Saved data pipelines](docs/pipelines.md) |

The benchmarks include a finance dashboard built from three sheets and
an update to a large styled workbook.
[OfficeCLI user workflows](benchmarks/README.md#workflows-reported-by-officecli-users)

## Use OfficeRoutines with Recued

We built OfficeRoutines for Recued, a self-hosted gateway for choosing
which files, accounts, and tools your AI can use. Ask Recued to run the
weekly sales review in Chat. It can find the recipe by description, ask
you to approve the write, and record the result in your run history.

[Explore Recued](https://recued.com/) · [Install Recued](https://recued.com/get-started) · [Recued on GitHub](https://github.com/recued/recued) · [Connect OfficeRoutines to Recued](docs/mcp.md#connect-to-recued)

## Connect another MCP client

Connect any client that supports MCP over stdio. Set its command to
`ofrt` and its arguments to `job` and `mcp`. It can discover recipes,
apply them, and recover a stored run outcome.
[Local MCP setup](docs/mcp.md#connect-to-another-local-mcp-client)

An agent can also read and change Excel, Word, and PowerPoint files
element by element. A document open with its OfficeRoutines pane changes
on screen, as one transaction, and a closed file through a verified
working copy. Each change can be saved or kept on screen for review.
[Document tools](docs/mcp.md#read-and-edit-document-contents)

## Remote MCP

An agent on another computer can run jobs against allowed folders or
read, edit, and run recipes on connected Office documents. Start OfficeRoutines' HTTPS
listener on the computer with the files. For live edits, keep the
document's OfficeRoutines pane connected there.

Recued 26.11.26 supports local stdio and HTTPS with a certificate trusted
by the Recued server. Private HTTPS setup-file import requires a newer
Recued build with **Import MCP setup file** in **Connections**. The setup
file supplies the URL, bearer token, and private CA certificate.
[Set up remote MCP](docs/mcp.md#connect-a-remote-mcp-client)

OfficeRoutines is released under the [MIT license](LICENSE).
[Benchmarks](benchmarks/README.md) describe the OfficeCLI comparisons and
the saved-file and live Office qualification.
[Changelog](CHANGELOG.md) · [Report a security issue](SECURITY.md)
