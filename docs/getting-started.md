# Get started with OfficeRoutines

Install `ofrt`, check that it finds OfficeCLI, then replay the weekly
sales recipe. The example creates and checks two workbooks with Office
closed. [Try the weekly sales recipe](#replay-the-weekly-sales-example)

## Install from a release archive

Choose an archive for your operating system and processor. Compare its
SHA-256 hash with the entry for that file in the release's `SHA256SUMS`
before opening or extracting it.

| Platform | Install |
| --- | --- |
| Apple Silicon Mac | Open the DMG and copy **OfficeRoutines.app** to Applications. [Mac guide](macos-release.md) |
| Linux | Extract the archive and run `./install.sh` for a per-user install. [Linux guide](portable-install.md#linux) |
| Windows | Extract the ZIP and run the PowerShell installer. [Windows guide](portable-install.md#windows) |

To print the hash for a single download, pass its path to `shasum -a 256`
on macOS, `sha256sum` on Linux, or `Get-FileHash -Algorithm SHA256` in
PowerShell.

The examples use `ofrt` on your PATH. You can also use the executable's
full path. For a Mac app installed in Applications, the path is
`/Applications/OfficeRoutines.app/Contents/MacOS/ofrt`.

## Build the CLI from source

In a source checkout, use Go 1.26 or later.

```sh
go build -o bin/ofrt ./cmd/ofrt
./bin/ofrt job version
```

In PowerShell, build with `go build -o bin/ofrt.exe ./cmd/ofrt` and run
`./bin/ofrt.exe job version`. Add the `bin` directory to your PATH or
use the full path in the examples. For the optional Excel pane, follow
[Build and connect](live-excel.md#build-and-connect).

## Use your existing OfficeCLI

Use your existing OfficeCLI installation for Excel recipe replay and
jobs that use OfficeCLI to write documents. Some data jobs write their
outputs directly. [Install OfficeCLI](https://github.com/iOfficeAI/OfficeCLI#for-humans)

```sh
ofrt job version
ofrt job doctor
ofrt job doctor --officecli-path
```

`job version` reports the OfficeRoutines build. `job doctor` checks
OfficeCLI and reports the path and version it found, and the OfficeCLI
releases OfficeRoutines is tested with, now 1.0.143 to 1.0.163. It
warns about a release outside them: update an older one, and report
anything a newer one does differently. Use
`job doctor --officecli-path` when a script needs just that path.

If you have multiple OfficeCLI installs, set `OFRT_OFFICECLI` to the full
path to the executable you want. In a shell, use
`export OFRT_OFFICECLI=/full/path/to/officecli`. In PowerShell, use
`$env:OFRT_OFFICECLI = 'C:\Tools\OfficeCLI\officecli.exe'`.

Pass your usual OfficeCLI arguments to `ofrt`. For example, read cell
`A1` in a saved workbook.

```sh
ofrt get report.xlsx /Sheet1/A1 --json
```

`ofrt mcp` starts OfficeCLI's MCP server. `ofrt job mcp` starts the
OfficeRoutines MCP server. [Connect an MCP client](mcp.md)

### Keep an existing script's command name

On macOS or Linux, you can add a symlink named `officecli` in a separate
directory ahead of the original OfficeCLI on PATH. Pin the backend to the
path from `ofrt job doctor --officecli-path` before adding the alias.
Use the absolute path to your installed `ofrt` in the symlink.

```sh
export OFRT_OFFICECLI="$(ofrt job doctor --officecli-path)"
mkdir -p officecli-compat
ln -s /full/path/to/ofrt officecli-compat/officecli
export PATH="$PWD/officecli-compat:$PATH"
officecli job doctor --officecli-path
officecli get report.xlsx /Sheet1/A1 --json
```

The diagnostic should still print the original OfficeCLI executable.
On Windows, an `officecli.exe` wrapper supports multiline and long
arguments. Standard `.cmd` and `.bat` launchers that forward `%*`
directly also work within the Command Prompt argument limits.

## Replay the weekly sales example

The recipe marks North and South as **Reviewed** in the `Sales` table.
It uses the `Branch` column to find the right rows in both workbooks,
even when the rows are in a different order.

### Create the sample workbooks

From a checkout or extracted source archive, create the workbooks and
import the recipe into the example's own library. Use a new
`office-example` directory. These commands also work in PowerShell
with `ofrt.exe` on PATH.

```sh
mkdir office-example
ofrt create office-example/week-1.xlsx
ofrt batch office-example/week-1.xlsx --input examples/weekly-sales/week-1.json --json
ofrt save office-example/week-1.xlsx
ofrt create office-example/week-2.xlsx
ofrt batch office-example/week-2.xlsx --input examples/weekly-sales/week-2.json --json
ofrt save office-example/week-2.xlsx
ofrt job recipes --recipes office-example/recipes import weekly-review examples/weekly-sales/weekly-review.json
```

### Preview and apply the recipe

```sh
ofrt job apply --recipes office-example/recipes --preview weekly-review office-example/week-1.xlsx office-example/week-2.xlsx
```

The preview should show two matched rows and two cells in each workbook.
Replay the recipe to create verified copies in a new results directory.

```sh
ofrt job apply --recipes office-example/recipes --output office-example/verified weekly-review office-example/week-1.xlsx office-example/week-2.xlsx
```

### Check the results

Open the copies in `office-example/verified` or read them from the
terminal. Both should show North and South as **Reviewed** and West as
**Pending**. The source workbooks are in `office-example`. Use a new
output directory for each additional replay.

```sh
ofrt view office-example/verified/week-1.xlsx text
ofrt view office-example/verified/week-2.xlsx text
```

To run the sample in Recued, use the same recipe library in your MCP
connection. [Try a recipe in Chat](mcp.md#try-a-recipe-in-chat)

To make your own recipes, open the OfficeRoutines pane in Office.
[Record in Excel](live-excel.md#record-and-replay-edits) · [Record in Word and PowerPoint](live-documents.md#record-and-replay-named-text)

## Run a saved job

A job is a saved data transformation, such as joining exports or filling
a report template. A recipe applies recorded edits to matching rows or
named fields. Both use JSON files you can run again through the CLI or MCP.

Pass a job file, the location of its inputs, and a new output path. The
compare-exports example uses an orders workbook and shipment CSVs with
matching columns. [Compare exports job](../benchmarks/jobs/compare-exports.json)

```sh
ofrt job run --inputs ./week-2 --output ./outstanding.xlsx benchmarks/jobs/compare-exports.json
```

Relative input paths start at the job file's directory or the supplied
`--inputs` path. Use saved files on disk. If OfficeCLI keeps a workbook
open in a resident session, run `officecli save workbook.xlsx` so the job
sees those edits. Create the destination's parent directory first.

See the [desktop report guide](macos-release.md#refresh-a-report-or-create-one-from-a-template),
[Word and PowerPoint jobs](live-documents.md#fill-a-word-template-or-populate-a-deck),
and [saved data pipelines](pipelines.md) for more workflows.
For an existing installation, use the
[update notes](portable-install.md#update-an-existing-installation).
