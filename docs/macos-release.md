# OfficeRoutines for Apple Silicon Macs

The Mac package includes the desktop app, the companion, and optional test
panes for Excel, Word, and PowerPoint. Use the pane to record or apply
edits in Office. Use the desktop app or CLI to work with saved files.
Install OfficeCLI separately for jobs that use it, including saved Excel
recipe replay. [Install OfficeCLI](getting-started.md#use-your-existing-officecli)

[Install and connect](#set-up-a-controlled-pilot) · [Replay a recipe](#record-and-replay) · [Work with reports](#refresh-a-report-or-create-one-from-a-template) · [Compare amounts](#compare-two-amount-columns)

## Set up a controlled pilot

1. Copy **OfficeRoutines.app** from the disk image to **Applications**.
   Open it and select **Check setup**. The app uses the same OfficeCLI
   lookup as `ofrt`, including Homebrew locations and the
   `OFRT_OFFICECLI` override.
2. Select **Start companion** to run it at login with a per-user
   LaunchAgent. Use **Stop** to pause it for the current login.
3. Open the Office app once to create its user container. In
   OfficeRoutines, choose **Install test pane** and select Excel, Word,
   or PowerPoint.
4. Reopen the Office app and open OfficeRoutines from **My Add-ins**.
   Choose **Copy pairing code** in the setup app, paste the code into the
   pane, and connect. Files in the same app can reconnect when their
   panes open. Office may ask for file or folder access.

New Mac pilots use HTTP on localhost. Both IPv4 and IPv6 loopback must
be available on the chosen port. The LaunchAgent remembers the transport,
including HTTPS on upgrades. Keep the same transport, port, and state
directory to reuse pane enrollment. A pairing code expires after ten
minutes or its first successful enrollment.

The test pane uses Microsoft's Mac sideloading path. Deploying to an
organization requires an approved add-in distribution method.
[Mac sideloading](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac) · [Microsoft deployment options](https://learn.microsoft.com/en-us/office/dev/add-ins/publish/publish)

In a connected pane, **Desktop app** opens the saved-file jobs
window. In the desktop app, **Open Office file…** opens an XLSX, DOCX,
or PPTX in its Office app. Workbook selections and results also offer
an open action.

### Upgrade an installed Mac pilot

Copy the new app to Applications and select **Start companion**. If the
companion is running, choose **Companion details → Apply companion settings**. The
setup keeps the pilot's certificate, recipes, and enrollment. It replaces
the earlier pilot's LaunchAgent with the OfficeRoutines service. Reinstall
the test pane in each Office app you use, then reopen Office to load it.
Point CLI scripts and MCP clients at the new app's `Contents/MacOS/ofrt`.
macOS may ask for folder access for the new app.

### Use HTTPS for the Mac pilot

For an HTTPS pilot, **Connection settings → Trust HTTPS certificate**
checks local trust for the localhost certificate and requests it if needed.
To switch a local pilot from HTTP to HTTPS, stop the companion and run
the following commands.

```sh
setup=/Applications/OfficeRoutines.app/Contents/Resources/companion.sh
OFRT_MAC_TRANSPORT=https /bin/bash "$setup" trust
OFRT_MAC_TRANSPORT=https /bin/bash "$setup" start
/bin/bash "$setup" install-test-pane
```

Run the matching install command for each app you use (`install-word-pane`
or `install-powerpoint-pane`). Reopen the apps and pair once at the new
origin. Use `OFRT_MAC_TRANSPORT=http` with `start` after stopping the
companion to switch back.

For an AI agent on another computer, see the HTTPS settings for the
separate MCP connection. [Remote MCP setup](mcp.md#connect-a-remote-mcp-client)

## Record and replay

1. Open **Record a recipe** in Excel. Choose the table and a column with
   unique keys, record the edits, and review the changes before saving.
2. In **Saved recipes**, select the recipe and choose **Saved XLSX files**.
   Select the workbooks and a parent folder for the new results directory.
   Close the source workbooks before running the saved-file replay.
3. Select **Preview targets**. Confirm the matched rows, then run the recipe.
   OfficeRoutines verifies the saved changes before publishing copies. You can
   also replay from a terminal while Excel is closed.

```sh
relay=/Applications/OfficeRoutines.app/Contents/MacOS/ofrt
"$relay" job recipes list
"$relay" job apply --preview weekly ./north.xlsx ./south.xlsx
"$relay" job apply --output ./checked-weekly weekly ./north.xlsx ./south.xlsx
```

Numeric recipes record the workbook's Excel date system. Replay across
different date systems stops if the bound recipe contains numeric keys or
values. For older recipes that target dates, record them again in the source
workbook. See [recording and replay](live-excel.md#record-and-replay-edits).

See [Word and PowerPoint jobs and recipes](live-documents.md) for named
text recording, template jobs, and chart refresh.

## Refresh a report or create one from a template

Select **Open jobs → Reports** in the desktop app. These jobs use saved
files and can run with Excel closed. You can also start a report job
from the pane when the workbook is open. [Jobs in Excel](live-excel.md#workbook-jobs)

| Choose | When to use it |
| --- | --- |
| **Refresh report** | Start from a working workbook and carry its notes and layout into a new copy. |
| **Update template rows** | Update existing rows by key in a copy of the saved master workbook. |
| **Fill template from data** | Create a row for each source record. [Fill a report template](#fill-template-from-data) |

Follow these steps to refresh a report or update existing template rows.

1. Choose the report workbook and select a CSV folder or a saved XLSX
   workbook as the data source. For XLSX, select a named table or a
   worksheet with headers in its first row.
2. Choose an existing named Excel table and map a key such as SKU to its
   source column. Map the columns to update and choose each value type. Use
   **Text** for IDs with leading zeros and ISO dates for date inputs.
3. Select **Preview** to check matched rows and sample cell changes.
   Select a source file link beside an unmatched row to locate the record.
   CSV record numbers count the header as row 1. For Excel sources the
   preview shows the worksheet and row number from the source workbook.
4. Select **Save job** to reuse the mapping. Select **Create verified copy**
   and choose a new XLSX path.

The named table must already contain one row per update key. Blank input
values clear mapped cells. Duplicate or missing keys and selected formula
cells prevent publication. Each run checks the selected inputs and reopens
the written copy to verify the mapped values and styles.

### Run the job on the next batch

Open the job again and choose the next data source. A saved XLSX job
remembers the sheet or table name, so a named table can move between
sheets. A report refresh can use a newer working workbook. Template
jobs use the saved master.

To run a saved job from the CLI or the MCP `officeroutines_run_job` tool,
pass the job file, replacement source, and a new XLSX output path. For
a job that reads an XLSX source, pass the replacement XLSX file in
`--inputs` or MCP's `input_directory`. To choose a newer working
report, use `--report` or MCP's `report_path`.

```sh
ofrt job report preview --inputs ./week-2 report.job.json
ofrt job run --inputs ./week-2 --output ./week-2-report.xlsx report.job.json
ofrt job run --inputs ./week-2 --report ./latest-report.xlsx --output ./refreshed.xlsx refresh.job.json
```

### Fill template from data

Choose **Fill template from data** when the report needs a row for every
record in the selected source. Select a named table in the master XLSX and
map the input columns. A blank table or a table with sample rows can be the
master. **Preview** shows how many rows the new report will contain and a
sample of values with their source records.

The fill replaces the sample data. Unmapped literal columns start blank,
and calculated columns, styles, and the totals row carry through to the
new table. A fill grows into available worksheet cells and keeps nearby
content in place. An occupied cell or overlapping table in the new area
stops publication. OfficeRoutines checks the new table range and written
cells and requests formula recalculation when the result opens.

Save the mapping to run future batches through the Mac app, CLI, or MCP.
Saved fill jobs use `"mode": "fill"` and map each input field in `values`.
For invoice headers and other cells outside the table, add [template fields
in the Excel pane](live-excel.md#fill-template-fields). Run that saved job
from the pane, CLI, or MCP.

## Compare two amount columns

1. Choose **Open jobs → Compare amounts**. Open a saved comparison or
   select two XLSX sources.
2. For each list, choose a sheet, an amount column, and the first data row.
   Leave the last row blank when the number of entries varies.
3. Select **Compare amounts** to see amounts with unequal counts. Choose
   a new folder for the highlighted copies. To reuse the comparison next
   month, select the new source files.

The same job JSON runs from the CLI.

```sh
ofrt job amounts preview ./month-end.json
ofrt job run --output ./month-end-review ./month-end.json
```

## Upgrade and recover

### Upgrade the app

Stop the companion and quit the setup app before replacing OfficeRoutines.app.
Open the upgraded app and select **Start companion**. For the pilot, rerun
**Install test pane** for each app you use and reopen it to load the new
manifest. The state directory defaults to
`~/Library/Application Support/OfficeRoutines`. It holds the certificate,
enrollment, recipes, and run receipts. Back up exported recipes as JSON.

### Check a run after reconnecting

Open **Recipes → Recent runs** to check the result. For an **Unconfirmed**
run, inspect the output folder or open document before retrying. A
verified saved run has passed readback. Save a verified live run in Office.

### Reset enrollment or remove the companion service

Use **Forget Office enrollment** to disconnect all open panes and rotate
enrollment. Use the new pairing code to reconnect. To remove the companion
service and keep your recipes and enrollment data, use the setup script.

```sh
setup=/Applications/OfficeRoutines.app/Contents/Resources/companion.sh
/bin/bash "$setup" status
/bin/bash "$setup" uninstall-service
```

Remove `OfficeRoutines-test.xml` from the Office app's `wef` directory to remove
its pilot manifest. Preserve a separate backup before deleting the state directory.
The companion writes diagnostics to `companion.log` in the state directory.
Keep its connection JSON, certificate private key, and enrollment file private.

## Build a release candidate

Build from the matching release tag on Apple Silicon with Go 1.26,
Node.js and npm, Python 3, and the Xcode command-line tools. The build
requires a Developer ID Application identity and a notarytool Keychain
profile. It signs, notarizes and staples both the app and disk image, and
writes the commit, source digest, artifact checksum, and notarization
receipts. [Apple's notarization guide](https://developer.apple.com/documentation/security/notarizing-macos-software-before-distribution)

```sh
git checkout --detach v0.1.0-rc.22
OFRT_CODESIGN_IDENTITY='Developer ID Application: Your Name (TEAMID)' \
OFRT_NOTARY_PROFILE='your-keychain-profile' \
/bin/bash macos/build.sh 0.1.0-rc.22
```

The optional second argument chooses a new output directory. The package can
use a different OfficeCLI executable via `OFRT_OFFICECLI`. For testing
the setup script in an isolated profile, set `OFRT_MAC_STATE` to an
absolute directory and `OFRT_MAC_PORT` to a free local port.
