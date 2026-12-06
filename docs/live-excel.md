# Run OfficeRoutines jobs against open Excel tables

Use the OfficeRoutines pane to read tables, record edits, or write to an
open workbook. Open the pane in each workbook the job uses. The companion
identifies workbooks by their full file path or an optional alias.

Live reads require ExcelApi 1.9. Typed table updates require ExcelApi 1.16.
The pane uses desktop Excel to read values, retrieve calculation results,
and write changes.
[Excel events](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-add-ins-events) · [Typed Excel cell values](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-data-types-concepts)

[Connect the pane](#build-and-connect) · [Compare amounts or run reports](#workbook-jobs) · [Record and replay](#record-and-replay-edits)

## Build and connect

The Mac package and Windows pilot can install the companion and test pane.
[Mac setup](macos-release.md#set-up-a-controlled-pilot) · [Windows pilot](portable-install.md#windows-office-test-panes)

To build from a source checkout, run these commands.

```sh
npm --prefix excel-addin ci
npm --prefix excel-addin run build
go build -o bin/ofrt ./cmd/ofrt
```

### Start the companion

The companion uses HTTP on loopback by default. Choose a private location
for its connection file.

```sh
./bin/ofrt job serve --addin ./excel-addin/dist --connection /private/path/office-connection.json
```

Use `http://localhost:8765/pane.html` in a test manifest for HTTP. The Mac
setup app generates a matching manifest.

For local HTTPS, use a certificate for `localhost` that Excel trusts.
Microsoft's `npx office-addin-dev-certs install` prints the certificate
and key paths after you approve trust. Start the companion with those
paths and a private location for the connection file.
[Microsoft development certificate instructions](https://learn.microsoft.com/en-us/graph/tutorials/office-addin)

```sh
./bin/ofrt job serve --transport https --cert /path/to/localhost.crt --key /path/to/localhost.key \
  --addin ./excel-addin/dist --connection /private/path/office-connection.json
```

### Connect Excel

1. Match the test manifest's transport and port to the companion. The
   checked-in manifest points to `https://localhost:8765/pane.html`.
   [Excel test manifest](../excel-addin/manifest.xml)
2. On Mac, copy the test manifest into Excel's `wef` directory and restart
   Excel. [Mac sideloading](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac)
3. Open the OfficeRoutines pane in a workbook. Enter the companion's
   pairing code and select **Connect**.

### Use the connection from the CLI or MCP

Pass `--excel /private/path/office-connection.json` to `job run` or
`job mcp`. For a supervised process, set `OFRT_EXCEL_CONNECTION` to
that path. The file grants access to the connected workbooks.
[Live editing through MCP](mcp.md#use-a-connected-office-document)

The companion listens on loopback and runs one Excel operation at a time
across workbooks. It removes the connection file on a normal shutdown.
On startup it can replace a stale file for the same origin.

## Reconnect after a restart

After enrollment, a workbook connects automatically when its pane opens.

| Pane control | What it does |
| --- | --- |
| **Connection** | Shows the connection status. |
| **Disconnect** | Pauses this workbook and remembers the choice when you reopen it. |
| **Reconnect** | Connects using the saved enrollment. |
| **Connection details** | Shows the ID and alias settings. An unsaved workbook has a temporary ID. |

Keep the same transport, host, and port across restarts. Start the
companion and open the workbook pane to resume.

On Mac, the default enrollment file for port 8765 is
`~/Library/Application Support/OfficeRoutines/excel-8765.enrollment`.
The companion imports an existing `.enrollment` file beside the
`--connection` file on its first startup. Use `--enrollment` to choose a
different persistent location.

To revoke enrollment, use **Forget Office enrollment** in the Mac app
or run `job forget-excel --excel` with the owner's connection file.
Use the new pairing code to connect the panes again.

Excel controls pane activation. For unattended opening, use trusted workbooks
with the OfficeRoutines pane configured to open with the file. The macOS test
used copies of a workbook saved with the OfficeRoutines pane open. Saved-file
jobs can run with Excel closed. [Managed workbook results](../benchmarks/README.md#managed-workbook-enrollment-on-macos)
[Excel task pane activation](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/automatically-open-a-task-pane-with-a-document)

## Use a workbook alias

Open the workbook's connection card, then **Connection details**. Enter an
optional shortcut and select **Save alias**. Changes
apply to the current connection when the workbook is connected. For aliases
configured by the companion, pass `--workbooks workbooks.json` with a mapping
to local workbook paths. Relative paths start at the JSON file's directory.

```json
{
  "catalog": "inventory/catalog.xlsx",
  "report": "reports/month-end.xlsx"
}
```

A configured alias always refers to its saved path. Other open workbooks can
connect using the same enrollment and their own paths. Use an alias when
Excel provides only a remote URL.

## Workbook jobs

### Compare amounts

Open **Jobs** in a connected Excel pane and choose **Compare amounts**.
Select the data cells in one Excel column and choose **Use selection**
for the first or second list. A single cell sets the first data row. Selecting
the entire column starts at row 2. **Column, rows, and file** lets you adjust the
starting and ending rows. Choose a saved XLSX for a list in another workbook.

**Compare amounts** counts occurrences of each exact signed amount at the selected
decimal precision. Compare lists in the same currency. Blank cells are
skipped. With two entries for an amount on one side and one on the other,
all three cells are candidates for review. **Amount counts agree** describes
the counts for the selected amounts.

**Highlight in this workbook** marks amount cells from the current workbook.
Use **Next marked row** to inspect the surrounding entries. Choose
**Review options → Clear review marks** to remove the comparison's formatting.
Save in Excel to keep the marks. **Save highlighted copies** uses saved XLSX
files and verifies that their amounts match the preview. **Export review list** writes an optional
CSV with counts and candidate cell locations. The job accepts up to 10,000
amount cells per list. Current-workbook selections can span up to 10,000 rows.

Save the job and select the next month's XLSX sources to reuse it. The
Mac app opens the same job in **Report jobs → Compare amounts**.

### Fill a template or refresh a report

Save the open report in Excel. In **Jobs**, choose **Fill template from
data** or **Refresh report**, then select a CSV folder or an XLSX source
and the destination table. Map the source columns, preview, and select
**Create verified copy**. You can rerun the saved job with Excel closed.
[Run a report job from the Mac app or CLI](macos-release.md#refresh-a-report-or-create-one-from-a-template)

### Fill template fields

Save a local XLSX template, then open **Jobs → Fill template from data →
Template fields**. Use **Add selected cell** to map a cell or **Add a cell
by name** to use a workbook-scoped name such as `CustomerName`. A mapped
cell accepts text, numbers, dates, or true and false. Format currency and
date cells in the template so Excel displays them as intended.

To fill a caption such as `Invoice for {{customer}}`, select the text
cell and choose **Replace {{placeholders}}**. Use the same input name
for the customer cell and caption to fill both from one value. Only the
selected cells receive substitutions, and OfficeRoutines keeps their
cell formatting.

1. Choose **Entered values** or **One row from a file**. For a CSV or
   a saved XLSX worksheet or table, use the column headers as input
   names. Choose a worksheet row number or CSV record number, counting
   headers as row 1 for a CSV. Leave it blank when the source has one
   data row.
2. To include line items, choose **Table data** and map the destination
   table columns.
3. Select **Preview**, check the cells and any table, and select
   **Create verified copy** to save a new workbook.

**Save job** keeps the mappings and any entered values for reuse.
Reopen it from the Excel pane to change the values or run the job with
Office closed from the CLI or MCP. [Run an Excel template job](#run-a-saved-field-job)

#### Run a saved field job

```sh
ofrt job report preview invoice.job.json
ofrt job run --output ./Invoice-1042.xlsx invoice.job.json
```

For example, a template with a named cell `CustomerName`, a currency
cell at `Invoice!F7`, and `Invoice for {{customer}}` at `Invoice!B1`
can use this job.

```json
{
  "version": 1,
  "kind": "table_report",
  "mode": "fill",
  "base": "InvoiceTemplate.xlsx",
  "fields": [
    {"source": "customer", "name": "CustomerName"},
    {"source": "amount_due", "worksheet": "Invoice", "cell": "F7", "type": "decimal", "scale": 2},
    {"worksheet": "Invoice", "cell": "B1", "interpolate": true}
  ],
  "field_values": {"customer": "Acme Ltd", "amount_due": "125.50"}
}
```

Use strings for entered values so IDs and decimal amounts retain their
original digits. Set `field_source` in place of `field_values` to read
one record, for example `{"file":"customers.xlsx","table":"Customers","row":5}`.
Pass `--inputs` to replace the source of a field-only job. When the job
also fills a table, `--inputs` replaces the table's source and
`field_source` selects the header record. [MCP job runner](mcp.md#discover-and-run-routines)

## Record and replay edits

### Write a total

1. Open **Recipes → Write total** and choose a source. For **Table
   column**, choose a header or use the column suggested from the current
   Excel selection. For **Table row by ID**, choose the ID and the columns
   to add. For **Worksheet range**, highlight the source cells and choose
   **Use selected range**.
2. Select a result cell outside the table in Excel and choose **Use selected
   cell**. Check the sheet and cell shown in the pane.

**Run now** writes the formula to the open workbook and checks its result.
**Add to recipe** puts the same SUM in the recipe editor. Once saved, the
recipe can run on the live workbook or on saved XLSX files.

Choose **Text** for an ID such as `019`. Open **More options** to enter
a result cell address or use a workbook-scoped Excel name.

For a one-off run on saved files, put the definition in `total.json` and run
`ofrt job write-total --output ./checked total.json ./report.xlsx`. [See the
JSON definition and MCP tool](mcp.md#write-a-total-in-one-call).

### Record one table

1. In a connected workbook, open **Recipes → Record a recipe**. Choose the
   table and a column with unique keys such as `SKU`.
2. Select **Start recording**, make your edits, then select **Stop and
   review**.
3. Check the before and after values. To supply a value during replay,
   give that change a parameter name. Add an optional description and save
   the recipe.

Recording captures text, number, and Boolean edits, including pastes and
clears, in one table. Keep the headers and key values fixed.

- Recording reads up to 10,000 table cells. A replay can edit up to 2,000
  cells across the matched rows and columns.
- Numeric keys and values require the same Excel date system on replay.
  Re-record older recipes that use numeric dates to capture the date
  system.

### Keep the final Excel selection

Select a contiguous range, or click a row number or column letter to select
the entire row or column. Choose **Record selection only**. To include a
selection with table edits, check **Keep the final Excel selection** before
**Stop and review**. When the selection covers the data cells of one table
column, OfficeRoutines can save the table and header names, such as
`Sales[Amount]`, and find the column again if it moves.

These recipes show **Requires live Excel** and run on an open, connected
workbook. Preview resolves the target range while leaving the current Excel
selection in place. A run verifies the selected range and any cell edits.
Saved-file replay can still target table columns by name for value edits.
An agent can also select and verify a range, column, or keyed row in a
connected workbook with one MCP call. [Select cells in Excel](mcp.md#select-cells-in-excel)

### Record a SUM for live or saved workbooks

1. Use **AutoSum** or enter a formula such as `=SUM(C7:F7)` or
   `=SUM(Sales[Amount])` in a regular cell outside an Excel table.
2. Select the result cell. In **Recipes → Record a recipe**, choose
   **Record SUM formula**.
3. Review the source and destination, then name and save the recipe.

A recipe can record several SUM formulas. In the review, select each
additional result cell in Excel and choose **Add selected SUM**. Each
formula writes to one destination cell. If the source covers a named table column's data cells,
OfficeRoutines finds that header again in each target, even if the column
moved. Choose a destination outside the source range, merged cells, tables,
and multi-cell formulas.

To follow a specific record after sorting, choose its Excel table and unique
key column before recording. Start with a formula such as `=SUM(C7:E7)`
whose source is inside one data row of that table. The review shows the
key and the source column headers. For example, it can sum `Jan`, `Feb`,
and `Mar` for text SKU `"007"`. Replay finds those headers even when they
are no longer adjacent. A missing key, duplicate key, or missing header stops
the run before it writes. Keyed row sources support live Excel (ExcelApi 1.16)
and saved XLSX replay through OfficeCLI.

Give a result cell a workbook-scoped Excel name such as `WeeklySalesTotal`
to let the recipe follow it when the report layout changes. When one visible
workbook name points directly to the selected result cell, the review uses
that name. Other destinations use the recorded sheet and cell address.
Preview shows where the name resolves. A missing name or a name that fails
to refer to one absolute cell in the workbook stops replay before writing.

Preview shows the resolved source cells, destination, and planned formula. Replay
writes the formula and checks the resulting
number. Use **This workbook** in Excel or **Saved XLSX files** through
OfficeCLI.

```sh
ofrt job apply --preview monthly-total ./north.xlsx ./south.xlsx
ofrt job apply --output ./checked monthly-total ./north.xlsx ./south.xlsx
```

### Add totals after table edits

Record the table edits and choose **Stop and review**. Select the result
cell of an existing SUM formula in Excel, then choose **Add selected SUM**
in the review. Repeat for each total and use **Remove** beside any formula
you want to take out of the draft. A SUM over one data row of the recorded
table follows the key column chosen for the edits.

During replay, OfficeRoutines checks the keyed rows and every formula
reference before writing. Use distinct destination cells outside all
recorded SUM source ranges. The run applies the cell edits, then calculates
the totals from the updated data. The receipt shows each resolved formula
and verified total. The combined recipe runs in an open workbook or on
saved XLSX files.

### Choose the row when you run a recipe

In the recording review, open **Row parameters** and name the input next to
the recorded key. For example, name the input for `Sales[SKU] "007"` `sku`.
That input controls every recorded edit and keyed SUM on that row. A row
whose parameter name is blank uses its recorded key.

In **Saved recipes**, enter the key before previewing or running. For text
keys, enter `019` directly. Numeric and boolean keys take a number or
`true` or `false`. The key must have the recorded Excel type. A missing or
duplicate key in a target workbook stops replay before it writes.

For CLI replay, save `{"sku":"019"}` in `row-input.json` and pass it with
`--parameters`. [Supply recipe inputs over MCP](mcp.md#supply-values-for-a-recipe)

```sh
ofrt job apply --parameters row-input.json --output ./checked quarter-total ./report.xlsx
```

### Apply the recipe

In **Saved recipes**, choose a recipe and a target under **Run on**. Use
**Preview targets** to see each matched key, resolved cell address, and
its current and proposed value alongside any planned SUM formulas. A
preview makes zero writes. For a large preview, the pane reports how many
edit details exceeded the response limit.

Choose **Apply this preview** to require the recipe, inputs, and workbook state
you just reviewed. A workbook edit or reconnect can invalidate a live preview.
Saved previews check the contents of each source workbook. If the preview is
out of date, **Preview targets** again before applying it.

The CLI gives you the same option. Review the first result, then pass its
`preview_id` with the same recipe, inputs, and source workbooks. Choose the
new output folder when applying saved files.

```sh
ofrt job apply --preview --parameters row-input.json quarter-total ./report.xlsx > preview.json
ofrt job apply --preview-id "$(jq -er .preview_id preview.json)" --parameters row-input.json --output ./checked quarter-total ./report.xlsx
```

For an in-place CLI replay, use `--in-place` when previewing and when applying.

| Target | How to apply |
| --- | --- |
| **This workbook** | Choose **Run in this workbook**. Save the verified edits in Excel. |
| **Saved XLSX files** | Choose the files and a new results location, or enter their full paths. Select **Run on saved files**. OfficeRoutines uses OfficeCLI to create checked copies. |

**Recent runs** shows up to 20 writes from the local recipe library.
For an unconfirmed run, inspect the workbook or output folder before
retrying.

### Share and export recipes

New Mac installations store recipes in
`~/Library/Application Support/OfficeRoutines/recipes`. The setup
reuses recipes in existing pilot profiles. Set `OFRT_RECIPES` or
pass `--recipes` to share another library across the companion, CLI, and
MCP server.

Export a recipe as JSON from the pane or with `job recipes show`. On the
other computer, run `job recipes import NAME recipe.json` to save it in
the local library.

Before rolling back to a release without recipe descriptions, run
`ofrt job recipes export-rollback ./rollback-recipes`. The export publishes
a new library of compatible recipe files and keeps the descriptions in the
active library. The export receipt lists recipes that require a newer runner
under `skipped_live_excel` and `skipped_sum`. Point the older CLI or MCP
server at the exported library with `--recipes ./rollback-recipes`.

### Replay from the terminal

```sh
ofrt job recipes list
ofrt job apply --preview weekly ./north.xlsx ./south.xlsx
ofrt job apply --output ./checked-weekly weekly ./north.xlsx ./south.xlsx
ofrt job apply --excel /private/path/office-connection.json --workbook report weekly
```

Use `--parameters values.json` with a JSON object holding the recipe's named
values. An explicit CLI `--in-place` replay takes one closed XLSX file. It
stages the edit, verifies readback, checks the source version under an
OfficeRoutines file lock, and replaces the original. [Mac recipe qualification](../benchmarks/README.md#excel-recipe-recording-and-replay-on-macos)

For a first saved replay, try the
[weekly sales example](getting-started.md#replay-the-weekly-sales-example).
The [MCP guide](mcp.md) covers recipe discovery, replay, and recovering a
run outcome after reconnecting.

## Read a named table

In a pipeline input, use `workbook` and `table` to point to an open table.
Use the full path or alias. The same job can also read saved files and
folders. [Configure pipeline inputs](pipelines.md#sources-and-types)

```json
{
  "workbook": "/Users/me/inventory/catalog.xlsx",
  "table": "StockCatalog",
  "columns": {
    "sku": "SKU",
    "product": "Product"
  }
}
```

Each job reads a fresh snapshot of each live table and uses it for all
column selections from that table. The companion reads in batches,
skips totals rows, and stages up to 64 MiB of live snapshots under the
job's temporary disk quota.

For numeric Excel date cells, set `date_system` to `1900` or `1904`.
ISO dates can be read directly. The `reads` receipt counts connected
workbooks, tables, and Office syncs.

Edits, calculations, sheet or table changes, and reconnection advance the
workbook version. An interrupted or invalidated snapshot fails the job
before a saved result is published. Open panes use their enrollment to
reconnect after a dropped connection.

## Update a named table by key

A pipeline can apply one live output. The target table must already contain
the keys. The other result columns are values to update. Use `columns` to map
output column names to existing headers.

```json
{
  "table": "totals",
  "live": {
    "workbook": "report",
    "table": "Totals",
    "keys": ["branch"],
    "columns": {"branch":"Branch","shipments":"Shipments","total":"Total"}
  }
}
```

Leave the saved output path blank for a live update. The job checks the
workbook connection and version, then verifies matched keys, target shape,
and formula cells before writing. It reads back the typed values and keys
before returning a receipt. It leaves other rows and columns in place.
Live patches support up to 2,000 input cells and 512 KiB of request data.
Dates written through a patch use ISO text.

The receipt describes an update in the open workbook. Use Excel Save to
persist it to disk. macOS may ask for approval when Excel needs access to a
new destination. Enrollment covers the OfficeRoutines connection. Excel still
uses the file permissions you grant in macOS.
[macOS App Sandbox file access](https://developer.apple.com/documentation/security/accessing-files-from-the-macos-app-sandbox)

If a connection closes before readback, inspect the
table before retrying. A closed pane or a different paired workbook gets a
new binding and requires a fresh job.

## Check against the saved-file route

The [native fixture driver](../benchmarks/native_excel.py) uses the same
versioned inventory and shipment data as the saved benchmark. It prepares
an Excel catalog, the CSV files, and a report with rows and notes to preserve.

```sh
python3 -m pip install -r benchmarks/requirements.txt
python3 benchmarks/native_excel.py prepare .benchmarks/native-excel-v3 --large-catalog
```

The large-catalog fixture places the repeat shipment SKUs at the end of a
4,100-row catalog. Their positions exercise multiple Excel range reads while
the expected summaries and report cells stay the same.

1. Open `initial/catalog-open.xlsx` and `initial/report.xlsx` from that
   directory. Connect them as `catalog` and `report`.
2. Run the `initial` case. Supply the actual installed Excel build. To record
   Excel and companion memory, pass `--rss-pid` for each process. The runner
   records which processes it sampled.

   ```sh
   python3 benchmarks/native_excel.py run .benchmarks/native-excel-v3 --case initial \
     --connection /private/path/office-connection.json --excel-build 'Excel build' \
     --out .benchmarks/native-initial
   ```

3. Save the report in Excel and verify the saved workbook against the live
   run's receipt.

   ```sh
   python3 benchmarks/native_excel.py verify-report .benchmarks/native-excel-v3 \
     --case initial --receipt .benchmarks/native-initial/receipt.json
   ```

4. Close the initial workbooks and connect the repeat workbooks using the same
   aliases. In the opened repeat catalog, change the SKU at the address
   printed during preparation to `X-00` and keep it unsaved. Repeat the run
   and saved report check with `--case repeat` and the new results directory.

The runner checks the saved exports against the same expected values on
both routes. It checks the live report with a separate snapshot and records
wall time, backend calls, and sampled RSS. The open catalog's saved hash
must stay unchanged during the run. `verify-report` reads the saved Excel
package independently of the adapter. With `--receipt`, it creates
`saved-report.json` beside the live receipt. The file records the hashes of
the live receipt, the report before the run, and the verified saved workbook.

The Go and TypeScript tests cover simulated Office responses and the live
transport. Both desktop cases passed on macOS arm64 with Excel
16.82.24021116, including the report saved by Excel in each case.
[Desktop benchmark results](../benchmarks/README.md#desktop-excel-on-macos-arm64)
