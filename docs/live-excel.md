# Run OfficeRelay jobs against open Excel tables

The optional task pane connects each workbook to the Go companion under an
alias you choose. Live inputs require ExcelApi 1.9. Typed table updates use
ExcelApi 1.16. Keep the add-in open in each workbook your job uses. The task
pane uses the installed Excel host for reads, calculation values, and writes.
[Excel events](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-add-ins-events) · [Typed Excel cell values](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-data-types-concepts)

## Build and connect

```sh
npm --prefix excel-addin ci
npm --prefix excel-addin run build
go build -o bin/officerelay ./cmd/officerelay
```

Use a certificate for `localhost` trusted by the Excel host. For development,
Microsoft's `npx office-addin-dev-certs install` command prints the certificate
and key paths after you approve local certificate trust. Create a private
directory for the connection file and start the companion with those paths.
[Microsoft development certificate instructions](https://learn.microsoft.com/en-us/graph/tutorials/office-addin)

```sh
./bin/officerelay job serve --cert /path/to/localhost.crt --key /path/to/localhost.key \
  --addin ./excel-addin/dist --connection /private/path/office-relay.json
```

The manifest points to `https://localhost:8765/pane.html`. Use the matching
`--port` and manifest URL if 8765 is in use. Sideload
[manifest.xml](../excel-addin/manifest.xml) using Excel's development tools.
On Mac, copy it into the Excel `wef` directory and restart Excel. On Windows,
use the shared folder catalog or the development registration tools. Open
the OfficeRelay pane in Excel, enter the displayed pairing code, and choose
a unique alias such as `catalog` or `report`.
[Mac sideloading](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac) · [Windows testing catalog](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/create-a-network-shared-folder-catalog-for-task-pane-and-content-add-ins)

Use `--excel /private/path/office-relay.json` with `job run` or `job mcp`.
`OFFICERELAY_EXCEL_CONNECTION` supplies the path for supervised processes.
The connection file grants the local CLI and MCP process access to paired
workbooks. The pairing code is for the task panes. The service listens on
loopback and executes one Excel operation at a time across connected workbooks.
It removes its connection file on a normal shutdown.

## Read a named table

In a [pipeline](pipelines.md), use `workbook` and `table` in an input entry.
Mix the result with saved files or folders in the same job.

```json
{"workbook":"catalog","table":"StockCatalog","columns":{"sku":"SKU","product":"Product"}}
```

Each job reads a fresh snapshot of its requested live tables. Multiple
projections of one live table use that snapshot. The adapter reads rows in
batches and the companion stages them under the job's temporary disk quota,
up to 64 MiB for live snapshots. It excludes Excel totals rows. For numeric
Excel date cells, specify `date_system` as `1900` or `1904` on the live input.
ISO date strings work without that setting. The `reads` receipt counts live
workbooks, tables, and Office syncs.

Edits, calculations, sheet or table changes, and reconnection advance the
workbook version. An interrupted or invalidated snapshot fails the job
before a saved result is published. Open panes try to reconnect after a
dropped connection. After a companion restart, use the new pairing code.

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
persist it to disk. If a connection closes before readback, inspect the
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
     --connection /private/path/office-relay.json --excel-build 'Excel build' \
     --out .benchmarks/native-initial
   ```

3. Save the report in Excel and verify the saved workbook against the live
   run's receipt.

   ```sh
   python3 benchmarks/native_excel.py verify-report .benchmarks/native-excel-v3 \
     --case initial --receipt .benchmarks/native-initial/receipt.json
   ```

4. Close the initial workbooks and pair the repeat workbooks using the same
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
transport. The desktop fixture still needs native Excel qualification.
