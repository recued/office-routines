# Use OfficeRoutines with Recued or another AI agent

Choose a connection based on where the MCP client runs. For Recued, use
the location of the Recued server.

| Where the client runs | How to connect |
| --- | --- |
| Recued and OfficeRoutines on the same computer | [Set up local stdio in Recued](#connect-to-recued) |
| Another MCP client on the same computer | [Set up local stdio in that client](#connect-to-another-local-mcp-client) |
| On another computer | [Connect over HTTPS](#connect-a-remote-mcp-client) |

Use file paths from the computer running `ofrt`. You can run saved-file
jobs and recipes with Office closed. To edit an open file, connect its
Office add-in pane and give `ofrt` the companion connection file.
[Set up live editing](#use-a-connected-office-document)

## Connect to Recued

Install `ofrt` and OfficeCLI on the Recued server's computer, then run
`ofrt job doctor` there. For a Recued service or login item, OfficeCLI
must be in the service's PATH or a standard install location.
[Set up your Recued server](https://recued.com/get-started)

1. In Recued, open **Settings → Connections** and add an
   **MCP — stdio (subprocess)** connection.
2. Enter the connection settings.

   | Field | Value |
   | --- | --- |
   | **Name** | `officeroutines` |
   | **Display Name** | `OfficeRoutines` |
   | **Command** | The full path to `ofrt` or `ofrt.exe` on the Recued server |
   | **Arguments (JSON array)** | `["job", "mcp"]` |

3. Save the connection and review the tools. [Review tools in Recued](#review-tools-in-recued)

Version 3 of the OfficeRoutines pack in Recued adds the Excel preview and
apply actions. Use `excel.preview_total` to check the formula and
`excel.write_total` to apply it with approval. For an open workbook,
`excel.preview_selection` resolves the address and `excel.select` moves
the highlight with approval. Use `recipe_run.read` to check the outcome by
run ID. [Excel reference arguments](#excel-references)

## Connect to another local MCP client

Run `ofrt job mcp install` with the app's name. It adds OfficeRoutines to
that app's MCP setup and prints what it added.

```sh
ofrt job mcp install claude          # Claude Code
ofrt job mcp install claude-desktop  # Claude Desktop
ofrt job mcp install codex           # Codex
ofrt job mcp install cursor          # Cursor
ofrt job mcp install vscode          # VS Code with GitHub Copilot
ofrt job mcp install opencode        # OpenCode
ofrt job mcp install lms             # LM Studio
ofrt job mcp install openclaw        # OpenClaw
ofrt job mcp install hermes          # Hermes Agent
ofrt job mcp install dsh             # DSH (DeepSeek Harness)
```

Then restart the app, or start a new session, to load it. In OpenClaw,
`openclaw mcp probe officeroutines` checks that it starts, and in Hermes
Agent, `hermes mcp test officeroutines` does. Run `ofrt job mcp list` to
see where OfficeRoutines is set up, and `ofrt job mcp uninstall` with the
app's name to remove it.

- The app starts this `ofrt` with the OfficeCLI that `ofrt job doctor`
  finds. When the Office companion is running, the app also gets its
  connection file, so the agent can edit documents open in Office. Run the
  install again after you start the companion or move `ofrt`.
- Without `--allow-folder`, the agent can open any file your account can.
  Add `--allow-folder` once per directory to limit it. Add `--recipes` to
  use another recipe library.
- Claude Code, Codex, OpenClaw, and Hermes Agent are changed with their
  own `claude mcp`, `codex mcp`, `openclaw mcp`, and `hermes config`
  commands. The other apps keep a JSON file, which is changed in place:
  their other settings and servers stay as they are. A file with comments
  is left alone, and the command prints the entry to add yourself.
- DSH gets a plugin bundle, which OfficeRoutines writes to an
  `OfficeRoutines/dsh/officeroutines` folder in your user configuration
  folder (`~/Library/Application Support` on a Mac) and adds to DSH's `web`
  profile with `dsh plugin`, which needs pnpm. DSH links the folder instead
  of copying it, so leave it in place: running the install again rewrites
  it. The bundle asks for DSH 0.2.2-rc.5 or a later 0.2 release, and shows
  in DSH's **Plugins** page as OfficeRoutines, described in English and
  Chinese. DSH users can instead add the npm plugin,
  `dsh plugin --profile web add @recued/dsh-officeroutines`, which finds
  `ofrt` and the companion itself; use one or the other.
  [The plugin](../integrations/dsh/README.md)
- OpenClaw users can also add the OfficeRoutines skill from ClawHub, which
  tells the agent how to use these tools well:
  `openclaw skills install officeroutines`. The skill installs nothing and
  runs no commands. [The skill](../integrations/openclaw/officeroutines/SKILL.md)
- Hermes Agent needs version 0.20.4 or later. An older one, such as the
  0.19.0 release on PyPI, keeps the entry as text it cannot start, so the
  install takes it out again and prints the entry to add to `config.yaml`
  yourself.
- An app's other server named `officeroutines`, such as a remote
  connection, is not replaced.

For another app, add an entry yourself. In a client that uses an
`mcpServers` JSON configuration, add an entry like this. Replace the paths
with those on the machine running the client.

```json
{
  "mcpServers": {
    "officeroutines": {
      "command": "/full/path/to/ofrt",
      "args": ["job", "mcp"],
      "env": {
        "OFRT_OFFICECLI": "/full/path/to/officecli"
      }
    }
  }
}
```

In a setup form, select **stdio**. Use the executable path as the command
and enter `job` and `mcp` as separate arguments. In JSON, escape Windows
backslashes as in `"C:\\Tools\\OfficeRoutines\\ofrt.exe"`.

`OFRT_OFFICECLI` is optional when `ofrt job doctor` finds the executable.
If you also use `officecli mcp`, give it its own client entry.

OfficeRoutines and OfficeCLI run under the local account that starts
`ofrt`. The default recipe library belongs to that account. To select
another library, add `--recipes` and its absolute path to the arguments.

## Connect a remote MCP client

Start the listener on the computer with the Office files. Use a private
network or VPN address that the agent can reach. For saved-file access,
pass `--allow-folder` once per directory you want the agent to use. Include
the job JSON, data and templates, and the parent directory for results.
Leave the list empty for access to connected documents and the configured
recipe library only. Local stdio can also use `--allow-folder` to opt in.
For an open document, add the local companion connection file to the
command. [Set up live editing](#use-a-connected-office-document)

### Import a private HTTPS connection in Recued

Use this option with a Recued build that shows **Import MCP setup file**
in **Connections**. Recued 26.11.26 supports local stdio and the trusted
certificate option below. [Use a certificate your agent already trusts](#use-a-certificate-your-agent-already-trusts)

1. Substitute an address reachable by the Recued server. Choose a new
   profile directory on first use.

   ```sh
   ofrt job mcp --listen 192.168.1.20:8443 \
     --endpoint https://192.168.1.20:8443/mcp \
     --private-https "$HOME/.config/OfficeRoutines/mcp" \
     --allow-folder "$HOME/OfficeJobs"
   ```

2. In the Recued Webclient, open **Settings → Connections** and add
   **MCP → Server-Sent Events**.
3. Choose **Import MCP setup file** and select the
   `office-routines-mcp.json` file at the path printed by `ofrt`. Check
   the address and certificate trust, then save. [Review tools in Recued](#review-tools-in-recued)

The setup file contains the bearer token and public CA certificate.
Keep it private. Reuse the profile directory across restarts so
OfficeRoutines renews the server certificate under the same CA. Recued
saves that trust for the connection when you import the file.

### Use a certificate your agent already trusts

For an existing certificate or a different MCP client, use a TLS
certificate trusted by that client for the hostname in its URL. Bind
the listener to the host's interface address.

```sh
(umask 077 && openssl rand -hex 32 > ofrt-mcp.token)
ofrt job mcp --listen 192.168.1.20:8443 \
  --cert /path/to/fullchain.pem --key /path/to/privkey.pem \
  --token-file ./ofrt-mcp.token \
  --allow-folder "$HOME/OfficeJobs"
```

Use your own hostname in `https://office.example.com:8443/mcp`. Set the
client to **Streamable HTTP** and supply the contents of
`ofrt-mcp.token` as the bearer credential. It sends
`Authorization: Bearer <token>` on each request.

For Recued, choose **MCP → Server-Sent Events** in **Settings → Connections**.
Enter the address in **Endpoint URL**, choose **Bearer token** as the
**Auth Type**, and paste the token in **Bearer Token**. The Recued server
uses its own certificate trust for the HTTPS connection.

The bearer token grants access to the configured recipe library, connected
documents available to the service, and saved files in its allowed folders.
Keep the token file private. Restart the listener with a new token file to
rotate it.

### Use an HTTPS reverse proxy

Bind `ofrt` to `127.0.0.1:8443` with `--token-file` for a plain HTTP
backend. Configure the proxy to serve HTTPS and forward `/mcp` and
`Authorization`, using the loopback backend's `Host` header. The
endpoint accepts server-to-server requests and rejects requests carrying
an `Origin` header. Pass `--allow-folder` for the saved files this client
should be able to use. [Streamable HTTP transport](https://modelcontextprotocol.io/specification/2025-11-25/basic/transports#streamable-http)

## Review tools in Recued

For recipe replay in your own Chat, choose **+Write** and **You only** in
the tool review and save it. In the generated pack, open
**Packs → Access → Self (you)** and enable recipe discovery and apply.
Approve the write when Recued asks.

### Try a recipe in Chat

Prepare the sample workbooks and point the MCP process at the example
library with `--recipes /full/path/to/office-example/recipes`. Use full
paths on the OfficeRoutines host and choose a new results folder.
[Prepare the weekly sales example](getting-started.md#replay-the-weekly-sales-example)

> Use the `officeroutines` connection to apply the saved recipe
> `weekly-review` to `/full/path/to/office-example/week-2.xlsx`. Save a
> verified copy in `/full/path/to/office-example/recued-results`.

The result gives the output path and two checked edits. In the copy,
North and South should show **Reviewed** and West should show **Pending**.

## Discover and run routines

| Tool | Use |
| --- | --- |
| `officeroutines_list_recipes` | Discover recipes by name, description, Office app, required parameters, and `requires_live_excel` or `operation` when applicable. |
| `officeroutines_read_recipe` | Pass `name` to return the recorded edits as importable recipe JSON. |
| `officeroutines_apply_recipe` | Pass `name` and a connected `workbook` or `document` for live replay. For saved files, pass `name`, `files`, and a new `output` directory. Use `preview: true` to check targets and `parameter_values` to supply values. |
| `officeroutines_write_total` | Write and verify a SUM of an Excel range, table column, or keyed row, directly in Excel or in copies of saved XLSX files. |
| `officeroutines_select_excel` | Preview or highlight the cells of an Excel reference in one connected workbook. |
| `officeroutines_read_recipe_run` | Pass `run_id` to recover the stored outcome and look up the result directory or target. |
| `officeroutines_run_job` | Pass the path to a saved job in `job_path`. Override its inputs with `input_directory` and destination with `output_path` as needed. |

When a recipe has `requires_live_excel: true`, pass the path or alias of an
open, connected Excel workbook in `workbook`. The receipt includes the resolved
range in `targets[].selection`. Saved-file replay rejects these recipes before
writing.

A recipe with `operation: "sum"` accepts either a connected Excel workbook
or saved XLSX files. Receipts report the source, destination, and formula
in `targets[].sum` for a single recorded SUM or in `targets[].sums` for
multiple SUMs. A write receipt also includes each verified number.
[Record a SUM in Excel](live-excel.md#record-a-sum-for-live-or-saved-workbooks)

For a named SUM destination, the receipt gives the workbook name in
`destination_name` and the current sheet and cell in `destination`.
For a SUM that follows a table row key, `source.worksheet` and `source_cells`
give the exact cells resolved by key and header in the target workbook.

Recipes can include table edits and several SUMs. Submit the recipe through one
`officeroutines_apply_recipe` call. The run applies any supplied table
parameters before calculating the totals. [Add totals after table edits](live-excel.md#add-totals-after-table-edits)

With `preview: true`, `targets[].edit_preview` describes planned Excel table
edits. Each entry has the matched `key`, column header, resolved `cell`, and
typed `before` and `after` values. `null` represents a blank or a requested
clear. The result includes the worksheet and table, plus an `omitted` count
when planned edits exceed the detail budget. A preview makes zero writes.

Excel previews include a `preview_id` for **Apply this preview**. Pass it to
`officeroutines_apply_recipe` with the same recipe, inputs, and targets and
with `preview` omitted. The run stops before writing if the recipe or target
state has changed. For saved files, set `output` when applying the preview.

For a saved-file replay, pass these arguments to
`officeroutines_apply_recipe`. Choose a new output directory under an
existing parent. MCP saved-file replay creates verified copies. Use
the CLI's `job apply --in-place` for a single closed workbook that you
intend to replace.

```json
{
  "name": "weekly-review",
  "files": ["/full/path/to/office-example/week-2.xlsx"],
  "output": "/full/path/to/office-example/agent-results",
  "run_id": "weekly-review-first-run"
}
```

Give every write its own `run_id`. If you lose the reply, pass the same
ID to `officeroutines_read_recipe_run` using the same recipe library.
The stored outcome shows whether the run verified, failed, or remains
unconfirmed. A repeated ID blocks a second write. For an unconfirmed run,
inspect the target or output folder before retrying.

### Name recipes and write prompts

Select a saved recipe in the OfficeRoutines pane and choose **Copy AI
prompt** to start with its exact name. Fill in the target and any parameter
values before sending it to your agent.

Give each recipe a short, distinct name. In the pane's **Description**
field, say what it changes and where. The `weekly-review` example uses
this description.

> Weekly sales sign-off. Mark the North and South branch rows Reviewed in the Sales table.

When you know the recipe, give your agent the exact saved name and the target.

> Apply `weekly-review` to `/full/path/to/office-example/week-2.xlsx`.
> Save a verified copy in `/full/path/to/office-example/review-by-name`.

When you ask by description, repeat the words that identify the change.

> Use my saved recipe to mark the North and South branch rows Reviewed in the
> Sales table of `/full/path/to/office-example/week-2.xlsx`. Save a verified
> copy in `/full/path/to/office-example/review-by-description`.

`officeroutines_list_recipes` returns the saved names and descriptions.
Pass the exact name from that list in `name` when reading or applying a
recipe. If several recipes fit your request, give the exact name or say
which edit you want, such as **mark Reviewed** or **flag for follow-up**.

### Excel references

Use the same reference in `source` for a total and in `selection` to
highlight cells in Excel.

| Reference | Example |
| --- | --- |
| Worksheet range | `{"worksheet":"Sheet1","range":"B2:D20"}` |
| Entire worksheet column or row | Set `range` to `B:B` or `7:7` and give the worksheet. |
| Table column | `{"table":"Sales","column":"Amount"}` selects the column's data cells. |
| Keyed table row | `{"table":"Sales","row":{"key_column":"SKU","value":"019","columns":["Jan","Feb","Mar"]}}` |

Give a keyed row one key field. Use `value` for text, `number` for a
number, or `boolean` for true or false. Use `date_system` for a numeric
date key. A keyed total needs the column headers to sum. To highlight the
whole table row, omit `row.columns`.

### Write a total in one call

`officeroutines_write_total` sums an Excel reference and writes the
result to a workbook name or a sheet and cell. This example totals
three columns for text SKU `019`.

```json
{
  "workbook": "sales-report",
  "source": {
    "table": "Sales",
    "row": {"key_column": "SKU", "value": "019", "columns": ["Jan", "Feb", "Mar"]}
  },
  "destination": {"name": "QuarterTotal"},
  "run_id": "quarter-total-019"
}
```

Use a destination such as `{"worksheet":"Summary","cell":"B6"}` for a
fixed cell. Existing clients can also use `table`, `columns`, and the
optional `row` in place of `source`.

Use `files` and a new `output` directory to write verified copies of saved
XLSX files. Use `preview: true` to see the resolved cells and formula before
writing. Pass the returned `preview_id` on apply to require the same
target state. The write receipt includes the formula and verified number.

For the CLI, put `source` and `destination` in `total.json`. Supply the
workbook, output, and preview options on the command line.

```sh
ofrt job write-total --preview total.json ./report.xlsx
ofrt job write-total --output ./checked total.json ./report.xlsx
ofrt job write-total --excel /private/path/office-connection.json --workbook sales-report total.json
```

[Try the shortcut and replay the same SUM on a second workbook](getting-started.md#write-a-total-and-replay-it-on-a-new-export).

### Select cells in Excel

`officeroutines_select_excel` highlights cells in one open, connected
workbook. This preview resolves the current row for SKU `019`.

```json
{
  "workbook": "sales-report",
  "selection": {"table": "Sales", "row": {"key_column": "SKU", "value": "019"}},
  "preview": true
}
```

The receipt returns the resolved address in `targets[].selection`.
For a selection, omit `preview` and optionally pass the `preview_id` to
require the same target. The pane reads the selection back after moving
the highlight. Keyed row selection needs ExcelApi 1.16. Selecting
nonadjacent cells needs ExcelApi 1.18.

### Supply values for a recipe

Use the names from `required_parameters` and include each name once in
`parameter_values`. Each entry has one value field. Use `value` for
text, even when it looks like a number. Excel recipes also accept
`number`, `boolean`, or `clear: true`. Word and PowerPoint recipes
take text.

```json
{
  "parameter_values": [
    {"name": "branch_code", "value": "001"},
    {"name": "monthly_total", "number": 1250.5},
    {"name": "approved", "boolean": false},
    {"name": "old_note", "clear": true}
  ]
}
```

Use the same format for preview and replay, with saved files or open
documents. Clients that send a map can still use `parameters`. Choose
one format per call.

For a row input, `officeroutines_list_recipes` includes the input in
`required_parameters` and gives its expected key type in `row_parameters`.
Pass one value for the input. It replaces the recorded key for every edit
and keyed SUM on that row. For example, send this to `officeroutines_apply_recipe`
to run a recorded recipe for text SKU `019`.

```json
{
  "name": "quarter-total",
  "workbook": "sales-report",
  "parameter_values": [{"name": "sku", "value": "019"}]
}
```

For a Recued pack, declare `parameter_values` as an array with
`maxItems` up to 2000. Its items are closed objects with `name`
required and the four value fields optional. Set `name` to a string
of 1 to 64 characters and `value` to a string of up to 32,767
characters. Use the corresponding scalar types for the other fields
and the boolean enum `[true]` for `clear`. List `parameter_values`
as an editable JSON argument on apply so the approval shows the values.
OfficeRoutines checks that each entry has exactly one value field and
that names are unique.

## Read and edit document contents

Agents can read and change Excel, Word, and PowerPoint files with
OfficeCLI's commands. Each call names one file by its full path. Changes
go into that file. To work on a copy, make one with `officeroutines_copy`
and name the copy.

Office opens one file of a given name at a time, so a file is either
open in Office or closed:

- **Open in Office with its OfficeRoutines pane.** Commands run in the
  open document, so the change appears on screen. Reads include changes
  that are not saved yet.
- **Closed.** OfficeCLI changes the saved file.
- **Open without its pane.** Reads use the saved file and say so.
  Changes are refused until you open the pane, because a change to the
  saved file would be lost when Office saves.

A document open with its pane can also be named by the alias its pane
registered, including a document that was never saved.
`officeroutines_help` with no arguments lists the open documents and
what each pane supports. Live commands need the companion connection
file in `--excel`. [Use a connected Office document](#use-a-connected-office-document)

Each change takes `save`. The default, `true`, saves the change in the
file. `save: false` keeps the change on screen only, so someone can
review it before `officeroutines_save` makes it durable. For a closed
file, OfficeRoutines opens it in Office and waits up to a minute for its
pane to connect, then makes the change there. First it sets the file to
open with the pane, the way Office keeps a pane that was open when a
document was saved, and the result says so. This adds a task pane part
that names the add-in, through the same locked, verified working copy
as other changes. The add-in id comes from the manifests the companion
keeps beside its pane. If the file cannot be changed, or the companion
has no manifest for the app, open the pane in Office within that minute.

### Saved files

OfficeCLI never opens the saved file itself. Reads use a private copy.
For a change, OfficeRoutines locks the file and runs the commands on a
working copy beside it. It reopens the copy and compares its outline,
and for a batch with no structural commands each element it set, with
what the commands reported. Then it checks that the file has not
changed and replaces it with the copy. A failure at any point leaves
the file as it was.

### Open documents

Commands in an open document run as one transaction. Each change is
read back before it counts. If a command fails, OfficeRoutines undoes
the earlier ones, newest first. An undo restores only what still holds
the transaction's change: if someone edited the same place in the
meantime, that edit stays and the outcome is `unconfirmed`, so check
the document.

| App | Paths | Selectors | Properties |
| --- | --- | --- | --- |
| Excel | `/`, `/Sheet1`, `/Sheet1/A1:C4`, `/Sheet1/row[3]` | `sheet`, `table`, `table[name=Sales]` | `value`, `formula`, `numberformat`, `bold`, `italic`, `font.color`, `fill` |
| Word | `/body`, `/body/p[1]`, `/fields/Customer%20Name` | `paragraph`, `field`, `field[name=Customer Name]` | `text`, `style` |
| PowerPoint | `/`, `/slide[1]`, `/slide[1]/shape[1]`, `/fields/Title` | `slide`, `shape`, `shape[name=Title]` | `text`, `left`, `top`, `width`, `height`, `fill` |

`/fields/<name>` names a Word plain-text content control by its tag, or
a uniquely named PowerPoint shape. Views are `text` and `outline`. Word
changes need Track Changes off. A workbook open read-only in Excel
refuses changes. Excel with ExcelApi 1.16 keeps text that looks like a
number as text. A PowerPoint shape's `fill` is a colour such as
`#26C485`, `26C485`, or `red`, or `none`, and `officeroutines_get`
reads it back. An undo can restore only no fill or a solid colour, so a
shape with a gradient, pattern, or picture fill refuses a fill change,
and a theme colour such as `accent1` needs the file closed. For other
elements, close the file and change the saved file.

Some undos restore from a copy. Removing a slide or a shape from an
open presentation needs PowerPointApi 1.8 (PowerPoint 16.96 or later
on a Mac, 2504 or later on Windows). The pane copies the whole slide
first, and an undo puts that copy back in its place. Before doing so,
the undo checks that each shape's name, text, position, and size are
still as the removal left them. A formatting change someone made on
that slide in the meantime is replaced. An undone change to a Word
paragraph's text or style, or an undone removal, restores the paragraph
from a copy taken first, with its runs and formatting. Each copy stays
in the pane and is dropped when its transaction ends.

### Office versions and limits

The pane checks these JavaScript API requirement sets in the open app:

| Needs | For |
| --- | --- |
| ExcelApi 1.9, WordApi 1.5, PowerPointApi 1.4 | The pane in each app |
| ExcelApi 1.16 | Keeping text that looks like a number as text |
| PowerPointApi 1.8 (16.96 on a Mac, 2504 on Windows) | Removing a slide or a shape |

Microsoft lists the Office builds for each set in its
[requirement set tables](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/powerpoint/powerpoint-api-requirement-sets).
Live commands have been tested with desktop Office for Mac 16.82 and
16.115 on Apple Silicon. They have not yet been tested with desktop
Office for Windows.

Known limits in an open document:

- Office has no call that opens a task pane from outside Office. A file
  already open without its pane needs the pane opened there.
- Word never deletes a document's last paragraph. Removing it empties it,
  and an undo puts the copy back into it.
- An Excel fill undo restores a theme colour as a fixed colour, and a
  white fill as no fill.
- A file synced from OneDrive or SharePoint works as a local file while it
  is closed. Office can report an open one by its cloud address instead of
  its path, and then the document is reachable only by its alias. This is
  not tested.
- On a Mac, macOS asks once whether OfficeRoutines may control
  PowerPoint, which it needs to save a deck. The first save waits for
  that answer.

### Tools

| Tool | Use |
| --- | --- |
| `officeroutines_get` | Read an element by path, such as `/Sheet1/A1:C4`, `/body/p[1]`, or `/slide[1]/shape[1]`. |
| `officeroutines_query` | Find elements with a selector, such as `paragraph`, `cell`, or `shape`. |
| `officeroutines_view` | Read the whole file as `text`, `annotated`, `outline`, `stats`, or `issues`. |
| `officeroutines_set` | Change an element's properties, such as a cell's value or formula or a shape's text. |
| `officeroutines_add` | Add a row, cell, sheet, paragraph, table, slide, or shape, or copy an element with `from`. |
| `officeroutines_remove` | Delete an element. |
| `officeroutines_move` | Move an element to another position or parent. |
| `officeroutines_batch` | Apply several of these commands in one pass. If one fails, none are applied. |
| `officeroutines_create` | Create a new, empty `.xlsx`, `.docx`, or `.pptx` file. |
| `officeroutines_help` | List the commands and the open documents, a format's element types, or one element's paths, operations, and properties. |
| `officeroutines_save` | Save a file open in Office, making changes on screen durable. |
| `officeroutines_copy` | Copy a file to a new path, or make a PDF of it there. |
| `officeroutines_read_batch_run` | Look up how a change ended by its `run_id`. |

Each property has a `name` and one value field. Use `value` for text,
including text that looks like a number, and `number` or `boolean` for
other values.

```json
{
  "file": "/full/path/to/office-example/week-2.xlsx",
  "commands": [
    {"command": "set", "path": "/Sheet1/C2", "props": [{"name": "value", "value": "Reviewed"}]},
    {"command": "set", "path": "/Sheet1/D2", "props": [{"name": "value", "number": 125}]},
    {"command": "get", "path": "/Sheet1/A1:D4"}
  ]
}
```

### Copy a file or make a PDF

`officeroutines_copy` takes `file` and `to`, the full path of a new file.
A `to` with the file's own extension makes a copy, and `.pdf` makes a
PDF. A copy never replaces an existing file, and `to` must be in an
allowed folder.

- **Open in Office with its OfficeRoutines pane.** The copy is what
  Office shows, including changes that are not saved yet. The document
  stays open, still named by its own path.
- **Closed.** The copy is the saved file. Only Office makes a PDF, so a
  PDF of a closed file opens it in Office with its pane first, and it
  stays open.
- **Open without its pane.** The copy is the saved file, without the
  changes made in Office since it was saved, and the result says so. A
  PDF needs the pane.

OfficeRoutines writes the copy beside its new path and checks it before
it counts: a saved copy has the original's bytes, a document copy opens
as its kind of Office file, and a PDF starts and ends as a PDF does.

### Recover an outcome

Each change returns its `run_id` and a `status`: `verified`,
`rolled_back` (nothing was changed, and `failed_step` names the
command), `failed` (refused before any change), or `unconfirmed`
(check the document). Pass your own `run_id` to name a change before it
runs. Repeating a call with the same `run_id` returns the recorded
outcome instead of applying the change again. A different change needs
a different ID. After a lost reply, read the outcome with
`officeroutines_read_batch_run`. The companion keeps its own record of
changes to open documents, which that tool reads when the MCP server's
record is missing or unconfirmed.

Pictures, media, and table data load only from saved files, never from
URLs. With `--allow-folder`, the file a command names and every file a
property loads must be in an allowed folder. Give an agent's connection
the folders it may change, for example
`["job", "mcp", "--allow-folder", "/Users/me/Reports"]`.

## Use a connected Office document

1. Run `ofrt` MCP and the Office companion on the same computer. Open the
   document and connect its OfficeRoutines add-in pane.
   [Excel setup](live-excel.md#build-and-connect) · [Word and PowerPoint setup](live-documents.md)
2. Add `--excel /path/to/office-connection.json` to the MCP startup
   arguments. Use the private connection file from the local companion.
   The remote MCP setup file is the one you import into Recued.
3. In the recipe tool call, pass the connected file's path or alias as
   `workbook` for Excel or `document` for Word and PowerPoint. Save the
   verified edits in Office.

## Repeat a data job from one connection

The MCP process keeps a 16 MiB cache of parsed projections from small
saved inputs. It checks input contents and the requested worksheet,
table, and headers before reusing a projection. Source snapshots and
cache entries are individually limited to 2 MiB. Set `--cache-bytes 0`
when launching the server to disable the cache, or pass `fresh: true`
to `officeroutines_run_job` to parse the inputs again for one run.
Job receipts report `saved_snapshots`, `source_reads`, and `cache_hits`.
