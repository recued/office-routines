# Changelog

## 0.1.0-rc.22

- Fill Excel templates with entered values or one record from a CSV or
  workbook. Map inputs to named cells or addresses and replace
  `{{placeholders}}` in selected text cells.
- Fill template fields and a line-item table in one verified copy. Reopen
  the saved job in the Excel preview pane or run it with the CLI or MCP.

## 0.1.0-rc.21

- Record Excel totals and combine them with table edits. Replay a recipe
  against a new export by row key, column name, and named result cell, even
  when the new workbook moves those rows, columns, or destinations.
- Use `ofrt job write-total` or `officeroutines_write_total` to write and
  verify a SUM in an open workbook or in checked copies of saved XLSX files.
  Record and replay a final selection in live Excel.
- Preview Excel recipe edits, totals, and selections. Applying a preview
  checks that the inputs and target state still match what was reviewed.
- Choose **Copy AI prompt** from a saved recipe in the Excel, Word, or
  PowerPoint pane. The prompt includes the exact recipe name and placeholders
  for the selected route and any required values.
- The Recued preview actions require version 3 of the OfficeRoutines pack.
  The Office add-in remains in preview.
- DSH (DeepSeek Harness) users can add OfficeRoutines from npm:
  `dsh plugin --profile web add @recued/dsh-officeroutines`. The plugin
  finds `ofrt` on PATH or where its installers put it, and the Office
  companion's connection file when the companion is set up. Its
  `allowFolders` setting limits saved files to chosen folders and keeps the
  companion.
- OpenClaw users can add the OfficeRoutines skill from ClawHub,
  `openclaw skills install officeroutines`, which tells the agent how to use
  the tools well. It installs nothing and runs no commands.

## 0.1.0-rc.20

- MCP Bundles (`.mcpb`) for Apple Silicon Macs, x64 Windows, and x64 Linux
  install OfficeRoutines in Claude Desktop with saved files limited to a
  folder you choose. OfficeRoutines appears in the MCP Registry as
  `com.recued/office-routines`.
- Read and change Excel, Word, and PowerPoint files with OfficeCLI's
  commands over MCP: get, query, view, set, add, remove, move, batch,
  create, help, and save. A file open in Office with its pane changes on
  screen. A closed file changes through a locked, verified working copy.
- `save: false` keeps a change on screen for review, and
  `officeroutines_save` makes it durable. A closed file kept on screen
  opens in Office with its pane, which OfficeRoutines first names in the
  file.
- `officeroutines_copy` copies a file to a new path, or makes a PDF of it.
  A document open with its pane is copied as it is on screen. A copy
  never replaces an existing file.
- `ofrt job mcp install` adds OfficeRoutines to Claude Code, Claude
  Desktop, Codex, Cursor, VS Code, OpenCode, LM Studio, OpenClaw, Hermes
  Agent, or DSH (DeepSeek Harness), with the companion's connection file
  when it runs. DSH gets a plugin bundle. `list` and `uninstall` go with it.
- MCP clients built on the TypeScript SDK, such as OpenClaw, now list the
  tools. Before, they refused the whole list because two output fields had
  a bare `true` schema.
- `ofrt job doctor` names the OfficeCLI releases OfficeRoutines is tested
  with, now 1.0.143 to 1.0.163, and warns about one outside them.
- A change named by `run_id` applies once, and
  `officeroutines_read_batch_run` reports how it ended.
- A live batch that fails partway is undone. Values and text are read back
  before they count, and an undo restores only what still holds the
  batch's change. Removed slides and shapes, and Word paragraphs, come
  back from copies. Removing a slide or shape from an open presentation
  needs PowerPointApi 1.8.

## 0.1.0-rc.19

- Record workbook and named-text edits in the Office preview add-in, then
  replay recipes from the pane, CLI, or an MCP client.
- Use `ofrt` with an installed OfficeCLI. Build reports, fill templates,
  compare amount columns, and transform CSV and XLSX data across files.
- Connect to MCP over stdio or HTTPS. Configure allowed folders for remote
  saved-file jobs. Saved-file MCP replay creates checked copies.
- The Mac companion reserves both localhost addresses. Pairing codes
  expire after ten minutes or one successful enrollment. Connected Office
  apps still reuse their enrollment across restarts.
- Release archives use the same tagged source and include third-party
  license notices. The Mac disk image requires Developer ID signing and
  Apple notarization.
