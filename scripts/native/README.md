# Native checks with desktop Office

These checks run OfficeRoutines against real Excel, Word, and PowerPoint on
a Mac, through the same MCP server and companion that users run. Run them
before a release, after changing the pane or the companion, and after an
Office update.

```sh
scripts/native/run_mac.sh <ssh-host>
```

The script builds `ofrt` and the pane from this checkout and stages them on
the host. Then it sideloads the test add-ins, starts the companion as a GUI
LaunchAgent on port 8876, opens the fixtures, pairs their panes, and runs
the checks. The receipts land in `.benchmarks/native-<time>/`. The run
then closes the test windows without saving and quits the apps it started.
It stops the companion and removes the test manifests, whether or not the
checks passed.

## What the host needs

- Desktop Excel, Word, and PowerPoint. The removal checks need PowerPointApi
  1.8, which is PowerPoint 16.96 or later.
- OfficeCLI at `/opt/homebrew/bin/officecli`, or set `OFRT_OFFICECLI`.
- SSH access for a user signed in at the screen. Pairing types the code into
  each pane through Accessibility, so the SSH session needs that permission.
- Port 8876 free, and no open windows with the fixtures' names.
- Someone at the screen to answer macOS when it asks whether `ofrt` may
  control PowerPoint. The checks save the deck through the companion, and
  the save waits for the answer. macOS ties that consent to the program's
  path and signature. The companion always runs from
  `~/Library/Application Support/OfficeRoutines/native-checks`, so with
  `OFRT_CODESIGN_IDENTITY` set to a Developer ID the consent carries over
  to later builds. A build without it asks again.

## What it checks

| Script | Checks |
| --- | --- |
| `native_driver.py excel` | The pane is listed and reads unsaved values. A failed batch rolls back. Saves persist. A repeated run ID returns its receipt. |
| `native_snapshots.py` | PowerPoint fill rollback, and a removed picture and slide coming back from copies. Undo steps still find a restored slide. Word paragraph edits and removals come back with their runs. Each document is saved before and after, and an independent OOXML reader (`ooxml_read.py`) compares the two saves. |
| `native_autoopen.py` | A closed Word document and deck without task pane parts open with their pane when a change is kept on screen. |
| `native_copy.py` | In each app, a copy of the open document holds the unsaved change and the saved file does not. A PDF comes from Office. A closed file copies byte for byte, and opens with its pane for a PDF. |

`remote.py` runs each step on the host (`setup`, `open`, `pair`, `checks`,
`cleanup`), and `stage.py` builds the folder it runs from. `native_ui.py`
uses Accessibility to pair panes, close test windows, and quit apps.

The fixtures name the test add-ins in `manifests/`, which load the pane from
`http://localhost:8876`, so the panes open with the documents. The two
"Plain" fixtures have no task pane parts, for the auto-open check.
