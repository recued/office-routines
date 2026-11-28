# Install OfficeRoutines on Linux or Windows

Download the archive for your operating system and processor. Check its
SHA-256 hash against the release's `SHA256SUMS`, then extract it. The
archive includes `ofrt` and a per-user installer. You can also run the
extracted binary directly for saved-file jobs and MCP. Install OfficeCLI
for jobs that use it. [Check the download](getting-started.md#install-from-a-release-archive)

[Linux](#linux) · [Windows](#windows) · [Windows Office test panes](#windows-office-test-panes)

## Linux

Open a terminal in the extracted archive and run the installer.

```sh
./install.sh
ofrt job version
```

The default install directory is `~/.local/bin`. Use `--bin-dir DIRECTORY`
to choose another directory. Put that directory on your PATH or use the
full executable path for saved-file CLI and MCP jobs.

## Windows

Install Windows builds with the included `install.ps1`. The x64 and
ARM64 ZIPs ship unsigned. After checking the ZIP's SHA-256 hash, open
PowerShell in the extracted directory. `RemoteSigned` applies to the
installer's PowerShell process. Windows and organization policies can
still restrict execution. [Microsoft PowerShell execution policies](https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.core/about/about_execution_policies)

```powershell
Unblock-File -LiteralPath .\install.ps1, .\office-pilot.ps1, .\office-desktop.ps1
powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File .\install.ps1
& (Join-Path $env:LOCALAPPDATA 'Programs\OfficeRoutines\ofrt.exe') job version
```

The installer verifies the bundled executable and its build identity.
It installs under `%LOCALAPPDATA%\Programs\OfficeRoutines` and adds
that directory to your user PATH on a fresh install. Sign in again if
your terminal or File Explorer is still using the older PATH.

| Install option | Effect |
| --- | --- |
| `-InstallDirectory` | Choose another install directory. |
| `-NoPath` | Skip the PATH update. |
| `-DesktopShortcut` | Add a desktop shortcut. |
| `-NoStartMenuShortcut` | Skip the Start menu shortcut. |

Open **OfficeRoutines** from the Start menu to run saved jobs or open an
XLSX, DOCX, or PPTX in its Office app.

### Windows Office test panes

Add `-OfficePilot` to install the test panes for desktop Excel, Word,
and PowerPoint.

```powershell
powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File .\install.ps1 -OfficePilot
```

1. The installer registers the test manifests for your account, trusts the
   companion's localhost certificate, and starts the companion at sign-in.
   The pane connects over HTTPS on `localhost:8765`.
   [Microsoft's Windows development registration](https://github.com/OfficeDev/Office-Addin-Scripts/blob/master/packages/office-addin-dev-settings/src/dev-settings-windows.ts#L181-L208)
2. Reopen Office, open the OfficeRoutines pane, and enter the pairing code
   printed by the installer. Keep the displayed connection file path for
   live CLI or MCP jobs.
3. Use **Open desktop app** from a connected pane to open or focus the
   Windows saved-file jobs window.

If the pane can't reach localhost, Office may need a one-time WebView
loopback setup. [Microsoft's Office add-in test setup](https://learn.microsoft.com/en-us/office/dev/add-ins/tutorials/excel-tutorial#test-the-add-in)

Use the installed helper to start or stop the companion. Stop the pilot and
finish any CLI or MCP jobs before replacing the executable on an upgrade.

```powershell
$pilot = Join-Path $env:LOCALAPPDATA 'Programs\OfficeRoutines\office-pilot.ps1'
powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File $pilot -Action Stop
# Re-run the newer archive's install.ps1 with -OfficePilot to upgrade.
powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File $pilot -Action Start
```

Use `-Action Remove` with the same command to remove the pilot's task,
matching manifest registrations, and the certificate trust added by the
pilot. The saved enrollment and recipe data can be reused after reinstalling.

### Saved-file MCP

Point your MCP client at the installed `ofrt` executable and use the arguments
`job mcp`. Add `--excel` followed by the printed connection file path for
Windows Office pilot jobs. See [MCP setup](mcp.md) for Recued and other
clients, or try the [saved-file quickstart](getting-started.md#replay-the-weekly-sales-example).

## Update an existing installation

Point scripts and MCP connections at `ofrt` (`ofrt.exe` on Windows).
Use the `OFRT_` prefix for environment settings. Refresh MCP tool
discovery after updating an early pilot.

The Windows installer reuses a previous default install directory. For a
custom install directory, pass the same `-InstallDirectory` on upgrade.
Use the installed paths printed by the script. Adding `-OfficePilot`
updates the existing companion task in that directory and reuses its
enrollment, certificate, and test pane registrations.
[Scheduled task action updates](https://learn.microsoft.com/en-us/powershell/module/scheduledtasks/set-scheduledtask)

For the Mac pilot, see [Upgrade an installed Mac pilot](macos-release.md#upgrade-an-installed-mac-pilot).

## Build the portable archives

Run the build from the matching release tag with Go, Node.js, npm,
and Python 3.

```sh
git checkout --detach v0.1.0-rc.20
python3 scripts/build-portable.py 0.1.0-rc.20
```

It builds Windows and Linux archives for amd64 and arm64 and writes the
checksums and build identity under `dist/portable`. Each archive includes
the license and notices for the bundled binary.
