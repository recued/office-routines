[CmdletBinding()]
param(
    [string] $InstallDirectory,
    [switch] $NoPath,
    [switch] $NoStartMenuShortcut,
    [switch] $DesktopShortcut,
    [switch] $OfficePilot
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
    throw 'Use this installer on Windows.'
}
if (-not $InstallDirectory) {
    $programs = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Programs'
    $InstallDirectory = Join-Path $programs 'OfficeRoutines'
    $legacyDirectory = Join-Path $programs 'OfficeRelay'
    if ((Test-Path -LiteralPath (Join-Path $legacyDirectory 'officerelay.exe') -PathType Leaf) -and
        -not (Test-Path -LiteralPath (Join-Path $InstallDirectory 'ofrt.exe') -PathType Leaf)) {
        $InstallDirectory = $legacyDirectory
    }
}
$provider = $drive = $null
$InstallDirectory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath(
    $InstallDirectory, [ref]$provider, [ref]$drive)
if ($provider.Name -ne 'FileSystem') { throw 'Choose a Windows filesystem directory.' }
if ($InstallDirectory.IndexOfAny([char[]]@(';', '"')) -ge 0) {
    throw 'Choose a Windows install directory without semicolons or quotes.'
}

function Get-CheckedBundleFile([string] $RelativePath) {
    $path = Join-Path $PSScriptRoot $RelativePath
    if (-not $checks.ContainsKey($RelativePath)) { throw "Missing checksum for $RelativePath." }
    $item = Get-Item -LiteralPath $path
    if ($item.PSIsContainer -or ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        throw "The bundle needs a regular file at $RelativePath."
    }
    if ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -ne $checks[$RelativePath]) {
        throw "The checksum for $RelativePath differs from the bundle's checksum."
    }
    return $item.FullName
}

function Copy-InstalledFile([string] $Source, [string] $Destination) {
    $existing = Get-Item -LiteralPath $Destination -ErrorAction SilentlyContinue
    if ($existing) {
        if ($existing.PSIsContainer -or ($existing.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
            throw "Choose a regular OfficeRoutines destination at $Destination."
        }
        if ((Get-FileHash -LiteralPath $Source).Hash -eq (Get-FileHash -LiteralPath $Destination).Hash) { return }
    }

    $staged = Join-Path ([IO.Path]::GetDirectoryName($Destination)) ('.ofrt-' + [Guid]::NewGuid())
    try {
        [IO.File]::Copy($Source, $staged)
        if ($existing) {
            [IO.File]::Replace($staged, $Destination, [NullString]::Value)
        } else {
            [IO.File]::Move($staged, $Destination)
        }
    } catch {
        throw "Could not install $Destination. Close running OfficeRoutines jobs and stop the Office pilot before upgrading. $($_.Exception.Message)"
    } finally {
        if ([IO.File]::Exists($staged)) { [IO.File]::Delete($staged) }
    }
}

function New-InstallFolder([string] $Directory) {
    [void][IO.Directory]::CreateDirectory($Directory)
    if ((Get-Item -LiteralPath $Directory).Attributes -band [IO.FileAttributes]::ReparsePoint) {
        throw "Choose a regular install directory at $Directory."
    }
}

function Test-PathEntry([string] $PathValue, [string] $Directory) {
    foreach ($entry in $PathValue.Split(';')) {
        $expanded = [Environment]::ExpandEnvironmentVariables($entry.Trim().Trim('"'))
        if ($expanded.TrimEnd('\', '/') -ieq $Directory.TrimEnd('\', '/')) { return $true }
    }
    return $false
}

function Add-OfficeRoutinesPath([string] $Directory) {
    $registry = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey('Environment')
    try {
        $raw = $registry.GetValue('Path', $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
        $kind = [Microsoft.Win32.RegistryValueKind]::ExpandString
        if ($null -ne $raw) {
            $kind = $registry.GetValueKind('Path')
            if ($kind -notin @('String', 'ExpandString')) { throw 'The user PATH needs to be a string.' }
        }
        if (-not (Test-PathEntry ([string]$raw) $Directory)) {
            $next = if ($raw) { "$raw;$Directory" } else { $Directory }
            if ($next.Length -ge 32767) { throw 'The user PATH has no room for the install directory.' }
            $registry.SetValue('Path', $next, $kind)
        }
    } finally {
        $registry.Dispose()
    }
    if (-not (Test-PathEntry ([string]$env:Path) $Directory)) { $env:Path = "$env:Path;$Directory" }
}

function Install-DesktopShortcut([string] $Directory, [string] $Launcher) {
    [void][IO.Directory]::CreateDirectory($Directory)
    $path = Join-Path $Directory 'OfficeRoutines.lnk'
    $existing = Get-Item -LiteralPath $path -ErrorAction SilentlyContinue
    if ($existing -and ($existing.PSIsContainer -or ($existing.Attributes -band [IO.FileAttributes]::ReparsePoint))) {
        throw "An unrelated item occupies the OfficeRoutines shortcut path $path."
    }
    $description = 'Open OfficeRoutines saved-file jobs'
    $shell = New-Object -ComObject WScript.Shell
    $shortcut = $null
    try {
        $shortcut = $shell.CreateShortcut($path)
        if ($existing -and $shortcut.Description -cne $description) {
            throw "An unrelated shortcut already exists at $path."
        }
        $shortcut.TargetPath = Join-Path ([Environment]::SystemDirectory) 'WindowsPowerShell\v1.0\powershell.exe'
        $shortcut.Arguments = '-NoProfile -STA -WindowStyle Hidden -ExecutionPolicy RemoteSigned -File "' + $Launcher + '"'
        $shortcut.WorkingDirectory = [IO.Path]::GetDirectoryName($Launcher)
        $shortcut.IconLocation = (Join-Path $shortcut.WorkingDirectory 'ofrt.exe') + ',0'
        $shortcut.Description = $description
        $shortcut.Save()
    } finally {
        if ($shortcut) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($shortcut) }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($shell)
    }
    Write-Output "Installed $path"
}

$checks = @{}
$checksumPath = Join-Path $PSScriptRoot 'SHA256SUMS'
if (-not (Test-Path -LiteralPath $checksumPath -PathType Leaf)) {
    throw 'Extract the full OfficeRoutines Windows archive before installing.'
}
foreach ($line in Get-Content -LiteralPath $checksumPath) {
    if ($line -notmatch '^([0-9a-f]{64})  (.+)$') { throw 'The bundle checksum list is invalid.' }
    $checks.Add($Matches[2], $Matches[1])
}
$source = Get-CheckedBundleFile 'ofrt.exe'
$desktopSource = Get-CheckedBundleFile 'office-desktop.ps1'
$build = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'build.json') -Raw | ConvertFrom-Json
$output = & $source 'job' 'version'
if ($LASTEXITCODE -ne 0) { throw 'The bundled executable could not run. Check the archive architecture and Windows app policy.' }
$identity = $output | ConvertFrom-Json
if ($identity.version -ne $build.version -or $identity.source_sha256 -ne $build.source_sha256) {
    throw 'The executable does not match the bundle build information.'
}

$pilotFiles = @()
if ($OfficePilot) {
    $pilotFiles += [pscustomobject]@{ Source = Get-CheckedBundleFile 'office-pilot.ps1'; Target = 'office-pilot.ps1' }
    foreach ($name in @('pane.html', 'pane.css', 'pane.js', 'excel.js', 'recipes.js', 'workbook-jobs.js',
        'amount-review.js', 'document-pane.js', 'document-text.js', 'office-commands.js', 'office-export.js', 'recipe-prompt.js',
        'manifest.xml', 'word-manifest.xml', 'powerpoint-manifest.xml')) {
        $relative = "addin/$name"
        $pilotFiles += [pscustomobject]@{ Source = Get-CheckedBundleFile $relative; Target = $relative }
    }
}

New-InstallFolder $InstallDirectory
$installed = Join-Path $InstallDirectory 'ofrt.exe'
$launcher = Join-Path $InstallDirectory 'office-desktop.ps1'
Copy-InstalledFile $source $installed
Copy-InstalledFile $desktopSource $launcher
if (-not $NoPath) { Add-OfficeRoutinesPath $InstallDirectory }
if (-not $NoStartMenuShortcut) {
    Install-DesktopShortcut ([Environment]::GetFolderPath('Programs')) $launcher
}
if ($DesktopShortcut) {
    Install-DesktopShortcut ([Environment]::GetFolderPath('DesktopDirectory')) $launcher
}
Write-Output "Installed $installed"
Write-Output "OfficeRoutines $($identity.version)"

if ($OfficePilot) {
    New-InstallFolder (Join-Path $InstallDirectory 'addin')
    foreach ($file in $pilotFiles) {
        Copy-InstalledFile $file.Source (Join-Path $InstallDirectory $file.Target)
    }
    & (Join-Path $InstallDirectory 'office-pilot.ps1') -Action Install
}
