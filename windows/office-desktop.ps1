using namespace System.Drawing
using namespace System.Windows.Forms
using namespace System.Threading

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$binary = Join-Path $PSScriptRoot 'ofrt.exe'
$focusName = 'Local\OfficeRoutines.Desktop.Focus'
$mutex = [Mutex]::new($false, 'Local\OfficeRoutines.Desktop')
$ownsWindow = $false
$script:focus = $null
$script:running = $null
$script:result = $null

function Join-Arguments([string[]] $Values) {
    ($Values | ForEach-Object { '"' + (($_ -replace '(\\*)"', '$1$1\"') -replace '(\\+)$', '$1$1') + '"' }) -join ' '
}

function Get-OfficeApplication([string] $Path) {
    switch ([IO.Path]::GetExtension($Path).ToLowerInvariant()) {
        '.xlsx' { @{ Name = 'Excel'; Executable = 'excel.exe' } }
        '.docx' { @{ Name = 'Word'; Executable = 'winword.exe' } }
        '.pptx' { @{ Name = 'PowerPoint'; Executable = 'powerpnt.exe' } }
    }
}

function Open-OfficeFile([string] $Path) {
    $file = Get-Item -LiteralPath $Path
    $application = Get-OfficeApplication $file.FullName
    if ($file.PSIsContainer -or -not $application) { throw 'Choose an Excel, Word, or PowerPoint file.' }
    $start = [Diagnostics.ProcessStartInfo]::new()
    $start.FileName = $application.Executable
    $start.Arguments = Join-Arguments @($file.FullName)
    $start.UseShellExecute = $true
    [void][Diagnostics.Process]::Start($start)
}

function Select-OfficeFile([string] $Folder) {
    $picker = [OpenFileDialog]::new()
    try {
        $picker.Filter = 'Office files (*.xlsx;*.docx;*.pptx)|*.xlsx;*.docx;*.pptx'
        if ($Folder) { $picker.InitialDirectory = $Folder }
        if ($picker.ShowDialog($form) -eq 'OK') { Open-OfficeFile $picker.FileName }
    } finally {
        $picker.Dispose()
    }
}

function Show-Status([string] $Message, [bool] $Failed = $false) {
    $status.Text = $Message
    $status.ForeColor = if ($Failed) { [SystemColors]::HotTrack } else { [SystemColors]::ControlText }
}

function Add-PathRow([string] $Title, [int] $Row, [scriptblock] $Browse) {
    $label = [Label]::new()
    $label.Text = $Title
    $label.AutoSize = $true
    $label.Anchor = 'Left'
    $field = [TextBox]::new()
    $field.Dock = 'Fill'
    $field.AccessibleName = $Title
    $choose = [Button]::new()
    $choose.Text = 'Browse...'
    $choose.AutoSize = $true
    $choose.Add_Click($Browse)
    $layout.Controls.Add($label, 0, $Row)
    $layout.Controls.Add($field, 1, $Row)
    $layout.Controls.Add($choose, 2, $Row)
    return $field
}

function Set-Result([string] $Path) {
    $script:result = $null
    $openResult.Enabled = $false
    $openResult.Text = 'Open result...'
    if (-not $Path) { return }
    $item = Get-Item -LiteralPath $Path -ErrorAction SilentlyContinue
    if (-not $item) { return }
    if ($item.PSIsContainer) {
        $script:result = $item
    } else {
        $application = Get-OfficeApplication $item.FullName
        if (-not $application) { return }
        $script:result = $item
        $openResult.Text = "Open in $($application.Name)"
    }
    $openResult.Enabled = $true
}

try {
    try { $ownsWindow = $mutex.WaitOne(0) }
    catch [AbandonedMutexException] { $ownsWindow = $true }
    if (-not $ownsWindow) {
        try {
            $existing = [EventWaitHandle]::OpenExisting($focusName)
            try { [void]$existing.Set() } finally { $existing.Dispose() }
        } catch [WaitHandleCannotBeOpenedException] {
            # The first window is still starting and will activate when shown.
        }
        return
    }

    Add-Type -AssemblyName System.Windows.Forms, System.Drawing
    [Application]::EnableVisualStyles()
    $form = [Form]::new()
    $form.Text = 'OfficeRoutines'
    $form.ClientSize = [Size]::new(620, 255)
    $form.MinimumSize = [Size]::new(590, 295)
    $form.StartPosition = 'CenterScreen'
    $form.Font = [Font]::new('Segoe UI', 10)
    $layout = [TableLayoutPanel]::new()
    $layout.Dock = 'Fill'
    $layout.Padding = [Padding]::new(16)
    $layout.ColumnCount = 3
    $layout.RowCount = 6
    [void]$layout.ColumnStyles.Add([ColumnStyle]::new('AutoSize'))
    [void]$layout.ColumnStyles.Add([ColumnStyle]::new('Percent', 100))
    [void]$layout.ColumnStyles.Add([ColumnStyle]::new('AutoSize'))
    for ($row = 0; $row -lt 5; $row++) { [void]$layout.RowStyles.Add([RowStyle]::new('AutoSize')) }
    $form.Controls.Add($layout)

    $title = [Label]::new()
    $title.Text = 'Saved-file jobs'
    $title.Font = [Font]::new($form.Font.FontFamily, [single]14, [FontStyle]::Bold)
    $title.AutoSize = $true
    $title.Margin = [Padding]::new(3, 0, 3, 12)
    $layout.Controls.Add($title, 0, 0)
    $layout.SetColumnSpan($title, 3)

    $jobField = Add-PathRow 'Saved job' 1 {
        $dialog = [OpenFileDialog]::new()
        try {
            $dialog.Filter = 'OfficeRoutines jobs (*.json)|*.json'
            if ($dialog.ShowDialog($form) -eq 'OK') { $jobField.Text = $dialog.FileName }
        } finally { $dialog.Dispose() }
    }
    $inputField = Add-PathRow 'Input folder (optional)' 2 {
        $dialog = [FolderBrowserDialog]::new()
        try {
            if ($dialog.ShowDialog($form) -eq 'OK') { $inputField.Text = $dialog.SelectedPath }
        } finally { $dialog.Dispose() }
    }
    $outputField = Add-PathRow 'New output path' 3 {
        $dialog = [SaveFileDialog]::new()
        try {
            $dialog.Title = 'Choose a new output file or folder name'
            $dialog.AddExtension = $false
            $dialog.OverwritePrompt = $false
            if ($dialog.ShowDialog($form) -eq 'OK') { $outputField.Text = $dialog.FileName }
        } finally { $dialog.Dispose() }
    }

    $actions = [FlowLayoutPanel]::new()
    $actions.AutoSize = $true
    $actions.Dock = 'Fill'
    $actions.Margin = [Padding]::new(0, 12, 0, 0)
    $layout.Controls.Add($actions, 0, 4)
    $layout.SetColumnSpan($actions, 3)
    $run = [Button]::new()
    $run.Text = 'Run job'
    $openFile = [Button]::new()
    $openFile.Text = 'Open Office file...'
    $openResult = [Button]::new()
    $openResult.Text = 'Open result...'
    $openResult.Enabled = $false
    foreach ($button in @($run, $openResult, $openFile)) {
        $button.AutoSize = $true
        $actions.Controls.Add($button)
    }
    $status = [Label]::new()
    $status.Dock = 'Fill'
    $status.UseMnemonic = $false
    $layout.Controls.Add($status, 0, 5)
    $layout.SetColumnSpan($status, 3)

    $openFile.Add_Click({
        try { Select-OfficeFile '' }
        catch { Show-Status $_.Exception.Message $true }
    })
    $openResult.Add_Click({
        try {
            if ($script:result.PSIsContainer) { Select-OfficeFile $script:result.FullName }
            else { Open-OfficeFile $script:result.FullName }
        } catch { Show-Status $_.Exception.Message $true }
    })
    $run.Add_Click({
        if ($script:running) { return }
        try {
            $job = Get-Item -LiteralPath $jobField.Text.Trim()
            if ($job.PSIsContainer) { throw 'Choose a saved job JSON file.' }
            $arguments = @('job', 'run')
            if ($inputField.Text.Trim()) { $arguments += @('--inputs', [IO.Path]::GetFullPath($inputField.Text.Trim())) }
            if ($outputField.Text.Trim()) { $arguments += @('--output', [IO.Path]::GetFullPath($outputField.Text.Trim())) }
            $arguments += @('--', $job.FullName)
            $start = [Diagnostics.ProcessStartInfo]::new()
            $start.FileName = $binary
            $start.Arguments = Join-Arguments $arguments
            $start.UseShellExecute = $false
            $start.CreateNoWindow = $true
            $start.RedirectStandardOutput = $true
            $start.RedirectStandardError = $true
            Set-Result ''
            $process = [Diagnostics.Process]::Start($start)
            $script:running = @{
                Process = $process
                Output = $process.StandardOutput.ReadToEndAsync()
                Error = $process.StandardError.ReadToEndAsync()
            }
            $run.Enabled = $false
            Show-Status 'Running job...'
        } catch { Show-Status $_.Exception.Message $true }
    })

    $timer = [System.Windows.Forms.Timer]::new()
    $timer.Interval = 120
    $timer.Add_Tick({
        if ($script:focus.WaitOne(0)) {
            if ($form.WindowState -eq 'Minimized') { $form.WindowState = 'Normal' }
            $form.Activate()
        }
        $active = $script:running
        if (-not $active -or -not $active.Process.HasExited -or -not $active.Output.IsCompleted -or -not $active.Error.IsCompleted) { return }
        try {
            if ($active.Process.ExitCode -ne 0) {
                $failure = $active.Error.GetAwaiter().GetResult().Trim()
                if (-not $failure) { $failure = "The job exited with code $($active.Process.ExitCode)." }
                throw $failure
            }
            $receipt = $active.Output.GetAwaiter().GetResult() | ConvertFrom-Json
            $path = $receipt.PSObject.Properties['output']
            if ($path) { Set-Result $path.Value }
            Show-Status 'Job complete.'
        } catch { Show-Status $_.Exception.Message $true }
        finally {
            $active.Process.Dispose()
            $script:running = $null
            $run.Enabled = $true
        }
    })
    $form.Add_FormClosing({
        param($sender, $event)
        if ($script:running) {
            $event.Cancel = $true
            Show-Status 'Wait for the current job to finish.'
        }
    })
    $form.Add_Shown({
        $script:focus = [EventWaitHandle]::new($false, 'AutoReset', $focusName)
        $timer.Start()
        $form.Activate()
    })
    try { [void]$form.ShowDialog() }
    finally {
        $timer.Dispose()
        $form.Dispose()
    }
} finally {
    if ($script:focus) { $script:focus.Dispose() }
    if ($ownsWindow) { $mutex.ReleaseMutex() }
    $mutex.Dispose()
}
