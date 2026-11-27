[CmdletBinding()]
param(
    [ValidateSet('Install', 'Start', 'Stop', 'Remove')]
    [string] $Action = 'Start'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
    throw 'Use this companion setup on Windows.'
}

$account = [Security.Principal.WindowsIdentity]::GetCurrent()
$taskName = "OfficeRoutines Companion $($account.User.Value)"
$legacyTaskName = "OfficeRelay Companion $($account.User.Value)"
$taskPath = '\'
$description = 'OfficeRoutines per-user localhost companion'
$binary = Join-Path $PSScriptRoot 'ofrt.exe'
$legacyBinary = Join-Path $PSScriptRoot 'officerelay.exe'
$addin = Join-Path $PSScriptRoot 'addin'
$data = [Environment]::GetFolderPath('LocalApplicationData')
$state = Join-Path $data 'OfficeRoutines\pilot'
$legacyState = Join-Path $data 'OfficeRelay\pilot'
if (Test-Path -LiteralPath $legacyState) { $state = $legacyState }
if (Get-ScheduledTask -TaskName $legacyTaskName -TaskPath $taskPath -ErrorAction SilentlyContinue) {
    if (Get-ScheduledTask -TaskName $taskName -TaskPath $taskPath -ErrorAction SilentlyContinue) {
        throw 'Two Office companion tasks are registered for this user.'
    }
    # Upgrades keep the task definition and change its executable in place.
    $taskName = $legacyTaskName
    $description = 'OfficeRelay per-user localhost companion'
}
$tls = Join-Path $state 'tls'
$connection = Join-Path $state 'connection.json'
$certificateFile = Join-Path $tls 'localhost.crt'
$trustRecord = Join-Path $state 'installed-certificate.txt'
$developerKey = 'Software\Microsoft\Office\16.0\WEF\Developer'

function Get-PilotTask {
    $task = Get-ScheduledTask -TaskName $taskName -TaskPath $taskPath -ErrorAction SilentlyContinue
    if ($task) {
        $actions = @($task.Actions)
        if ($task.Description -ne $description -or $actions.Count -ne 1) {
            throw 'The OfficeRoutines task belongs to a different installation.'
        }
        $execute = $actions[0].Execute
        if ($execute -ine $binary -and ($taskName -ne $legacyTaskName -or $execute -ine $legacyBinary)) {
            throw 'The OfficeRoutines task belongs to a different installation.'
        }
    }
    return $task
}

function Initialize-PilotState {
    $alreadyExisted = Test-Path -LiteralPath $state
    New-Item -ItemType Directory -Path $state -Force | Out-Null
    if ((Get-Item -LiteralPath $state).Attributes -band [IO.FileAttributes]::ReparsePoint) {
        throw 'The Office pilot state needs a regular directory.'
    }
    if ($alreadyExisted) {
        $owner = (Get-Acl -LiteralPath $state).GetOwner([Security.Principal.SecurityIdentifier])
        if ($owner.Value -ne $account.User.Value) { throw 'The current user must own the Office pilot state.' }
    }

    $private = [Security.AccessControl.DirectorySecurity]::new()
    $private.SetOwner($account.User)
    $private.SetAccessRuleProtection($true, $false)
    $inherit = [Security.AccessControl.InheritanceFlags]::ObjectInherit -bor [Security.AccessControl.InheritanceFlags]::ContainerInherit
    $rule = [Security.AccessControl.FileSystemAccessRule]::new(
        $account.User, [Security.AccessControl.FileSystemRights]::FullControl, $inherit,
        [Security.AccessControl.PropagationFlags]::None, [Security.AccessControl.AccessControlType]::Allow)
    $private.AddAccessRule($rule)
    Set-Acl -LiteralPath $state -AclObject $private
}

function Read-PilotManifests {
    foreach ($name in @('manifest.xml', 'word-manifest.xml', 'powerpoint-manifest.xml')) {
        $path = Join-Path $addin $name
        $settings = [Xml.XmlReaderSettings]::new()
        $settings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
        $reader = [Xml.XmlReader]::Create($path, $settings)
        try {
            $manifest = [Xml.XmlDocument]::new()
            $manifest.XmlResolver = $null
            $manifest.Load($reader)
        } finally {
            $reader.Dispose()
        }
        $namespace = [Xml.XmlNamespaceManager]::new($manifest.NameTable)
        $namespace.AddNamespace('office', 'http://schemas.microsoft.com/office/appforoffice/1.1')
        $id = $manifest.SelectSingleNode('/office:OfficeApp/office:Id', $namespace)
        $location = $manifest.SelectSingleNode('/office:OfficeApp/office:DefaultSettings/office:SourceLocation', $namespace)
        if ($null -eq $id -or $null -eq $location -or $location.GetAttribute('DefaultValue') -cne 'https://localhost:8765/pane.html') {
            throw "Invalid OfficeRoutines pilot manifest $name."
        }
        [pscustomobject]@{ Id = [Guid]::Parse($id.InnerText).ToString(); Path = $path }
    }
}

function Start-PilotCompanion {
    $task = Get-PilotTask
    if (-not $task) { throw 'Install the Office pilot first.' }
    if ($task.State -ne 'Running') { Start-ScheduledTask -TaskName $taskName -TaskPath $taskPath }
    $deadline = [DateTime]::UtcNow.AddSeconds(15)
    while ([DateTime]::UtcNow -lt $deadline) {
        if (Test-Path -LiteralPath $connection -PathType Leaf) {
            try {
                $code = & $binary 'job' 'pairing-code' '--excel' $connection 2>$null
                if ($LASTEXITCODE -eq 0 -and $code -and (Get-PilotTask).State -eq 'Running') { return $code }
            } catch {
                # The task may have replaced a stale connection file during startup.
            }
        }
        Start-Sleep -Milliseconds 250
    }
    $result = Get-ScheduledTaskInfo -TaskName $taskName -TaskPath $taskPath
    throw "OfficeRoutines did not become ready on localhost:8765. The task returned $($result.LastTaskResult)."
}

function Stop-PilotCompanion {
    $task = Get-PilotTask
    if ($task -and $task.State -eq 'Running') {
        Stop-ScheduledTask -TaskName $taskName -TaskPath $taskPath
    }
}

function New-PilotTaskAction {
    $arguments = @('job', 'serve', '--transport', 'https', '--port', '8765',
        '--cert', $certificateFile, '--key', (Join-Path $tls 'localhost.key'),
        '--addin', $addin, '--connection', $connection,
        '--enrollment', (Join-Path $state 'excel.enrollment'),
        '--desktop', (Join-Path $PSScriptRoot 'office-desktop.ps1'), '--private-pairing-code')
    $quoted = ($arguments | ForEach-Object { '"' + $_ + '"' }) -join ' '
    New-ScheduledTaskAction -Execute $binary -Argument $quoted -WorkingDirectory $PSScriptRoot
}

function Register-PilotTask($StartAction) {
    $logon = New-ScheduledTaskTrigger -AtLogOn -User $account.Name
    $principal = New-ScheduledTaskPrincipal -UserId $account.Name -LogonType Interactive -RunLevel Limited
    $settings = @{
        ExecutionTimeLimit = [TimeSpan]::Zero
        MultipleInstances = 'IgnoreNew'
        AllowStartIfOnBatteries = $true
        DontStopIfGoingOnBatteries = $true
    }
    $registration = @{
        TaskName = $taskName
        TaskPath = $taskPath
        Description = $description
        Action = $StartAction
        Trigger = $logon
        Principal = $principal
        Settings = New-ScheduledTaskSettingsSet @settings
    }
    Register-ScheduledTask @registration | Out-Null
}

function Add-PilotCertificateTrust {
    $pem = [IO.File]::ReadAllText($certificateFile)
    $data = [Convert]::FromBase64String(($pem -replace '-----BEGIN CERTIFICATE-----|-----END CERTIFICATE-----|\s', ''))
    $certificate = [Security.Cryptography.X509Certificates.X509Certificate2]::new($data)
    $store = [Security.Cryptography.X509Certificates.X509Store]::new('Root', 'CurrentUser')
    try {
        $store.Open('ReadWrite')
        if ($store.Certificates.Find('FindByThumbprint', $certificate.Thumbprint, $false).Count -gt 0) { return $false }
        $store.Add($certificate)
        try {
            [IO.File]::WriteAllText($trustRecord, $certificate.Thumbprint)
        } catch {
            $store.Remove($certificate)
            throw
        }
        return $true
    } finally {
        $store.Dispose()
        $certificate.Dispose()
    }
}

function Remove-PilotCertificateTrust {
    if (-not (Test-Path -LiteralPath $trustRecord -PathType Leaf)) { return }
    $thumbprint = [IO.File]::ReadAllText($trustRecord).Trim()
    if ($thumbprint -notmatch '^[0-9a-f]{40}$') { throw 'The Office pilot certificate record is invalid.' }
    $store = [Security.Cryptography.X509Certificates.X509Store]::new('Root', 'CurrentUser')
    try {
        $store.Open('ReadWrite')
        foreach ($cert in $store.Certificates.Find('FindByThumbprint', $thumbprint, $false)) {
            $store.Remove($cert)
        }
        [IO.File]::Delete($trustRecord)
    } finally {
        $store.Dispose()
    }
}

function Write-PilotConnection([string] $Code) {
    Write-Output 'Office pilot companion is running at https://localhost:8765.'
    Write-Output "Connection file $connection"
    Write-Output "Pairing code $Code"
}

switch ($Action) {
    'Start' {
        Write-PilotConnection (Start-PilotCompanion)
    }
    'Stop' {
        Stop-PilotCompanion
        Write-Output 'Office pilot companion stopped.'
    }
    'Remove' {
        $task = Get-PilotTask
        $manifests = @(Read-PilotManifests)
        Stop-PilotCompanion
        if ($task) { Unregister-ScheduledTask -TaskName $taskName -TaskPath $taskPath -Confirm:$false }
        $registry = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($developerKey, $true)
        if ($registry) {
            try {
                foreach ($manifest in $manifests) {
                    if ($registry.GetValue($manifest.Id) -ieq $manifest.Path) { $registry.DeleteValue($manifest.Id, $false) }
                }
            } finally {
                $registry.Dispose()
            }
        }
        Remove-PilotCertificateTrust
        Write-Output 'Removed the Office pilot registrations and companion task.'
    }
    'Install' {
        $task = Get-PilotTask
        $manifests = @(Read-PilotManifests)
        Initialize-PilotState
        & $binary 'job' 'local-cert' '--directory' $tls
        if ($LASTEXITCODE -ne 0) { throw 'Could not prepare the localhost certificate.' }

        $registry = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($developerKey)
        $createdTask = $false
        $updatedTask = $false
        $wasRunning = $false
        $addedTrust = $false
        $registered = @()
        try {
            foreach ($manifest in $manifests) {
                $current = $registry.GetValue($manifest.Id)
                if ($null -ne $current -and $current -ine $manifest.Path) {
                    throw "Office already has a different registration for $($manifest.Id)."
                }
            }
            $startAction = New-PilotTaskAction
            if (-not $task) {
                Register-PilotTask $startAction
                $createdTask = $true
            } else {
                $previousAction = @($task.Actions)[0]
                if ($previousAction.Execute -ine $startAction.Execute -or
                    $previousAction.Arguments -cne $startAction.Arguments -or
                    $previousAction.WorkingDirectory -ine $startAction.WorkingDirectory) {
                    $wasRunning = $task.State -eq 'Running'
                    Stop-PilotCompanion
                    $updatedTask = $true
                    Set-ScheduledTask -TaskName $taskName -TaskPath $taskPath -Action $startAction | Out-Null
                }
            }
            $code = Start-PilotCompanion
            $addedTrust = Add-PilotCertificateTrust
            # The Office development registry maps each XML manifest ID to its local file.
            foreach ($manifest in $manifests) {
                if ($null -eq $registry.GetValue($manifest.Id)) {
                    $registry.SetValue($manifest.Id, $manifest.Path, [Microsoft.Win32.RegistryValueKind]::String)
                    $registered += $manifest
                }
            }
            Write-PilotConnection $code
            Write-Output 'The Excel, Word, and PowerPoint test manifests are registered. Reopen Office to load the test pane.'
        } catch {
            foreach ($manifest in $registered) {
                if ($registry.GetValue($manifest.Id) -ieq $manifest.Path) { $registry.DeleteValue($manifest.Id, $false) }
            }
            if ($addedTrust) { Remove-PilotCertificateTrust }
            if ($createdTask) {
                Stop-PilotCompanion
                Unregister-ScheduledTask -TaskName $taskName -TaskPath $taskPath -Confirm:$false
            } elseif ($updatedTask) {
                Stop-PilotCompanion
                Set-ScheduledTask -TaskName $taskName -TaskPath $taskPath -Action $task.Actions | Out-Null
                if ($wasRunning) { Start-ScheduledTask -TaskName $taskName -TaskPath $taskPath }
            }
            throw
        } finally {
            $registry.Dispose()
        }
    }
}
