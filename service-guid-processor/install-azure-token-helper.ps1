param(
    [switch]$Uninstall
)

$ErrorActionPreference = "Stop"

$taskName = "Service GUID Processor Azure Token Helper"
$shortcutName = "Service GUID Processor Azure Token Helper.lnk"
$startupDirectory = Join-Path $env:APPDATA "Microsoft\Windows\Start Menu\Programs\Startup"
$shortcutPath = Join-Path $startupDirectory $shortcutName
$installDirectory = Join-Path $env:LOCALAPPDATA "ServiceGuidProcessor\AzureTokenHelper"
$installedHelperPath = Join-Path $installDirectory "azure_token_helper.py"
$installedInstallerPath = Join-Path $installDirectory "install-azure-token-helper.ps1"
$installedLauncherPath = Join-Path $installDirectory "install-azure-token-helper.cmd"
$stdoutPath = Join-Path $installDirectory "helper.stdout.log"
$stderrPath = Join-Path $installDirectory "helper.stderr.log"

function Remove-LegacyScheduledTask {
    $getTask = Get-Command Get-ScheduledTask -ErrorAction SilentlyContinue
    $stopTask = Get-Command Stop-ScheduledTask -ErrorAction SilentlyContinue
    $unregisterTask = Get-Command Unregister-ScheduledTask -ErrorAction SilentlyContinue
    if (-not ($getTask -and $stopTask -and $unregisterTask)) {
        return
    }

    $task = Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
    if ($task) {
        Stop-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
        Unregister-ScheduledTask -TaskName $taskName -Confirm:$false
    }
}

function Stop-InstalledHelper {
    $getConnections = Get-Command Get-NetTCPConnection -ErrorAction SilentlyContinue
    $getProcessInfo = Get-Command Get-CimInstance -ErrorAction SilentlyContinue
    if (-not ($getConnections -and $getProcessInfo)) {
        return $false
    }

    try {
        $listeners = Get-NetTCPConnection -LocalPort 8765 -State Listen -ErrorAction SilentlyContinue
        foreach ($listener in $listeners) {
            $processInfo = Get-CimInstance Win32_Process -Filter "ProcessId = $($listener.OwningProcess)" -ErrorAction SilentlyContinue
            if ($processInfo -and $processInfo.CommandLine -and $processInfo.CommandLine.IndexOf($installedHelperPath, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
                Stop-Process -Id $listener.OwningProcess -Force -ErrorAction Stop
                return $true
            }
        }
    } catch {
        return $false
    }

    return $false
}

function Copy-IfDifferentPath {
    param(
        [string]$SourcePath,
        [string]$DestinationPath
    )

    $sourceFullPath = [System.IO.Path]::GetFullPath($SourcePath)
    $destinationFullPath = [System.IO.Path]::GetFullPath($DestinationPath)
    if (-not [string]::Equals($sourceFullPath, $destinationFullPath, [System.StringComparison]::OrdinalIgnoreCase)) {
        Copy-Item -LiteralPath $sourceFullPath -Destination $destinationFullPath -Force
    }
}

if ($Uninstall) {
    Remove-LegacyScheduledTask
    if (Test-Path $shortcutPath) {
        Remove-Item -LiteralPath $shortcutPath
    }
    if (Test-Path $installDirectory) {
        Remove-Item -LiteralPath $installDirectory -Recurse -Force
    }
    Write-Host "Removed the local token helper and its auto-start shortcut."
    return
}

$helperPath = Join-Path $PSScriptRoot "azure_token_helper.py"
if (-not (Test-Path $helperPath)) {
    throw "Standalone helper not found: $helperPath"
}
if (-not (Get-Command az -ErrorAction SilentlyContinue)) {
    throw "Azure CLI was not found. Install Azure CLI and sign in before installing the helper."
}

$pythonCandidates = @()
$pythonCommand = Get-Command python.exe -ErrorAction SilentlyContinue
if ($pythonCommand) {
    $pythonCandidates += $pythonCommand.Source
}
$pythonLauncher = Get-Command py.exe -ErrorAction SilentlyContinue
if ($pythonLauncher) {
    $launcherPython = & $pythonLauncher.Source -3 -c "import sys; print(sys.executable)" 2>$null | Select-Object -First 1
    if ($launcherPython) {
        $pythonCandidates += $launcherPython.Trim()
    }
}

$pythonPath = ""
foreach ($candidate in ($pythonCandidates | Select-Object -Unique)) {
    if (-not (Test-Path $candidate)) {
        continue
    }
    $versionText = & $candidate -c "import sys; print('%d.%d' % sys.version_info[:2])" 2>$null | Select-Object -First 1
    if ($versionText) {
        try {
            if ([version]$versionText.Trim() -ge [version]"3.9") {
                $pythonPath = $candidate
                break
            }
        } catch {
            continue
        }
    }
}
if (-not $pythonPath) {
    throw "Python 3.9 or newer was not found. Install Python 3.9+ and try again."
}

$helperRuntime = Join-Path (Split-Path $pythonPath) "pythonw.exe"
if (-not (Test-Path $helperRuntime)) {
    $helperRuntime = $pythonPath
}

Remove-LegacyScheduledTask

if (-not (Test-Path $startupDirectory)) {
    New-Item -ItemType Directory -Path $startupDirectory -Force | Out-Null
}
if (-not (Test-Path $installDirectory)) {
    New-Item -ItemType Directory -Path $installDirectory -Force | Out-Null
}
Copy-IfDifferentPath -SourcePath $helperPath -DestinationPath $installedHelperPath
Copy-IfDifferentPath -SourcePath $PSCommandPath -DestinationPath $installedInstallerPath
$launcherSource = Join-Path $PSScriptRoot "install-azure-token-helper.cmd"
if (Test-Path $launcherSource) {
    Copy-IfDifferentPath -SourcePath $launcherSource -DestinationPath $installedLauncherPath
}
$stoppedHelper = Stop-InstalledHelper
if ($stoppedHelper) {
    Write-Host "Stopped the previous helper so the updated version can start."
}

$shell = New-Object -ComObject WScript.Shell
$shortcut = $shell.CreateShortcut($shortcutPath)
$shortcut.TargetPath = $helperRuntime
$shortcut.Arguments = "`"$installedHelperPath`""
$shortcut.WorkingDirectory = $installDirectory
$shortcut.WindowStyle = 7
$shortcut.Description = "Starts the standalone local Azure token helper at Windows sign-in."
$shortcut.Save()

Write-Host "Installed the standalone helper startup shortcut for the current Windows user."
Write-Host "The helper is installed at $installDirectory."

$healthy = $false
try {
    $health = Invoke-RestMethod -Uri "http://127.0.0.1:8765/health" -TimeoutSec 2
    $healthy = $health.status -eq "ok"
} catch {
    $healthy = $false
}
if (-not $healthy) {
    foreach ($logPath in @($stdoutPath, $stderrPath)) {
        if (Test-Path $logPath) { Remove-Item -LiteralPath $logPath -Force }
    }
    $helperProcess = Start-Process `
        -FilePath $pythonPath `
        -ArgumentList "`"$installedHelperPath`"" `
        -WorkingDirectory $installDirectory `
        -WindowStyle Hidden `
        -RedirectStandardOutput $stdoutPath `
        -RedirectStandardError $stderrPath `
        -PassThru
    for ($attempt = 0; $attempt -lt 20; $attempt++) {
        Start-Sleep -Milliseconds 500
        try {
            $health = Invoke-RestMethod -Uri "http://127.0.0.1:8765/health" -TimeoutSec 2
            if ($health.status -eq "ok") { $healthy = $true; break }
        } catch {
            $healthy = $false
        }
        $helperProcess.Refresh()
        if ($helperProcess.HasExited) { break }
    }
} else {
    Write-Warning "Another helper is already running at port 8765. Restart Windows to load this installation."
}
if ($healthy) {
    Write-Host "The helper is responding at http://127.0.0.1:8765."
} else {
    $startupOutput = @()
    foreach ($logPath in @($stdoutPath, $stderrPath)) {
        if (Test-Path $logPath) {
            $startupOutput += Get-Content -LiteralPath $logPath
        }
    }
    $details = if ($startupOutput.Count) { [string]::Join([Environment]::NewLine, $startupOutput) } else { "No startup output was captured." }
    throw "The helper did not start. Startup details:`n$details"
}
