param(
    [switch]$Uninstall
)

$ErrorActionPreference = "Stop"

$taskName = "Service GUID Processor Azure Token Helper"
$shortcutName = "Service GUID Processor Azure Token Helper.lnk"
$startupDirectory = Join-Path $env:APPDATA "Microsoft\Windows\Start Menu\Programs\Startup"
$shortcutPath = Join-Path $startupDirectory $shortcutName

if ($Uninstall) {
    $task = Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
    if ($task) {
        Stop-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
        Unregister-ScheduledTask -TaskName $taskName -Confirm:$false
    }
    if (Test-Path $shortcutPath) {
        Remove-Item -LiteralPath $shortcutPath
    }
    Write-Host "Removed the local token helper auto-start shortcut."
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

$oldTask = Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
if ($oldTask) {
    Stop-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
    Unregister-ScheduledTask -TaskName $taskName -Confirm:$false
}

if (-not (Test-Path $startupDirectory)) {
    New-Item -ItemType Directory -Path $startupDirectory -Force | Out-Null
}

$shell = New-Object -ComObject WScript.Shell
$shortcut = $shell.CreateShortcut($shortcutPath)
$shortcut.TargetPath = $helperRuntime
$shortcut.Arguments = "`"$helperPath`""
$shortcut.WorkingDirectory = $PSScriptRoot
$shortcut.WindowStyle = 7
$shortcut.Description = "Starts the standalone local Azure token helper at Windows sign-in."
$shortcut.Save()

Write-Host "Installed the standalone helper startup shortcut for the current Windows user."
Write-Host "Copy only azure_token_helper.py and this installer to another PC."

$healthy = $false
try {
    $health = Invoke-RestMethod -Uri "http://127.0.0.1:8765/health" -TimeoutSec 2
    $healthy = $health.status -eq "ok"
} catch {
    $healthy = $false
}
if (-not $healthy) {
    Start-Process `
        -FilePath $helperRuntime `
        -ArgumentList "`"$helperPath`"" `
        -WorkingDirectory $PSScriptRoot `
        -WindowStyle Hidden | Out-Null
    for ($attempt = 0; $attempt -lt 10; $attempt++) {
        Start-Sleep -Milliseconds 500
        try {
            $health = Invoke-RestMethod -Uri "http://127.0.0.1:8765/health" -TimeoutSec 2
            if ($health.status -eq "ok") { $healthy = $true; break }
        } catch {
            $healthy = $false
        }
    }
} else {
    Write-Host "The standalone helper is already running."
}
if ($healthy) {
    Write-Host "The helper is responding at http://127.0.0.1:8765."
} else {
    Write-Warning "The helper did not start. Run azure_token_helper.py with Python to inspect the error."
}
