<#
.SYNOPSIS
  Creates the "Update Orders" desktop button and, optionally, automatic updates.

.EXAMPLE
  .\Install-Shortcuts.ps1                 # desktop shortcut only
.EXAMPLE
  .\Install-Shortcuts.ps1 -EveryHours 2   # shortcut + update every 2 hours while you're logged in
.EXAMPLE
  .\Install-Shortcuts.ps1 -Remove         # remove the shortcut and the scheduled task
#>
param(
    [ValidateRange(1, 24)][int]$EveryHours = 0,
    [switch]$Remove
)

$ErrorActionPreference = "Stop"
$script = Join-Path $PSScriptRoot "Update-Orders.ps1"
$desktop = [Environment]::GetFolderPath("Desktop")
$lnkPath = Join-Path $desktop "Update Orders.lnk"
$taskName = "Claude - Update Orders"

if ($Remove) {
    Remove-Item $lnkPath -ErrorAction SilentlyContinue
    Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue
    Write-Host "Removed the desktop shortcut and the scheduled task." -ForegroundColor Green
    exit 0
}

if (-not (Test-Path $script)) { throw "Update-Orders.ps1 not found next to this script." }
$psArgs = "-NoProfile -ExecutionPolicy Bypass -File `"$script`""

# Desktop shortcut
$shell = New-Object -ComObject WScript.Shell
$lnk = $shell.CreateShortcut($lnkPath)
$lnk.TargetPath = (Get-Command powershell.exe).Source
$lnk.Arguments = $psArgs
$lnk.WorkingDirectory = $PSScriptRoot
$lnk.Description = "Read new Outlook mail and update the Excel order tracker (Claude)"
$outlook = Get-ChildItem "C:\Program Files*\Microsoft Office\root\Office16\OUTLOOK.EXE" -ErrorAction SilentlyContinue | Select-Object -First 1
if ($outlook) { $lnk.IconLocation = "$($outlook.FullName),0" }
$lnk.Save()
Write-Host "Created desktop shortcut: $lnkPath" -ForegroundColor Green

# Optional automatic updates. Runs only while you're logged in, because Outlook must be running in your session.
if ($EveryHours -gt 0) {
    $action = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "$psArgs -Quiet" -WorkingDirectory $PSScriptRoot
    $trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).Date.AddHours(7) `
        -RepetitionInterval (New-TimeSpan -Hours $EveryHours) -RepetitionDuration (New-TimeSpan -Days 3650)
    $principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited
    $settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -MultipleInstances IgnoreNew `
        -ExecutionTimeLimit (New-TimeSpan -Hours 2) -DontStopIfGoingOnBatteries -AllowStartIfOnBatteries
    Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Principal $principal `
        -Settings $settings -Description "Updates the Excel order tracker from Outlook every $EveryHours hour(s)." -Force | Out-Null
    Write-Host "Scheduled automatic updates every $EveryHours hour(s) (task '$taskName')." -ForegroundColor Green
    Write-Host "Logs: $env:LOCALAPPDATA\claude-outlook\logs" -ForegroundColor Gray
}
