<#
.SYNOPSIS
  One-click order update: runs Claude Code without a chat window, reads new Outlook
  mail and updates the Excel order tracker.

.DESCRIPTION
  Used by the "Update Orders" desktop shortcut and the optional scheduled task
  (see Install-Shortcuts.ps1). Requires Claude Code (`claude`) signed in, and the
  classic-outlook plugin installed. Claude may ONLY use this plugin's tools here.
  A log of every run is kept in %LOCALAPPDATA%\claude-outlook\logs.

.PARAMETER Quiet
  Don't wait for a key press at the end (used by the scheduled task).
#>
param([switch]$Quiet)

$ErrorActionPreference = "Stop"
$logDir = Join-Path $env:LOCALAPPDATA "claude-outlook\logs"
New-Item -ItemType Directory -Force -Path $logDir | Out-Null
$log = Join-Path $logDir ("update-{0:yyyy-MM-dd_HHmmss}.log" -f (Get-Date))
Get-ChildItem $logDir -Filter "update-*.log" | Sort-Object Name -Descending | Select-Object -Skip 60 | Remove-Item -ErrorAction SilentlyContinue

function Finish([int]$code) {
    if (-not $Quiet) { Write-Host ""; Read-Host "Press Enter to close" | Out-Null }
    exit $code
}

Write-Host "Updating orders from Outlook..." -ForegroundColor Cyan

if (-not (Get-Command claude -ErrorAction SilentlyContinue)) {
    Write-Host "Claude Code ('claude') is not installed or not on PATH. See the README, 'Installation (Claude Code)'." -ForegroundColor Red
    Finish 2
}
if (-not (Get-Process OUTLOOK -ErrorAction SilentlyContinue)) {
    Write-Host "Classic Outlook is not running. Start Outlook, then press the button again." -ForegroundColor Yellow
    "Skipped: Outlook not running" | Out-File $log -Encoding utf8
    Finish 3
}

$prompt = @"
Update the Excel order tracker from Outlook now, following the classic-outlook track-orders skill in QUICK UPDATE mode:
continue from the newest processed email and process everything new, without asking me any questions.
If the tracker does not exist yet, or no import start date is set, do NOT create anything: stop and tell me to
run 'Choose Excel file', 'Set import start date' and the first 'Update orders now' in Claude first. End with a summary of at most 8 lines: emails reviewed, new orders, updated orders,
overdue orders, anything that needs my attention.
"@

# Only this plugin's tools are allowed; everything else is refused in this unattended run.
$allowed = "mcp__plugin_classic-outlook_outlook"

$ErrorActionPreference = "Continue"
& claude -p $prompt --allowedTools $allowed --output-format text 2>&1 | Tee-Object -FilePath $log
$code = $LASTEXITCODE
if ($code -eq 0) { Write-Host "`nDone. Log: $log" -ForegroundColor Green }
else { Write-Host "`nThe update failed (exit code $code). Log: $log" -ForegroundColor Red }
Finish $code
