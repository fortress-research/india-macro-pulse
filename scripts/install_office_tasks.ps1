# India Macro Pulse — One-Click Windows Task Scheduler Installer (No Admin Required)
# Registers:
#   1. IndiaMacroPulse-DailyRefresh : runs daily at 08:30 IST and 19:30 IST
#   2. IndiaMacroPulse-Serve        : starts local dashboard server on port 8000 at user logon

$ErrorActionPreference = "Stop"
$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$RefreshScript = Join-Path $RepoRoot "scripts\office_daily_refresh.ps1"
$ServeScript = Join-Path $RepoRoot "scripts\office_serve.ps1"

$Settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable `
    -ExecutionTimeLimit (New-TimeSpan -Hours 1)

# 1. Twice-daily automated pipeline refresh (08:30 IST & 19:30 IST)
$RefreshAction = New-ScheduledTaskAction `
    -Execute "powershell.exe" `
    -Argument "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$RefreshScript`" -Mode daily" `
    -WorkingDirectory $RepoRoot

$TriggerMorning = New-ScheduledTaskTrigger -Daily -At "08:30"
$TriggerEvening = New-ScheduledTaskTrigger -Daily -At "19:30"

Register-ScheduledTask `
    -TaskName "IndiaMacroPulse-DailyRefresh" `
    -Action $RefreshAction `
    -Trigger @($TriggerMorning, $TriggerEvening) `
    -Settings $Settings `
    -Description "Refreshes India Macro Pulse DuckDB and static JSON at 08:30 and 19:30 IST." `
    -Force | Out-Null

# 2. Local office HTTP server on port 8000 at logon
$ServeSettings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -ExecutionTimeLimit (New-TimeSpan -Days 0)

$ServeAction = New-ScheduledTaskAction `
    -Execute "powershell.exe" `
    -Argument "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$ServeScript`"" `
    -WorkingDirectory $RepoRoot

$TriggerLogon = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME

Register-ScheduledTask `
    -TaskName "IndiaMacroPulse-Serve" `
    -Action $ServeAction `
    -Trigger $TriggerLogon `
    -Settings $ServeSettings `
    -Description "Serves India Macro Pulse dashboard (dist/) on http://0.0.0.0:8000 at user logon." `
    -Force | Out-Null

Write-Host "Installed Windows Scheduled Tasks:" -ForegroundColor Green
Write-Host "  1. IndiaMacroPulse-DailyRefresh (08:30 & 19:30 daily)"
Write-Host "  2. IndiaMacroPulse-Serve        (at logon -> http://localhost:8000)"
