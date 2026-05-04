<#
.SYNOPSIS
    Set up Windows Task Scheduler job for HOAi Financial Dashboard auto-refresh.
.DESCRIPTION
    Creates a scheduled task that runs every 30 minutes during business hours (7 AM - 8 PM ET).
    The task runs the full pipeline: fetch data → generate Excel.
#>

$ErrorActionPreference = "Stop"

$TaskName = "HOAi Financial Dashboard Refresh"
$TaskDescription = "Fetches Supabase + provider data and generates financial Excel workbook every 30 minutes"
$DashboardDir = Join-Path $env:USERPROFILE "financial-dashboard"
$PythonExe = "python"

# Build the command that runs both steps
$ScriptPath = Join-Path $DashboardDir "run-refresh.bat"

# Write the batch file
@"
@echo off
cd /d "$DashboardDir"
echo [%date% %time%] Starting HOAi Financial Dashboard refresh...
$PythonExe fetch-financial-data.py
if errorlevel 1 echo [%date% %time%] WARN: fetch-financial-data.py failed
$PythonExe generate-financial.py
if errorlevel 1 echo [%date% %time%] WARN: generate-financial.py failed
echo [%date% %time%] HOAi Financial Dashboard refresh complete.
"@ | Set-Content -Path $ScriptPath -Encoding ASCII

Write-Host "Created batch script: $ScriptPath"

# Remove existing task if present
$existing = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
if ($existing) {
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
    Write-Host "Removed existing task: $TaskName"
}

# Create the scheduled task
$Action = New-ScheduledTaskAction -Execute "cmd.exe" -Argument "/c `"$ScriptPath`"" -WorkingDirectory $DashboardDir

# Trigger: daily at 7 AM, repeating every 30 minutes for 13 hours (until 8 PM)
$Trigger = New-ScheduledTaskTrigger -Daily -At "7:00AM" -DaysInterval 1
$Trigger.Repetition.Interval = "PT30M"
$Trigger.Repetition.Duration = "PT13H"

# Settings
$Settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable `
    -RunOnlyIfNetworkAvailable `
    -MultipleInstances IgnoreNew `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 10)

$Principal = New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive -RunLevel Highest

Register-ScheduledTask `
    -TaskName $TaskName `
    -Description $TaskDescription `
    -Action $Action `
    -Trigger $Trigger `
    -Settings $Settings `
    -Principal $Principal

Write-Host ""
Write-Host "Task '$TaskName' registered successfully."
Write-Host "  Schedule: Every 30 minutes, 7 AM - 8 PM"
Write-Host "  Script:   $ScriptPath"
Write-Host ""
Write-Host "To test immediately:"
Write-Host "  Start-ScheduledTask -TaskName '$TaskName'"
Write-Host ""
Write-Host "To view status:"
Write-Host "  Get-ScheduledTask -TaskName '$TaskName' | Get-ScheduledTaskInfo"
