# Summit Logistics - Response Checker Scheduled Task Setup
# Run once as Administrator to register the task.
# Runs response_checker.py every 2 hours, 8am–6pm, Monday–Friday.
#
# Usage (from PowerShell as Administrator):
#   .\setup_scheduled_task.ps1
#
# To remove the task later:
#   Unregister-ScheduledTask -TaskName "SummitResponseChecker" -Confirm:$false

$TaskName   = "SummitResponseChecker"
$ScriptDir  = Split-Path -Parent $MyInvocation.MyCommand.Definition
$PythonExe  = "python"   # Change to full path if needed, e.g. "C:\Python312\python.exe"
$LeadsFile  = Join-Path (Split-Path $ScriptDir) "summit_leadsheet.xlsx"
$Script     = Join-Path $ScriptDir "response_checker.py"
$LogFile    = Join-Path $ScriptDir "response_checker.log"

# Action: run python response_checker.py --file <leads> >> log
$Action = New-ScheduledTaskAction `
    -Execute "cmd.exe" `
    -Argument "/c `"$PythonExe`" `"$Script`" --file `"$LeadsFile`" >> `"$LogFile`" 2>&1" `
    -WorkingDirectory $ScriptDir

# Trigger: start at 8:00am, repeat every 2 hours for 10 hours (runs at 8,10,12,14,16,18)
# Monday–Friday only
$Trigger = New-ScheduledTaskTrigger `
    -Weekly `
    -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday `
    -At "08:00AM"

# Add 2-hour repetition within the trigger
$Trigger.Repetition = (New-ScheduledTaskTrigger -RepetitionInterval (New-TimeSpan -Hours 2) -RepetitionDuration (New-TimeSpan -Hours 10) -Once -At "08:00AM").Repetition

# Settings: run whether or not user is logged on, don't start if on battery (remove if needed)
$Settings = New-ScheduledTaskSettingsSet `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 5) `
    -MultipleInstances IgnoreNew `
    -StartWhenAvailable

# Register (or update if already exists)
if (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue) {
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
    Write-Host "Removed existing task."
}

Register-ScheduledTask `
    -TaskName $TaskName `
    -Action   $Action `
    -Trigger  $Trigger `
    -Settings $Settings `
    -RunLevel Highest `
    -Description "Summit Logistics: check Outlook inbox for lead replies every 2 hours (8am-6pm Mon-Fri)"

Write-Host ""
Write-Host "Task '$TaskName' registered successfully."
Write-Host "Logs will be written to: $LogFile"
Write-Host ""
Write-Host "To run immediately: Start-ScheduledTask -TaskName '$TaskName'"
Write-Host "To view in GUI:     taskschd.msc"
