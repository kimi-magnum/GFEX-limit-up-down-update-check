# Register two daily Windows scheduled tasks for GFEX parameter update.
# 08:40 runs first; 19:30 is the fallback if 08:40 did not complete successfully.
# Run this script once in PowerShell (as Administrator recommended).

$ErrorActionPreference = "Stop"

$taskNamePrefix = "GFEX日交易参数更新"
$legacyTaskName = "GFEX日交易参数更新"
$scriptPath = Join-Path $PSScriptRoot "run.bat"
$workingDir = $PSScriptRoot

$schedules = @(
    @{ Time = "08:40"; Name = "$taskNamePrefix-0840"; Description = "Primary run at 08:40." },
    @{ Time = "19:30"; Name = "$taskNamePrefix-1930"; Description = "Fallback run at 19:30 if 08:40 did not complete." }
)

if (-not (Test-Path $scriptPath)) {
    throw "Missing script: $scriptPath"
}

$legacyTask = Get-ScheduledTask -TaskName $legacyTaskName -ErrorAction SilentlyContinue
if ($legacyTask) {
    Unregister-ScheduledTask -TaskName $legacyTaskName -Confirm:$false
    Write-Host "Removed legacy task: $legacyTaskName"
}

foreach ($item in $schedules) {
    $existing = Get-ScheduledTask -TaskName $item.Name -ErrorAction SilentlyContinue
    if ($existing) {
        Unregister-ScheduledTask -TaskName $item.Name -Confirm:$false
    }

    $action = New-ScheduledTaskAction -Execute $scriptPath -WorkingDirectory $workingDir
    $trigger = New-ScheduledTaskTrigger -Daily -At $item.Time
    $settings = New-ScheduledTaskSettingsSet `
        -AllowStartIfOnBatteries `
        -DontStopIfGoingOnBatteries `
        -StartWhenAvailable `
        -WakeToRun `
        -ExecutionTimeLimit (New-TimeSpan -Hours 1)

    Register-ScheduledTask `
        -TaskName $item.Name `
        -Action $action `
        -Trigger $trigger `
        -Settings $settings `
        -Description $item.Description `
        -RunLevel Highest | Out-Null

    Write-Host "Registered task: $($item.Name) at $($item.Time)"
}

Write-Host ""
Write-Host "Schedule logic:"
Write-Host "- 08:40 is the primary run."
Write-Host "- 19:30 runs only if 08:40 did not finish successfully."
Write-Host "- If 08:40 already completed, 19:30 will skip automatically."
Write-Host ""
Write-Host "Important notes:"
Write-Host "1. The PC must be powered on (or sleeping with WakeToRun enabled) at the scheduled time."
Write-Host "2. If the PC was off during the scheduled time, StartWhenAvailable will run the task after boot."
Write-Host "3. A full shutdown still prevents the task from running until the next boot/start."
