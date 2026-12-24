<#
.SYNOPSIS
  Registers a daily scheduled task that syncs yesterday's Copilot chat activity to Outlook.
.DESCRIPTION
  Runs Sync-CopilotLogToOutlook.ps1 for yesterday, every day of the week, as the current user.
  The task only runs while you are logged on (Outlook COM needs your interactive session) and is not
  elevated. If the machine was off or asleep at the scheduled time, it runs as soon as possible after.
.PARAMETER Time
  Time of day to run (default 8:00 AM).
.PARAMETER TaskName
  Scheduled task name.
.PARAMETER Unregister
  Remove the task instead of creating it.
.EXAMPLE
  .\Register-CopilotLogTask.ps1
.EXAMPLE
  .\Register-CopilotLogTask.ps1 -Time 7:30am
.EXAMPLE
  .\Register-CopilotLogTask.ps1 -Unregister
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [datetime]$Time = '8:00am',
    [string]$TaskName = 'CopilotLogToOutlook',
    [switch]$Unregister
)

if ($Unregister) {
    if ($PSCmdlet.ShouldProcess($TaskName, 'Unregister scheduled task')) {
        Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
        "Removed task '$TaskName'."
    }
    return
}

$script = Join-Path $PSScriptRoot 'Sync-CopilotLogToOutlook.ps1'
if (-not (Test-Path $script)) { throw "Not found: $script" }

$command = "& '$script' -From (Get-Date).Date.AddDays(-1) -To (Get-Date).Date.AddDays(-1)"
$action = New-ScheduledTaskAction -Execute 'powershell.exe' `
    -Argument "-NoProfile -ExecutionPolicy Bypass -Command `"$command`"" `
    -WorkingDirectory $PSScriptRoot
$trigger = New-ScheduledTaskTrigger -Daily -At $Time
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
$principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited

if ($PSCmdlet.ShouldProcess($TaskName, "Register daily task at $($Time.ToShortTimeString())")) {
    Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Settings $settings -Principal $principal `
        -Description 'Logs yesterday''s Copilot CLI and VS Code chat activity as Outlook calendar events.' -Force | Out-Null
    "Registered '$TaskName': daily at $($Time.ToShortTimeString()), as $env:USERDOMAIN\$env:USERNAME (only when logged on)."
}
