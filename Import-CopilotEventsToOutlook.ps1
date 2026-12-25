<#
.SYNOPSIS
  Imports events from the CSV produced by Get-CopilotCalendarEvents.ps1 into the default Outlook calendar.
.DESCRIPTION
  Uses classic desktop Outlook (COM). Events already on the calendar with the same subject, start and end
  are skipped, so re-running is safe. Use -WhatIf to preview.
.PARAMETER CsvPath
  CSV with Subject, Start, End columns.
.PARAMETER ShowAs
  Calendar availability for the created events (default Busy).
.PARAMETER Category
  Optional Outlook category to tag created events with.
.PARAMETER OutlookWaitSeconds
  If Outlook isn't running it is started, and this is how long to wait for it to become ready (default 120).
  The script fails with a clear error if it doesn't.
.EXAMPLE
  .\Import-CopilotEventsToOutlook.ps1 -CsvPath .\copilot-calendar-events-2026-12-18.csv -WhatIf
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][string]$CsvPath,
    [ValidateSet('Free', 'Tentative', 'Busy', 'OutOfOffice')][string]$ShowAs = 'Busy',
    [string]$Category,
    [ValidateRange(10, 600)][int]$OutlookWaitSeconds = 120
)

if (-not (Test-Path $CsvPath)) { throw "CSV not found: $CsvPath" }
$rows = Import-Csv $CsvPath
if (-not $rows) { 'CSV has no rows.'; return }

$outlook = $null
$deadline = (Get-Date).AddSeconds($OutlookWaitSeconds)
$launched = $false
while ($true) {
    try {
        $outlook = try { [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application') }
                   catch { New-Object -ComObject Outlook.Application }   # GetActiveObject can fail (MK_E_UNAVAILABLE) in scheduled-task context
        $null = $outlook.Session.GetDefaultFolder(9)   # throws until the profile is loaded
        break
    }
    catch {
        $outlook = $null
        $lastError = $_.Exception.Message
        # Only launch if no Outlook process exists; a running-but-not-ready Outlook (starting up, session locked) is just waited on
        if (-not $launched -and -not (Get-Process OUTLOOK -ErrorAction SilentlyContinue)) {
            $exe = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE' -ErrorAction SilentlyContinue).'(default)'
            if (-not $exe -or -not (Test-Path $exe)) { throw 'Classic Outlook is not installed or could not be located (the new Outlook app is not supported).' }
            Write-Host 'Outlook is not running; starting it...'
            Start-Process $exe -WindowStyle Minimized
            $launched = $true
        }
        if ((Get-Date) -ge $deadline) { throw "Outlook did not become available within $OutlookWaitSeconds seconds. Last error: $lastError (Outlook process running: $([bool](Get-Process OUTLOOK -ErrorAction SilentlyContinue)))" }
        Write-Host "Waiting for Outlook: $lastError"
        Start-Sleep -Seconds 5
    }
}
$calendar = $outlook.Session.GetDefaultFolder(9)   # olFolderCalendar
$busy = @{ Free = 0; Tentative = 1; Busy = 2; OutOfOffice = 3 }

$items = $calendar.Items
$items.IncludeRecurrences = $false
$items.Sort('[Start]')

$created = 0; $skipped = 0
foreach ($r in $rows) {
    $start = [datetime]::Parse($r.Start)
    $end = [datetime]::Parse($r.End)

    $dayStart = $start.Date.ToString('g'); $dayEnd = $start.Date.AddDays(1).ToString('g')
    $existing = $items.Restrict("[Start] >= '$dayStart' AND [Start] < '$dayEnd'")
    $dup = $false
    foreach ($e in $existing) {
        if ($e.Subject -eq $r.Subject -and $e.Start -eq $start -and $e.End -eq $end) { $dup = $true; break }
    }
    if ($dup) { Write-Host "Skip (exists): $($r.Subject) $start"; $skipped++; continue }

    if ($PSCmdlet.ShouldProcess("$($r.Subject) [$start - $end]", 'Create Outlook appointment')) {
        $a = $outlook.CreateItem(1)   # olAppointmentItem
        $a.ReminderSet = $false       # clear the default reminder before dates are set, so past events don't trigger a popup
        $a.Subject = $r.Subject
        $a.Start = $start
        $a.End = $end
        $a.ReminderSet = $false
        $a.BusyStatus = $busy[$ShowAs]
        if ($Category) { $a.Categories = $Category }
        $a.Save()
        $created++
    }
}
"Created: $created, skipped (already exist): $skipped"
