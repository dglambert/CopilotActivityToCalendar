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
.EXAMPLE
  .\Import-CopilotEventsToOutlook.ps1 -CsvPath .\copilot-calendar-events-2026-12-18.csv -WhatIf
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][string]$CsvPath,
    [ValidateSet('Free', 'Tentative', 'Busy', 'OutOfOffice')][string]$ShowAs = 'Busy',
    [string]$Category
)

if (-not (Test-Path $CsvPath)) { throw "CSV not found: $CsvPath" }
$rows = Import-Csv $CsvPath
if (-not $rows) { 'CSV has no rows.'; return }

$outlook = New-Object -ComObject Outlook.Application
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
