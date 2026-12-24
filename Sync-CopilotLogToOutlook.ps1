<#
.SYNOPSIS
  Runs the full pipeline: export Copilot CLI and VS Code chat messages -> build calendar events -> import into Outlook.
.PARAMETER From / To
  Local date range (default: today). A date-only -To includes that whole day.
.PARAMETER OutDir
  Folder for the generated CSVs (default: the "output" folder next to this script).
.PARAMETER Preview
  Do everything except create Outlook appointments (the import step runs with -WhatIf).
.PARAMETER SkipImport
  Stop after producing the CSVs.
.PARAMETER Sources
  Chat histories to include: CLI, VSCode (default both).
.PARAMETER ShowAs / Category
  Passed through to the Outlook import.
.EXAMPLE
  .\Sync-CopilotLogToOutlook.ps1 -Preview
.EXAMPLE
  .\Sync-CopilotLogToOutlook.ps1 -From 2026-12-15 -To 2026-12-16 -Category 'Copilot Log'
#>
param(
    [datetime]$From = (Get-Date).Date,
    [datetime]$To = (Get-Date).Date,
    [string]$OutDir = (Join-Path $PSScriptRoot 'output'),
    [switch]$Preview,
    [switch]$SkipImport,
    [ValidateSet('CLI', 'VSCode')][string[]]$Sources = @('CLI', 'VSCode'),
    [ValidateSet('Free', 'Tentative', 'Busy', 'OutOfOffice')][string]$ShowAs = 'Busy',
    [string]$Category
)

$ErrorActionPreference = 'Stop'
if ($From -gt $To) { throw '-From must not be later than -To.' }
if (-not (Test-Path $OutDir)) { New-Item $OutDir -ItemType Directory | Out-Null }

$label = if ($From.Date -eq $To.Date) { $From.ToString('yyyy-MM-dd') } else { "$($From.ToString('yyyy-MM-dd'))_to_$($To.ToString('yyyy-MM-dd'))" }
$messagesCsv = Join-Path $OutDir "copilot-cli-messages-$label.csv"
$vscodeCsv = Join-Path $OutDir "vscode-chat-messages-$label.csv"
$eventsCsv = Join-Path $OutDir "copilot-calendar-events-$label.csv"

Write-Host "`n[1/3] Exporting chat messages ($label)" -ForegroundColor Cyan
if ($Sources -contains 'CLI') {
    & (Join-Path $PSScriptRoot 'Export-CopilotMessages.ps1') -OutFile $messagesCsv -From $From -To $To -Local
}
if ($Sources -contains 'VSCode') {
    & (Join-Path $PSScriptRoot 'Export-VSCodeChatMessages.ps1') -OutFile $vscodeCsv -From $From -To $To -Local
}

Write-Host "`n[2/3] Building calendar events" -ForegroundColor Cyan
& (Join-Path $PSScriptRoot 'Get-CopilotCalendarEvents.ps1') -OutFile $eventsCsv -From $From -To $To -Sources $Sources

if ($SkipImport) { Write-Host "`nSkipping Outlook import. Events CSV: $eventsCsv"; return }
if (-not (Import-Csv $eventsCsv)) { Write-Host "`nNo events in range; nothing to import."; return }

Write-Host "`n[3/3] Importing into Outlook$(if ($Preview) { ' (preview only)' })" -ForegroundColor Cyan
$importArgs = @{ CsvPath = $eventsCsv; ShowAs = $ShowAs }
if ($Category) { $importArgs.Category = $Category }
if ($Preview) { $importArgs.WhatIf = $true }
& (Join-Path $PSScriptRoot 'Import-CopilotEventsToOutlook.ps1') @importArgs
