<#
.SYNOPSIS
  Runs the full pipeline: export Copilot CLI and VS Code chat messages -> build calendar events -> import into Outlook.
.PARAMETER From / To
  Local date range (default: today). A date-only -To includes that whole day.
.PARAMETER LookbackDays
  Catch-up mode: process the last N completed days (yesterday and the N-1 days before it; today is excluded).
  Cannot be combined with -From/-To. Days already imported are skipped by the duplicate check.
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
.PARAMETER LogDir
  Folder for run logs (default: the "logs" folder next to this script). One file per day, appended to.
.PARAMETER LogRetentionDays
  Delete logs older than this many days (default 30).
.PARAMETER NoLog
  Don't write a log file.
.EXAMPLE
  .\Sync-CopilotLogToOutlook.ps1 -Preview
.EXAMPLE
  .\Sync-CopilotLogToOutlook.ps1 -From 2026-12-15 -To 2026-12-16 -Category 'Copilot Log'
#>
param(
    [datetime]$From = (Get-Date).Date,
    [datetime]$To = (Get-Date).Date,
    [ValidateRange(1, 90)][int]$LookbackDays,
    [string]$OutDir = (Join-Path $PSScriptRoot 'output'),
    [switch]$Preview,
    [switch]$SkipImport,
    [ValidateSet('CLI', 'VSCode')][string[]]$Sources = @('CLI', 'VSCode'),
    [ValidateSet('Free', 'Tentative', 'Busy', 'OutOfOffice')][string]$ShowAs = 'Busy',
    [string]$Category,
    [string]$LogDir = (Join-Path $PSScriptRoot 'logs'),
    [int]$LogRetentionDays = 30,
    [switch]$NoLog
)

$ErrorActionPreference = 'Stop'

if ($PSBoundParameters.ContainsKey('LookbackDays')) {
    if ($PSBoundParameters.ContainsKey('From') -or $PSBoundParameters.ContainsKey('To')) { throw '-LookbackDays cannot be combined with -From/-To.' }
    $From = (Get-Date).Date.AddDays(-$LookbackDays)
    $To = (Get-Date).Date.AddDays(-1)
}

$transcribing = $false
if (-not $NoLog) {
    if (-not (Test-Path $LogDir)) { New-Item $LogDir -ItemType Directory | Out-Null }
    Get-ChildItem $LogDir -Filter 'sync-*.log' -File |
        Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-$LogRetentionDays) } |
        Remove-Item -ErrorAction SilentlyContinue
    Start-Transcript -Path (Join-Path $LogDir "sync-$(Get-Date -Format 'yyyy-MM-dd').log") -Append | Out-Null
    $transcribing = $true
}

try {
    Write-Host "=== Run started $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') | range $($From.ToString('yyyy-MM-dd')) to $($To.ToString('yyyy-MM-dd')) | sources $($Sources -join ',')$(if ($Preview) { ' | PREVIEW' })$(if ($SkipImport) { ' | SKIP IMPORT' }) ==="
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
    Write-Host "=== Run finished OK $(Get-Date -Format 'HH:mm:ss') ==="
}
catch {
    Write-Host "=== Run FAILED: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host $_.ScriptStackTrace
    throw
}
finally {
    if ($transcribing) { Stop-Transcript | Out-Null }
}
