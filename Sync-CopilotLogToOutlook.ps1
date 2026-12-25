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
.PARAMETER Notify
  Show a popup when the run ends (summary on success, error on failure). Stays open until dismissed.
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
    [switch]$NoLog,
    [switch]$Notify,
    [int]$MaxLockWaitMinutes = 720
)

$ErrorActionPreference = 'Stop'
$summary = $null; $failure = $null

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

    # LogonUI.exe runs while the workstation is locked; Outlook can't start properly then
    $lockDeadline = (Get-Date).AddMinutes($MaxLockWaitMinutes)
    $wasLocked = [bool](Get-Process LogonUI -ErrorAction SilentlyContinue)
    if ($wasLocked) { Write-Host 'Workstation is locked; waiting for unlock...' }
    while (Get-Process LogonUI -ErrorAction SilentlyContinue) {
        if ((Get-Date) -ge $lockDeadline) { throw "Workstation stayed locked for $MaxLockWaitMinutes minutes." }
        Start-Sleep -Seconds 2
    }
    if ($wasLocked) { Write-Host 'Unlocked.'; Start-Sleep -Seconds 3 }   # brief settle; the Outlook step retries on its own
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

    if ($SkipImport) { $summary = "CSVs written (import skipped)."; Write-Host "`nSkipping Outlook import. Events CSV: $eventsCsv"; return }
    $eventRows = @(Import-Csv $eventsCsv)
    if (-not $eventRows) { $summary = 'No Copilot activity found; nothing to import.'; Write-Host "`nNo events in range; nothing to import."; return }

    Write-Host "`n[3/3] Importing into Outlook$(if ($Preview) { ' (preview only)' })" -ForegroundColor Cyan
    $importArgs = @{ CsvPath = $eventsCsv; ShowAs = $ShowAs }
    if ($Category) { $importArgs.Category = $Category }
    if ($Preview) { $importArgs.WhatIf = $true }
    $importOut = & (Join-Path $PSScriptRoot 'Import-CopilotEventsToOutlook.ps1') @importArgs
    $importOut | ForEach-Object { Write-Host $_ }
    $counts = ($importOut | Where-Object { $_ -is [string] -and $_ -like 'Created:*' } | Select-Object -Last 1)
    $summary = "$($eventRows.Count) event(s) found. $counts$(if ($Preview) { ' (preview: nothing created)' })"
    Write-Host "=== Run finished OK $(Get-Date -Format 'HH:mm:ss') ==="
}
catch {
    $failure = $_.Exception.Message
    Write-Host "=== Run FAILED: $failure" -ForegroundColor Red
    Write-Host $_.ScriptStackTrace
    throw
}
finally {
    if ($transcribing) { Stop-Transcript | Out-Null }
    if ($Notify) {
        $logHint = if ($transcribing) { "`n`nLog: $(Join-Path $LogDir "sync-$(Get-Date -Format 'yyyy-MM-dd').log")" } else { '' }
        $range = "$($From.ToString('yyyy-MM-dd')) to $($To.ToString('yyyy-MM-dd'))"
        try {
            $shell = New-Object -ComObject WScript.Shell
            # 0x1000 = always on top; 0x10 = error icon, 0x40 = information icon. Stays open until dismissed.
            if ($failure) { $null = $shell.Popup("Copilot log sync FAILED ($range)`n`n$failure$logHint", 0, 'Copilot Log to Outlook - FAILED', 0x1010) }
            else { $null = $shell.Popup("Copilot log sync completed ($range)`n`n$summary$logHint", 0, 'Copilot Log to Outlook', 0x1040) }
        }
        catch { Write-Warning "Could not show notification: $($_.Exception.Message)" }
    }
}
