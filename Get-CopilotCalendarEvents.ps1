<#
.SYNOPSIS
  Turns Copilot CLI and VS Code Copilot Chat message history into proposed calendar events.
.DESCRIPTION
  Per session, each message marks the 15-minute slot it was sent in (aligned to :00/:15/:30/:45,
  local time). Runs of back-to-back occupied slots become one event spanning those slots.
  A single empty slot ends the event. Titles end with "Copilot CLI Chat" or "VS Code Chat".
.PARAMETER From / To
  Local date range. A date-only -To includes that whole day.
.PARAMETER OutFile
  Destination CSV of proposed events.
.PARAMETER SlotMinutes
  Slot size (default 15).
.PARAMETER Sources
  Which histories to include: CLI, VSCode (default both).
.EXAMPLE
  .\Get-CopilotCalendarEvents.ps1 -From 2026-12-18 -To 2026-12-18
#>
param(
    [datetime]$From,
    [datetime]$To,
    [string]$OutFile = (Join-Path $HOME 'copilot-calendar-events.csv'),
    [int]$SlotMinutes = 15,
    [ValidateSet('CLI', 'VSCode')][string[]]$Sources = @('CLI', 'VSCode')
)

$exportArgs = @{ Local = $true }
if ($PSBoundParameters.ContainsKey('From')) { $exportArgs.From = $From }
if ($PSBoundParameters.ContainsKey('To'))   { $exportArgs.To = $To }

$sourceDefs = @{
    CLI    = @{ Script = 'Export-CopilotMessages.ps1';   Suffix = 'Copilot CLI Chat' }
    VSCode = @{ Script = 'Export-VSCodeChatMessages.ps1'; Suffix = 'VS Code Chat' }
}

$tmpFiles = @()
try {
    $slotTicks = [timespan]::FromMinutes($SlotMinutes).Ticks
    $msgs = foreach ($src in $Sources) {
        $def = $sourceDefs[$src]
        $tmp = Join-Path $env:TEMP "copilot-messages-$src-tmp.csv"
        $tmpFiles += $tmp
        try { & (Join-Path $PSScriptRoot $def.Script) -OutFile $tmp @exportArgs | Out-Null }
        catch { Write-Warning "Skipping ${src}: $($_.Exception.Message)"; continue }
        Import-Csv $tmp | ForEach-Object {
            $t = [datetimeoffset]::Parse($_.Timestamp).LocalDateTime
            [pscustomobject]@{
                Subject = "$(if ($_.SessionName) { $_.SessionName } else { "Session $($_.SessionId.Substring(0,8))" }) - $($def.Suffix)"
                Slot    = [datetime]::new([math]::Floor($t.Ticks / $slotTicks) * $slotTicks)
            }
        }
    }

    $events = foreach ($g in ($msgs | Group-Object Subject)) {
        $slots = $g.Group | Sort-Object Slot | Select-Object -ExpandProperty Slot -Unique
        $start = $null; $prev = $null; $count = 0
        foreach ($s in $slots) {
            if ($null -ne $prev -and ($s - $prev).TotalMinutes -eq $SlotMinutes) {
                $count++
            } else {
                if ($null -ne $start) { [pscustomobject]@{ Subject = $g.Name; Start = $start; End = $prev.AddMinutes($SlotMinutes); Slots = $count } }
                $start = $s; $count = 1
            }
            $prev = $s
        }
        if ($null -ne $start) { [pscustomobject]@{ Subject = $g.Name; Start = $start; End = $prev.AddMinutes($SlotMinutes); Slots = $count } }
    }

    $events = $events | Sort-Object Start
    $events | Select-Object Subject, Start, End | Export-Csv $OutFile -NoTypeInformation -Encoding UTF8
    $events | Format-Table Subject, Start, End, @{n='Minutes';e={$_.Slots * $SlotMinutes}} -AutoSize
    "$(@($events).Count) events -> $OutFile"
}
finally { $tmpFiles | ForEach-Object { Remove-Item $_ -ErrorAction SilentlyContinue } }
