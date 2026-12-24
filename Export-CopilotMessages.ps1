<#
.SYNOPSIS
  Exports messages you sent to Copilot CLI (session name, timestamp, message) to CSV.
.PARAMETER OutFile
  Destination CSV path.
.PARAMETER From
  Start of range (local time). A date-only value starts at 00:00.
.PARAMETER To
  End of range (local time). A date-only value includes that whole day.
  If only -From is given, the range runs through now.
.PARAMETER Local
  Write timestamps in local time instead of UTC.
.EXAMPLE
  .\Export-CopilotMessages.ps1 -From (Get-Date).Date.AddDays(-1) -To (Get-Date).Date.AddDays(-1)   # yesterday
#>
param(
    [string]$OutFile = (Join-Path $HOME 'copilot-cli-messages.csv'),
    [datetime]$From,
    [datetime]$To,
    [switch]$Local
)

$db = Join-Path $HOME '.copilot\session-store.db'
if (-not (Test-Path $db)) { throw "Session store not found: $db" }
if (-not (Get-Command python -ErrorAction SilentlyContinue)) { throw 'Python (with built-in sqlite3) is required.' }

$py = @'
import sqlite3, csv, sys, json
from datetime import datetime, timezone
db, out, frm, to, local = sys.argv[1:6]
def parse(s):
    return datetime.fromisoformat(s.replace("Z", "+00:00"))
con = sqlite3.connect("file:" + db.replace("\\", "/") + "?mode=ro", uri=True)
q = """select coalesce(s.summary,''), s.id, t.timestamp, coalesce(t.user_message,'')
       from turns t join sessions s on s.id = t.session_id order by t.timestamp"""
with open(out, "w", newline="", encoding="utf-8-sig") as f:
    w = csv.writer(f)
    w.writerow(["SessionName", "SessionId", "Timestamp", "Message"])
    n = 0
    for name, sid, ts, msg in con.execute(q):
        dt = parse(ts)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        if frm != "none" and dt < parse(frm):
            continue
        if to != "none" and dt >= parse(to):
            continue
        if local == "1":
            dt = dt.astimezone()
        w.writerow([name, sid, dt.isoformat(timespec="seconds"), msg.replace("\r", " ").replace("\n", " ")])
        n += 1
print(n)
'@

$fromArg = 'none'; $toArg = 'none'
if ($PSBoundParameters.ContainsKey('From')) { $fromArg = $From.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') }
if ($PSBoundParameters.ContainsKey('To')) {
    $end = if ($To.TimeOfDay -eq [timespan]::Zero) { $To.AddDays(1) } else { $To }
    $toArg = $end.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
}
if ($fromArg -ne 'none' -and $toArg -ne 'none' -and $fromArg -ge $toArg) { throw '-From must be earlier than -To.' }
$tmp = Join-Path $env:TEMP 'export-copilot-messages.py'
Set-Content -Path $tmp -Value $py -Encoding UTF8
try {
    $count = python $tmp $db $OutFile $fromArg $toArg ($(if ($Local) { '1' } else { '0' }))
    if ($LASTEXITCODE -ne 0) { throw 'Export failed.' }
    "Exported $count messages to $OutFile"
}
finally { Remove-Item $tmp -ErrorAction SilentlyContinue }
