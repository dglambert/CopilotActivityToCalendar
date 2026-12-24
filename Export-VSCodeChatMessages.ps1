<#
.SYNOPSIS
  Exports messages you sent to GitHub Copilot Chat in VS Code (session name, timestamp, message) to CSV.
.DESCRIPTION
  Reads VS Code's local chat logs (workspaceStorage\*\chatSessions\*.jsonl, plus empty-window chats).
  Output columns match Export-CopilotMessages.ps1 so the two can be combined.
.PARAMETER OutFile
  Destination CSV path.
.PARAMETER From
  Start of range (local time). A date-only value starts at 00:00.
.PARAMETER To
  End of range (local time). A date-only value includes that whole day.
  If only -From is given, the range runs through now.
.PARAMETER Local
  Write timestamps in local time instead of UTC.
.PARAMETER Insiders
  Read VS Code Insiders instead of stable VS Code.
.EXAMPLE
  .\Export-VSCodeChatMessages.ps1 -From 2026-12-23 -To 2026-12-23 -Local
#>
param(
    [string]$OutFile = (Join-Path $HOME 'vscode-chat-messages.csv'),
    [datetime]$From,
    [datetime]$To,
    [switch]$Local,
    [switch]$Insiders
)

$appName = if ($Insiders) { 'Code - Insiders' } else { 'Code' }
$userDir = Join-Path $env:APPDATA "$appName\User"
if (-not (Test-Path $userDir)) { throw "VS Code user data not found: $userDir" }
if (-not (Get-Command python -ErrorAction SilentlyContinue)) { throw 'Python is required.' }

$py = @'
import sys, os, glob, csv, json
from datetime import datetime, timezone
user_dir, out, frm, to, local = sys.argv[1:6]

def parse(s):
    return datetime.fromisoformat(s.replace("Z", "+00:00"))
frm_dt = None if frm == "none" else parse(frm)
to_dt = None if to == "none" else parse(to)

def apply(state, o):
    k, v, kind = o.get("k"), o.get("v"), o.get("kind")
    cur = state
    for p in k[:-1]:
        cur = cur[p]
    last = k[-1]
    if kind == 1:
        cur[last] = v
    elif kind == 2:
        if not isinstance(cur[last], list):
            cur[last] = []
        if "i" in o and o["i"] is not None:
            del cur[last][o["i"]:]
        cur[last].extend(v)

def load(path):
    state = None
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            try:
                o = json.loads(line)
            except ValueError:
                continue
            if o.get("kind") == 0:
                state = o["v"]
            elif state is not None and o.get("k"):
                try:
                    apply(state, o)
                except (KeyError, IndexError, TypeError):
                    pass
    return state

files = glob.glob(os.path.join(user_dir, "workspaceStorage", "*", "chatSessions", "*.jsonl"))
files += glob.glob(os.path.join(user_dir, "globalStorage", "emptyWindowChatSessions", "*.jsonl"))

rows = []
for f in files:
    # a log is only appended to, so a file last written before -From has no newer messages
    if frm_dt and datetime.fromtimestamp(os.path.getmtime(f), timezone.utc) < frm_dt:
        continue
    state = load(f)
    if not state:
        continue
    sid = state.get("sessionId") or os.path.splitext(os.path.basename(f))[0]
    reqs = state.get("requests") or []
    first = next(((r.get("message") or {}).get("text", "") for r in reqs), "")
    name = state.get("customTitle") or (first.replace("\n", " ")[:60] if first else "VS Code chat " + sid[:8])
    for r in reqs:
        ts = r.get("timestamp")
        if not ts:
            continue
        dt = datetime.fromtimestamp(ts / 1000, timezone.utc)
        if frm_dt and dt < frm_dt:
            continue
        if to_dt and dt >= to_dt:
            continue
        text = (r.get("message") or {}).get("text", "")
        rows.append((dt, name, sid, text))

rows.sort(key=lambda x: x[0])
with open(out, "w", newline="", encoding="utf-8-sig") as fh:
    w = csv.writer(fh)
    w.writerow(["SessionName", "SessionId", "Timestamp", "Message"])
    for dt, name, sid, text in rows:
        if local == "1":
            dt = dt.astimezone()
        w.writerow([name, sid, dt.isoformat(timespec="seconds"), text.replace("\r", " ").replace("\n", " ")])
print(len(rows))
'@

$fromArg = 'none'; $toArg = 'none'
if ($PSBoundParameters.ContainsKey('From')) { $fromArg = $From.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') }
if ($PSBoundParameters.ContainsKey('To')) {
    $end = if ($To.TimeOfDay -eq [timespan]::Zero) { $To.AddDays(1) } else { $To }
    $toArg = $end.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
}
if ($fromArg -ne 'none' -and $toArg -ne 'none' -and $fromArg -ge $toArg) { throw '-From must be earlier than -To.' }

$tmp = Join-Path $env:TEMP 'export-vscode-chat.py'
Set-Content -Path $tmp -Value $py -Encoding UTF8
try {
    $count = python $tmp $userDir $OutFile $fromArg $toArg ($(if ($Local) { '1' } else { '0' }))
    if ($LASTEXITCODE -ne 0) { throw 'Export failed.' }
    "Exported $count messages to $OutFile"
}
finally { Remove-Item $tmp -ErrorAction SilentlyContinue }
