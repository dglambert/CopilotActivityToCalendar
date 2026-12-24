# CopilotActivityToCalendar

Turns your GitHub Copilot chat history (Copilot CLI and VS Code Copilot Chat) into Outlook calendar appointments, so the calendar doubles as a work log.

## How it works

1. Each message you sent marks the **15-minute slot** it was sent in (aligned to :00/:15/:30/:45, local time).
2. Per chat session, **back-to-back occupied slots** become one event. A single empty slot ends the event.
3. Events are created in your default Outlook calendar as **Busy**, with **no reminder**.

Sessions that overlap in time stay as separate events.

## Requirements

- Windows with **Python** on `PATH` (only its built-in `sqlite3`/`json` modules are used)
- **Classic desktop Outlook**, running (the import uses COM; the new Outlook app is not supported)
- Copilot CLI and/or VS Code with Copilot Chat history on the same machine

## Scripts

| Script | Purpose |
| --- | --- |
| `Sync-CopilotLogToOutlook.ps1` | Runs the whole pipeline (export, build events, import) |
| `Export-CopilotMessages.ps1` | Exports Copilot CLI messages from `~\.copilot\session-store.db` |
| `Export-VSCodeChatMessages.ps1` | Exports VS Code chat messages from `%APPDATA%\Code\User\workspaceStorage\*\chatSessions` |
| `Get-CopilotCalendarEvents.ps1` | Groups messages into 15-minute-slot events and writes an events CSV |
| `Import-CopilotEventsToOutlook.ps1` | Creates Outlook appointments from an events CSV |
| `Register-CopilotLogTask.ps1` | Registers (or removes) a daily Windows scheduled task that runs the sync for the last few completed days |

Generated CSVs go to `output\` (git-ignored, since they contain chat text).

## Quick start

```powershell
cd <path-to>\CopilotActivityToCalendar

.\Sync-CopilotLogToOutlook.ps1 -Preview                    # today, dry run (nothing created)
.\Sync-CopilotLogToOutlook.ps1                             # today, create events
.\Sync-CopilotLogToOutlook.ps1 -From 2026-12-15 -To 2026-12-16
.\Sync-CopilotLogToOutlook.ps1 -Sources VSCode -SkipImport # VS Code only, CSVs only
```

Always run with `-Preview` first and review the proposed events.

## Parameters

### Sync-CopilotLogToOutlook.ps1

| Parameter | Default | Description |
| --- | --- | --- |
| `-From`, `-To` | today | Local date range. A date-only `-To` includes that whole day |
| `-LookbackDays` | none | Catch-up: last N completed days (excludes today). Can't be combined with `-From`/`-To` |
| `-OutDir` | `.\output` | Where CSVs are written |
| `-Sources` | `CLI,VSCode` | Chat histories to include |
| `-Preview` | off | Run everything except creating appointments (`-WhatIf` on the import) |
| `-SkipImport` | off | Stop after writing the CSVs |
| `-ShowAs` | `Busy` | `Free`, `Tentative`, `Busy`, or `OutOfOffice` |
| `-Category` | none | Outlook category to tag events with |
| `-LogDir` | `.\logs` | Run logs (transcript, one `sync-yyyy-MM-dd.log` per day, appended). Errors are logged and the script exits non-zero |
| `-LogRetentionDays` | `30` | Older logs are deleted |
| `-NoLog` | off | Don't write a log file |
| `-Notify` | off | Popup when the run ends: a summary on success, the error on failure. Stays open until dismissed (the scheduled task uses it) |

Logs may contain chat session names, so `logs/` is gitignored.

### Individual scripts

- `Export-*`: `-OutFile`, `-From`, `-To`, `-Local` (local-time timestamps instead of UTC). `Export-VSCodeChatMessages.ps1` also has `-Insiders`.
- `Get-CopilotCalendarEvents.ps1`: `-From`, `-To`, `-OutFile`, `-SlotMinutes` (default 15), `-Sources`.
- `Import-CopilotEventsToOutlook.ps1`: `-CsvPath` (required), `-ShowAs`, `-Category`, `-OutlookWaitSeconds` (default 120), `-WhatIf`. If Outlook isn't running it is started and waited for; if it never becomes ready the script fails with a logged error (the next scheduled run catches up via `-LookbackDays`).

## Event titles

`<session name> - Copilot CLI Chat` or `<session name> - VS Code Chat`. Session names are the auto-generated session summaries (CLI) or chat titles (VS Code).

## Automating with Task Scheduler

```powershell
.\Register-CopilotLogTask.ps1                  # daily at 8:00 AM, last 3 completed days
.\Register-CopilotLogTask.ps1 -Time 7:30am     # different time
.\Register-CopilotLogTask.ps1 -WhatIf          # preview without registering
.\Register-CopilotLogTask.ps1 -Unregister      # remove the task
```

- Runs **every day of the week**, as the current user, **only while logged on** and not elevated. Outlook COM needs your interactive session, so "run whether user is logged on or not" will not work.
- Syncs the last **3 completed days** (`-LookbackDays 3`, adjustable at registration), never today. Completed days don't grow, and already-imported events are skipped, so re-runs are safe and days missed while the machine was off get caught up.
- Uses "run as soon as possible after a missed start", so a sleeping or powered-off machine catches up. Only the previous day is covered, so a multi-day gap leaves earlier days unsynced; run those manually with `-From`/`-To`.
- Outlook must be running (or startable) when the task fires.

## Notes and limitations

- **Idempotency:** the import skips an event if one with the same subject, start, and end already exists. If a session gains more messages after an import, its event grows and a second, overlapping event is created. Run for past days, or once at day's end.
- **Edited events:** changing an imported event in Outlook means the next run recreates the original.
- **Reminders:** created with reminders off, so past-dated entries don't trigger popups.
- **Scope:** only chats stored on this machine and user profile. Other machines, other Windows profiles, and Teams/M365 Copilot chats are not included.
- **Time zones:** event times use local time. The export scripts default to UTC unless `-Local` is passed (the pipeline passes it for you).
- **Message text:** line breaks are replaced with spaces in the CSVs.
- **VS Code format:** the chat log format is internal to VS Code and may change.
