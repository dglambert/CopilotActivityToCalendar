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

Generated CSVs go to `output\` (git-ignored, since they contain chat text).

## Quick start

```powershell
cd C:\Users\dgleason\source\repos\CopilotActivityToCalendar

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
| `-OutDir` | `.\output` | Where CSVs are written |
| `-Sources` | `CLI,VSCode` | Chat histories to include |
| `-Preview` | off | Run everything except creating appointments (`-WhatIf` on the import) |
| `-SkipImport` | off | Stop after writing the CSVs |
| `-ShowAs` | `Busy` | `Free`, `Tentative`, `Busy`, or `OutOfOffice` |
| `-Category` | none | Outlook category to tag events with |

### Individual scripts

- `Export-*`: `-OutFile`, `-From`, `-To`, `-Local` (local-time timestamps instead of UTC). `Export-VSCodeChatMessages.ps1` also has `-Insiders`.
- `Get-CopilotCalendarEvents.ps1`: `-From`, `-To`, `-OutFile`, `-SlotMinutes` (default 15), `-Sources`.
- `Import-CopilotEventsToOutlook.ps1`: `-CsvPath` (required), `-ShowAs`, `-Category`, `-WhatIf`.

## Event titles

`<session name> - Copilot CLI Chat` or `<session name> - VS Code Chat`. Session names are the auto-generated session summaries (CLI) or chat titles (VS Code).

## Notes and limitations

- **Idempotency:** the import skips an event if one with the same subject, start, and end already exists. If a session gains more messages after an import, its event grows and a second, overlapping event is created. Run for past days, or once at day's end.
- **Edited events:** changing an imported event in Outlook means the next run recreates the original.
- **Reminders:** created with reminders off, so past-dated entries don't trigger popups.
- **Scope:** only chats stored on this machine and user profile. Other machines, other Windows profiles, and Teams/M365 Copilot chats are not included.
- **Time zones:** event times use local time. The export scripts default to UTC unless `-Local` is passed (the pipeline passes it for you).
- **Message text:** line breaks are replaced with spaces in the CSVs.
- **VS Code format:** the chat log format is internal to VS Code and may change.
