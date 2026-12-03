# WorkHub

WorkHub: per-item follow-up timers that pop an always-on-top reminder window (Open / Snooze 4 hrs / Done per item) when they run out.

| Piece | Where | When |
|---|---|---|
| `followups.py` (installed copy) | `%LOCALAPPDATA%\BSCFollowups\bin\` | — |
| State, config, list page, log | `%LOCALAPPDATA%\BSCFollowups\` (private, never in git) | — |
| Timer check → pop-ups | Windows task **WorkHub** | every 15 min + at logon |
| WorkHub app (page + Open/Done/Snooze) | `workhub_server.py` → http://127.0.0.1:8765 | started by the 15-min check if not running |
| Gmail / Slack / escalations collector | Claude scheduled task `bsc-followup-collector` | :05 past, 10:00–18:00, Mon–Sat |

Install or update after editing `followups.py`: run `install.ps1` (no admin needed).

Timers (edit `%LOCALAPPDATA%\BSCFollowups\config.json`): sent email 48 h, email to you 24 h,
Slack 4 work hours, refund/CN approvals 24 h (grouped), escalations >3 days (daily, grouped).
Pop-ups only 10:00–19:00 Mon–Sat; ignored pop-ups return every 4 h.

Email reminders only pop after the collector has opened that thread near the deadline and seen no reply
(Gmail search shows the latest *matching* message, not the thread's latest).

Manual reminder: `python followups.py add --title "Chase X" --due "2026-12-05 15:00"`
List: `python followups.py list` · full page: `%LOCALAPPDATA%\BSCFollowups\workhub.html`

