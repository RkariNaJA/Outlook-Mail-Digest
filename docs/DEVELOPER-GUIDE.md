# Outlook Mail Digest — Developer Guide

> Setup, every setting, internals and troubleshooting. For what the project does and a quick start, see the [README](../README.md).

> [!IMPORTANT]
> **COMODO sandbox.** COMODO can sandbox Python started from `Run Mail Digest.bat` or other background launchers. Sandboxed runs start but silently do nothing (no log line, no Telegram).
>
> - The watcher works when started from its Startup shortcut (at login, or by double-clicking it) — see _Instant alerts_.
> - For a manual digest, start Python directly from a terminal:
>
> ```powershell
> cd "path\to\Outlook Mail Digest"
> python mail_digest.py              # send digest to Telegram (mail since last send)
> python mail_digest.py --dry-run    # preview only, nothing sent
> ```
>
> ## Note
>
> When edit any thing you need to restart the watcher so it read the new update
> The watcher reads .env only once, when it starts (cfg = load_config() in mail_watch.py). It never re-reads it while running.
>
> ## Prob about running python
>
> In Claude Code: `! python mail_digest.py` (from the project folder)
> If `python` is not found, use the launcher `py -3`, or the full path `"%LOCALAPPDATA%\Programs\Python\Python313\python.exe"`.
> Once the COMODO folder exclusion is approved, the `.bat` menu works again.

Reads the classic Outlook desktop app, keeps only important emails (based on rules), and sends **sender + subject** to Telegram. A background watcher (`mail_watch.py`) starts at login and alerts you within seconds of an important mail arriving; `mail_digest.py` sends a one-off digest whenever you run it by hand. The watcher also sends a morning list of today's meetings and a reminder before each meeting (see _Meeting calendar alerts_).

## How it works

```text
  🔑 Windows login ─► Startup shortcut "Outlook Mail Watcher" ─► mail_watch.py (background)
                                  │
                                  ▼
                        ┌────────────────────┐
                        │ ⏳ Wait for Outlook │ never starts Outlook itself
                        └─────────┬──────────┘ Outlook closed later → waits, reconnects
                                  │
          ┌───────────────────────┼────────────────────────┐
   📨 new-mail event       🔁 every 5 minutes        ▶ on start / reconnect
   (within seconds)        (safety recheck)          (catch up on missed mail)
          └───────────────────────┼────────────────────────┘
                                  ▼
                        ┌────────────────────┐
 Run Mail Digest.bat ─► │ 1. 📥 Read Outlook │ ◄── Inbox, from last_run − 1 hour
 mail_digest.py         └─────────┬──────────┘     skips mail IDs already in last_run.json
 (manual digest)                  │
                                  │
                         EACH MAIL, rules in config.json
                                  ▼
                        ┌────────────────────┐
                        │ 2. 🚫 Ignore list? │ ── yes ──► dropped
                        └─────────┬──────────┘            ITSM · Communication Center
                                  │ no                    noreply · auto-reply
                                  ▼
                        ┌────────────────────┐
                        │ 3. 🔎 Important?   │ ── no ───► counted, not listed
                        └─────────┬──────────┘
                                  │ yes  VIP / VIP domain · urgent / ด่วน / อนุมัติ · AX · High importance
                                  │      flagged · sent to you · meeting invite
          --dry-run ┌─────────────┴───────────────────┐ real run
                    ▼                                 ▼
          ┌────────────────────┐            ┌────────────────────┐
          │ 👀 Preview only    │            │ 4. 📲 Telegram     │ ◄── token + chat ID from .env
          └────────────────────┘            └─────────┬──────────┘
          nothing sent or saved                       │ watcher: 🔔 one alert per mail
                                                      │   (more than 3 at once → one digest)
                                                      │   nothing important → nothing sent
                                                      │ manual: the list, or "Nothing important ✅"
                                                      ▼
                                            ┌────────────────────┐
                                            │ 5. 📝 Save state   │ ──► last_run.json
                                            └────────────────────┘     mail_digest.log

      ⚠ Error in step 1 or 4 ──► logged to mail_digest.log · last_run NOT updated
                                 watcher retries after 60 s · manual run: run it again
```

In short: **new mail arrives → watcher reads it → drop noise → keep important → alert on Telegram → save where it stopped.** The watcher and the manual digest share `last_run.json`, so the same mail is never sent twice. The watcher stays quiet when nothing is important; a manual digest always sends one message. A failed check changes nothing, so the next one picks up the same mail.

### Calendar path (same watcher, every minute)

```text
  mail_watch.py, once Outlook is connected ─► 🗓 every 1 minute: calendar_alerts.py
                                  │
                                  ▼
                        ┌────────────────────┐
                        │ 1. 📅 Agenda due?  │ ── no ───► skip to step 3
                        └─────────┬──────────┘            weekend · before 08:45 · already sent today
                                  │ yes
                                  ▼
                        ┌────────────────────┐
                        │ 2. 📥 Read today   │ ◄── Calendar, recurring meetings expanded
                        └─────────┬──────────┘     drops cancelled · declined · Communication Center
                                  │
                                  ▼
                   📲 "Meetings Fri 06/11" list, or "No meetings ✅"
                                  │
                                  ▼
                        ┌────────────────────┐
                        │ 3. ⏰ Starts soon? │ ── no ───► nothing sent
                        └─────────┬──────────┘            all-day · already reminded · more than 10 min away
                                  │ yes, within reminder_minutes
                                  ▼
                   📲 "In 10 min · 10:00–11:30 · <subject>"
                                  │
                                  ▼
                        ┌────────────────────┐
                        │ 4. 📝 Save state   │ ──► calendar_state.json (agenda day + reminded meetings)
                        └────────────────────┘     --dry-run: printed only, nothing saved

      ⚠ Calendar error ──► logged to mail_digest.log · retried after 10 min · mail alerts keep running
```

In short: **once a day after 08:45 → today's meetings; every minute → a reminder for any meeting starting within 10 minutes.** `calendar_state.json` stops the agenda and each reminder from being sent twice, even if the watcher restarts. Times, days and minutes come from `"calendar"` in `config.json`.

## Files

| File                      | Purpose                                                                                                               |
| ------------------------- | --------------------------------------------------------------------------------------------------------------------- |
| `mail_digest.py`          | Main script: reads Outlook, filters, sends a digest to Telegram                                                       |
| `mail_watch.py`           | Background watcher: instant Telegram alerts, started at login (uses `mail_digest.py`)                                 |
| `calendar_alerts.py`      | Morning meeting agenda + reminder before each meeting; called by the watcher once a minute                            |
| `config.json`             | Filtering rules (VIP senders / domains, keywords, subject words, ignore list) and `calendar` settings. Safe to share  |
| `.env`                    | Telegram secrets (`TELEGRAM_BOT_TOKEN`, `TELEGRAM_CHAT_ID`) and `VIP_SENDERS`. **Do not share**                       |
| `Run Mail Digest.bat`     | Double-click menu to send or preview manually                                                                         |
| `last_run.json`           | Time of the last check plus IDs of mail already handled, shared by watcher and digest (auto-created). Delete to reset |
| `calendar_state.json`     | Day the agenda was last sent + reminders already sent (auto-created). Delete to resend today's agenda                 |
| `README.md`               | Project overview / landing page                                                                                       |
| `docs/DEVELOPER-GUIDE.md` | This guide                                                                                                            |
| `mail_digest.log`         | One line per run, including errors (auto-created)                                                                     |
| `task_output.log`         | Console output of the old scheduled task — no longer written; safe to delete                                          |

## Requirements

- Windows + **classic** Outlook desktop (not "New Outlook" / web only), logged in and running
- Python 3.13 with `pywin32` and `requests` (`pip install pywin32 requests`)
- A Telegram bot

## Setup

1. **Create the bot:** in Telegram open **@BotFather** → `/newbot` → copy the token.
2. **Get your chat ID:** open **@userinfobot** → Start → copy your `Id`.
   (Not the number at the start of the bot token — that is the bot's own ID.)
3. **Open your bot and press Start** so it is allowed to message you.
4. Copy `.env.example` to `.env` in this folder and fill it in:
   ```
   TELEGRAM_BOT_TOKEN=123456:ABC...
   TELEGRAM_CHAT_ID=987654321
   VIP_SENDERS=boss@example.com,manager@example.com
   VIP_DOMAINS=example.com
   ```
5. Test without sending: `python mail_digest.py --dry-run --hours 24`
6. Send for real: `python mail_digest.py`

## How "important" is decided

An email is included if it matches **any** rule in `config.json` → `rules`:

| Rule                      | Meaning                                                                                                                                           |
| ------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------- |
| `vip_senders`             | From a specific person. Keep addresses in `.env` as `VIP_SENDERS=a@x.com,b@x.com` (added to any in `config.json`) — tagged `VIP`                  |
| `vip_domains`             | From anyone at a domain, kept in `.env` as `VIP_DOMAINS=example.com` (added to any in `config.json`) — tagged `VIP domain`. Matches the exact domain only, not look-alikes     |
| `subject_keywords`        | Subject contains a word like `urgent`, `approve`, `ด่วน`, `อนุมัติ` (matches anywhere, even inside other words)                                   |
| `subject_words`           | Subject contains a **whole word** like `AX` — matches `[AX] PO-123`, `AX2012`, `ปัญหา AX` but not `tax` / `max` / `fax`. Use this for short codes |
| `high_importance_flag`    | Sender marked it High importance                                                                                                                  |
| `flagged_items`           | You flagged it in Outlook                                                                                                                         |
| `direct_to_me`            | You are in **To** (not CC) and there are ≤ `direct_to_me_max_recipients` recipients                                                               |
| `include_meeting_invites` | Meeting requests                                                                                                                                  |

Emails are always **dropped** if they match `ignore`:

| Key                    | Example                                             |
| ---------------------- | --------------------------------------------------- |
| `sender_name_contains` | `"ITSM"` — removes all GLPI/ITSM ticket mails       |
| `sender_contains`      | `noreply`, `newsletter` (matches the email address) |
| `subject_contains`     | `Accepted:`, `Automatic reply`                      |

Other options: `folders` (Inbox subfolders to scan, e.g. `["Inbox", "Projects"]`), `lookback_hours_first_run`.

## What each digest entry shows

```
1. FW: [Hitech - UiPath] ชี้แจงรายละเอียด Man-day เพิ่ม Company
👤 Athiyut Suksuwan · 🕒 12/10 09:52            ← sender · when the mail arrived
📅 Today 10:00–11:00 · 📍 Teams                 ← meeting invites only (always on)
💬 1 ปรับ OB Items ให้รองรับ Company Code ใหม่ …   ← only if show_preview is true
🏷 Meeting invite | Sent to you                 ← why it counted as important
```

- **📅 Meeting time** — start–end of the meeting, _Today_ / _Tomorrow_ in bold, location shortened to `Teams` / `Zoom` / `Online` for meeting links, and `(weekly)` etc. for repeating meetings.
- **💬 Preview** — the first ~`preview_chars` (default 150) characters the sender wrote. Greetings, forward headers (English and Thai), separators, sign-offs and the Teams join block are skipped. **Off by default** (`"show_preview": false`) because it sends part of the mail text to Telegram — see _Privacy note_.

After editing `config.json` or `.env`:

- **Manual digest:** the next run uses the new rules.
- **Watcher:** reads them only when it starts, so restart it (Task Manager → end _pythonw.exe_, then double-click the Startup shortcut).

Check the result with `python mail_digest.py --dry-run --hours 24`.

## Running manually

Double-click **`Run Mail Digest.bat`**:

| Option | Does                                              |
| ------ | ------------------------------------------------- |
| 1      | Send digest to Telegram now (mail since last run) |
| 2      | Preview only, mail since last run                 |
| 3      | Preview last 24 hours                             |
| 4      | Exit                                              |

Or from a terminal:

```bash
python mail_digest.py                       # send (mail since last run)
python mail_digest.py --dry-run             # preview, don't send, don't update last run
python mail_digest.py --dry-run --hours 48  # preview a custom window
python mail_digest.py --get-chat-id         # list chats that messaged the bot
```

Each real send covers everything since the previous send, so digests never repeat or skip mail. Previews never change this.

Outlook can sync a mail late with an _older_ received time, so each run actually scans from **1 hour before** the last run and skips mails already handled (their IDs are kept in `last_run.json` for 2 days).

## Instant alerts (Agent watcher)

`mail_watch.py` stays running in the background and sends each important email to Telegram within seconds (same rules as the digest).

- **Starts at login** from the shortcut _Outlook Mail Watcher_ in the Startup folder:
  `%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\Outlook Mail Watcher.lnk`
  - Open the folder: `Win+R` → `shell:startup`.
  - Turn off: delete the shortcut, or disable it in Task Manager → _Startup apps_. A copy that is already running keeps going until you end it or restart.
  - Start by hand: double-click the shortcut.
- **Backup start** (added 2026-11-04): Task Scheduler task _Outlook Mail Watcher (backup)_ also starts the watcher 1 minute after login. Windows skipped the Startup shortcut after a Windows Update restart on 2026-11-02, so no alerts were sent for 2 days. If the shortcut already started the watcher, the task's copy logs `Watcher already running - this copy exits` and closes. A console window may flash briefly at login. Turn it off: Task Scheduler → disable or delete the task. To recreate it (PowerShell):

  ```powershell
  $dir = "path\to\Outlook Mail Digest"
  $pyw = "$env:LOCALAPPDATA\Programs\Python\Python313\pythonw.exe"
  $action    = New-ScheduledTaskAction -Execute "cmd.exe" -Argument "/c start `"`" `"$pyw`" `"$dir\mail_watch.py`"" -WorkingDirectory $dir
  $trigger   = New-ScheduledTaskTrigger -AtLogOn -User "$env:USERDOMAIN\$env:USERNAME"
  $trigger.Delay = "PT1M"
  $settings  = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit ([TimeSpan]::Zero) -MultipleInstances IgnoreNew
  $principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive
  Register-ScheduledTask -TaskName "Outlook Mail Watcher (backup)" -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Force
  ```

- Listens for Outlook's new-mail event, plus a safety rescan every 5 minutes. It waits for you to open Outlook (never starts it), and reconnects if you close and reopen Outlook.
- On start/reconnect it catches up on mail since the last send. More than 3 matches at once arrive as one digest instead of separate alerts.
- Shares `last_run.json` with the digest, so a mail is never sent twice by both.
- Only one copy runs at a time. To stop it: Task Manager → _pythonw.exe_ → End task. Start it again by double-clicking the Startup shortcut.
- Test without sending: `python mail_watch.py --dry-run` (Ctrl+C to stop; stop the background copy first).

### Meeting calendar alerts (added 2026-11-06)

The watcher also checks your Outlook calendar once a minute (`calendar_alerts.py`). It does nothing extra to set up: it runs whenever the watcher runs.

- **📅 Morning agenda**: one message with today's meetings at **08:45, Mon–Fri**. If the PC is off or asleep at 08:45, it's sent as soon as the watcher is running again that day. On a day with no meetings it says _No meetings ✅_.
- **⏰ Reminder**: one message **10 minutes** before each meeting starts. All-day events don't get reminders.
- Skipped: cancelled meetings, meetings you declined, and anything organized by _Communication Center_ (the "Visit: …" announcements).
- Settings are under `"calendar"` in `config.json`: `enabled`, `agenda_time`, `agenda_days` (`"Mon"`…`"Sun"`), `reminder_minutes` (`0` = no reminders), `ignore_organizer_contains`, `ignore_subject_contains`. Restart the watcher after you change them. A bad value turns calendar alerts off and logs `ERROR: calendar alerts off - fix config.json: …` in `mail_digest.log`; mail alerts keep working.
- `calendar_state.json` remembers the day the agenda was last sent and which reminders went out, so nothing is sent twice.
- Preview by hand (sends nothing): `python calendar_alerts.py` (today) or `python calendar_alerts.py --day 1` (tomorrow). Add `--send` to send it to Telegram.
- The calendar filter writes dates with month names (`06 November 2026`) because this PC's short-date format (`dd-MMM-yy`) makes Outlook misread numeric dates such as `11/06`.

### Task Scheduler tasks on this PC

Both tasks are in **Task Scheduler Library** (the top folder). Only the first one belongs to this project.

| Task                                 | What it runs                                                            | When                 | Project                     |
| ------------------------------------ | ----------------------------------------------------------------------- | -------------------- | --------------------------- |
| **Outlook Mail Watcher (backup)**    | `mail_watch.py` in this folder (via `cmd.exe /c start` → `pythonw.exe`) | 1 minute after login | Outlook Mail Digest (this)  |
| **OMNI Receive - Daily SQLite Load** | `OMNI-Receive-Web\scripts\run_daily_load.cmd`                           | Its own schedule     | OMNI-Receive-Web (separate) |

Don't change or delete the OMNI task when changing this project. It's unrelated to the mail watcher.

## Automatic schedule (removed)

The timed digest task was deleted on 2026-10-21; the watcher above replaces it. (This is separate from the watcher's backup start task.) If you ever want timed digests back, the task below runs **Mon–Sat** at 08:30, 10:30, 12:30, 14:30, 16:30. It passes `--scheduled`, which does nothing while `"auto_run"` in `config.json` is `false`.

To recreate the task (PowerShell):

```powershell
$dir = "path\to\Outlook Mail Digest"
$py  = "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe"
$action  = New-ScheduledTaskAction -Execute "cmd.exe" -Argument "/c `"`"$py`" `"$dir\mail_digest.py`" --scheduled >> `"$dir\task_output.log`" 2>&1`"" -WorkingDirectory $dir
$trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday,Saturday -At "08:30"
$trigger.Repetition = (New-ScheduledTaskTrigger -Once -At "08:30" -RepetitionInterval (New-TimeSpan -Hours 2) -RepetitionDuration (New-TimeSpan -Hours 9)).Repetition
$settings  = New-ScheduledTaskSettingsSet -StartWhenAvailable -WakeToRun -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 10)
$principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive
Register-ScheduledTask -TaskName "Outlook Mail Digest" -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Force
```

## Troubleshooting

Check `mail_digest.log` first.

| Problem                                               | Cause / fix                                                                                                                                                                                                                                                                    |
| ----------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `403 ... the bot can't send messages to the bot`      | `TELEGRAM_CHAT_ID` is the bot's ID. Use your own ID from @userinfobot                                                                                                                                                                                                          |
| `403 ... bot was blocked` / chat not found            | Open the bot in Telegram and press Start                                                                                                                                                                                                                                       |
| `409 Conflict` on `--get-chat-id`                     | Bot has a webhook or another program (e.g. n8n) polling it. Sending still works; get the ID from @userinfobot                                                                                                                                                                  |
| `TELEGRAM_BOT_TOKEN is empty in .env`                 | `.env` missing or not filled in                                                                                                                                                                                                                                                |
| Task result `0xC0000044`                              | Company policy blocks Task Scheduler from starting Python directly — the task must launch through `cmd.exe /c` (as above)                                                                                                                                                      |
| `.bat` menu does nothing after typing a choice        | File saved with Unix (LF) line endings — must be Windows CRLF                                                                                                                                                                                                                  |
| Outlook "Allow / Deny" prompt after waking from sleep | Outlook only trusts scripts while the antivirus reports _on and up to date_. The script waits up to 5 min for that before reading mail; if it still logs `WARN: antivirus not reported up to date`, ask IT to set Outlook → Trust Center → Programmatic Access to _Never warn_ |
| No alerts for a long time                             | Check the end of `mail_digest.log`. If there's no `Watcher started` after the last restart, the watcher isn't running. Double-click the Startup shortcut; it catches up on missed mail                                                                                         |
| `0 important of 0`                                    | No new mail since the last send — normal                                                                                                                                                                                                                                       |
| `can't open file '...\mail_digest.log\': [Errno 22]`  | Tab-completion picked the log file — run `python mail_digest.py` (type `mail_digest.p` before pressing Tab)                                                                                                                                                                    |
| A VIP's mail is not flagged `VIP`                     | `VIP_SENDERS` in `.env` must be the exact email address, not the display name — hover the sender in Outlook to check                                                                                                                                                           |
| Mail from a VIP domain is not alerted                 | Ignore rules run first, so `noreply@…` and auto-replies are still dropped. Restart the watcher after editing `vip_domains` — it reads `config.json` only at start                                                                                                              |
| Too many / too few emails                             | Tune `rules` and `ignore` in `config.json`, preview with option 3                                                                                                                                                                                                              |

## Privacy note

By default only sender name, subject, time, meeting time/location and the matched rule are sent to Telegram — never the email body. Calendar alerts send each meeting's subject, time, location and organizer name. Setting `"show_preview": true` also sends the first ~150 characters of each important mail; Telegram bot chats are not end-to-end encrypted, so check this is allowed for company mail before turning it on. The bot token in `.env` gives full control of the bot; if it leaks, send `/revoke` to @BotFather and update `.env`.
