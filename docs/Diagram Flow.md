# Diagram Flow

How Outlook Mail Digest moves important mail and meetings from Outlook to Telegram.

## 1. Overview

What runs where: the background watcher, what starts it, and what it talks to.

```text
┌────────────────────────────┐        ┌────────────────────────────────┐        ┌──────────────────────┐
│ Windows login              │───────▶│ mail_watch.py                  │───────▶│ Telegram Bot API     │
│                            │ starts │ pythonw · runs in background   │ HTTPS  │ api.telegram.org     │
│ Startup folder shortcut    │        │                                │◀───────│ sendMessage          │
│  Outlook Mail Watcher.lnk  │        │ Waits for Outlook to open,     │  JSON  │ HTML text            │
│                            │        │ reconnects if it is closed     │        │                      │
│ Task Scheduler (backup)    │        │ Mail: Outlook new-mail event   │        │                      │
│  Outlook Mail Watcher      │        │       + rescan every 5 min     │        │ Your chat            │
│  (backup), 1 min later     │        │ Calendar: check every 1 min    │        │ (TELEGRAM_CHAT_ID)   │
│                            │        │                                │        └──────────────────────┘
│ Second copy exits (mutex)  │        │ Uses: mail_digest.py           │
└────────────────────────────┘        │       calendar_alerts.py       │
                                      └───────────────┬────────────────┘
                                                      │
                      ┌───────────────────────────────┴───────────────────────────────┐
                      │ COM (pywin32)                                                 │ read / write
                      ▼                                                               ▼
    ┌────────────────────────────────────┐                         ┌──────────────────────────────────────┐
    │ Outlook desktop app (classic)      │                         │ Files next to the scripts            │
    │ must be open · never started by it │                         │ config.json      rules, calendar     │
    │                                    │                         │ .env             token, chat, VIPs   │
    │ Inbox       new mail, rules        │                         │ last_run.json    mail already sent   │
    │ Calendar    agenda, reminders      │                         │ calendar_state.json  sent alerts     │
    └────────────────────────────────────┘                         │ mail_digest.log  log                 │
                                                                   └──────────────────────────────────────┘
```

## 2. Watcher startup and main loop

How `mail_watch.py` starts at login, keeps one copy, and loops once a second.

```text
      ┌────────────────────────────────────────────────────────────────────┐
      │ Windows login                                                      │
      │ 1. Startup folder: Outlook Mail Watcher.lnk                        │
      │    → pythonw mail_watch.py                                         │
      │ 2. Task Scheduler: Outlook Mail Watcher (backup), 1 min after      │
      │    login → cmd /c start pythonw mail_watch.py                      │
      └─────────────────────────────────┬──────────────────────────────────┘
                                        │ python process starts
                                        ▼
      ┌────────────────────────────────────────────────────────────────────┐
      │ main()  mail_watch.py                                              │
      │ 1. Mutex OutlookMailDigestWatcher exists? → log, exit              │
      │ 2. load_config(): config.json + .env (token, chat, VIP senders)    │
      │ 3. Token or chat ID empty? → exit                                  │
      │ 4. calendar_settings(): bad value? → calendar off, mail still on   │
      │ 5. load_state() last_run.json · load_cal_state()                   │
      └─────────────────────────────────┬──────────────────────────────────┘
                                        │ watch()
                                        ▼
      ┌────────────────────────────────────────────────────────────────────┐
      │ watch() loop · one pass every 1 s                                  │
      │ 1. Not connected? wait until OUTLOOK.EXE runs (check every 30 s)   │
      │    → DispatchWithEvents, scan at once to catch up                  │
      │ 2. PumpWaitingMessages: OnNewMailEx / OnQuit events                │
      │ 3. Outlook closed? → wait 60 s, back to step 1                     │
      │ 4. New-mail event, or 5 min since last scan? → scan()              │
      │ 5. Calendar on and 1 min since last check? → calendar_tick()       │
      │    calendar error → log, next check in 10 min                      │
      │ 6. Any other error → log, wait 60 s, back to step 1                │
      └─────────────────────────────────┬──────────────────────────────────┘
                                        │
                    ┌───────────────────┴───────────────────┐
                    │ step 4                                │ step 5
                    ▼                                       ▼
      ┌────────────────────────────┐          ┌────────────────────────────┐
      │ scan()                     │          │ calendar_tick()            │
      │ see 3. Mail scan           │          │ see 4. Calendar alerts     │
      └────────────────────────────┘          └────────────────────────────┘
```

## 3. Mail scan

What happens on each new-mail event or 5-minute rescan.

```text
         ┌──────────────────────────────────────────────────────────────┐
         │ scan()  mail_watch.py                                        │
         │ scan_window(): from last_run - 1 h                           │
         │ (Outlook can sync a mail late with an older time)            │
         │ no last_run yet → last 24 h                                  │
         └──────────────────────────────┬───────────────────────────────┘
                                        │ collect()
                                        ▼
         ┌──────────────────────────────────────────────────────────────┐
         │ collect()  mail_digest.py                                    │
         │ 1. wait_for_av(): antivirus up to date? (wait max 5 min)     │
         │    avoids Outlook's Allow/Deny pop-up after sleep            │
         │ 2. Inbox over COM, newest first, stop at scan start          │
         │ 3. Skip EntryIDs already in seen                             │
         │ 4. Ignore first: ITSM, Communication Center, noreply,        │
         │    auto-replies, Accepted: / Declined: / Tentative:          │
         │ 5. Important if ANY rule matches:                            │
         │    VIP sender or VIP domain (both in .env)                   │
         │    subject keyword (urgent, approval, deadline, ...)         │
         │    whole word AX, P.A.S. · High importance · Flagged         │
         │    Sent to you (To: 3 people or fewer) · Meeting invite      │
         └──────────────────────────────┬───────────────────────────────┘
                                        │
                    ┌───────────────────┴─────────────────────┐
                    │ more than 3 matches                     │ 3 or fewer
                    ▼                                         ▼
     ┌──────────────────────────────┐         ┌────────────────────────────────┐
     │ build_messages()             │         │ mail_block() per mail          │
     │ one numbered digest          │         │ one alert each, oldest first   │
     │ split at 4000 characters     │         │ subject · sender · time · rule │
     └──────────────┬───────────────┘         └───────────────┬────────────────┘
                    └───────────────────┬─────────────────────┘
                                        ▼
                          ┌────────────────────────────┐        ┌──────────────────────┐
                          │ send_telegram()            │───────▶│ Telegram Bot API     │
                          │ see 5. Sending             │ HTTPS  │ api.telegram.org     │
                          │                            │◀───────│                      │
                          │                            │  JSON  │                      │
                          │                            │        │                      │
                          │                            │        │ Your chat            │
                          └─────────────┬──────────────┘        │ (TELEGRAM_CHAT_ID)   │
                                        │                       └──────────────────────┘
                                        ▼
                   ┌──────────────────────────────────────────┐
                   │ save_state() → last_run.json             │
                   │ last_run = now                           │
                   │ seen = scanned EntryIDs, kept 2 days     │
                   └──────────────────────────────────────────┘
```

## 4. Calendar alerts

The once-a-minute check for the morning agenda and the 10-minute meeting reminders.

```text
         ┌──────────────────────────────────────────────────────────────┐
         │ calendar_tick()  calendar_alerts.py · every 1 min            │
         │ 1. Agenda due? Mon-Fri, 08:45 or later, not sent today       │
         │    (PC off at 08:45 → sent once the watcher runs)            │
         │ 2. Reminders on? reminder_minutes = 10                       │
         │ 3. Neither → return without opening Outlook                  │
         └──────────────────────────────┬───────────────────────────────┘
                                        │ COM (after wait_for_av)
                                        ▼
         ┌──────────────────────────────────────────────────────────────┐
         │ meetings_between()  Outlook Calendar folder                  │
         │ IncludeRecurrences · Restrict by date (month names)          │
         │ max 300 items                                                │
         │ skip: cancelled, declined, organizer Communication Center    │
         └──────────────────────────────┬───────────────────────────────┘
                                        │
                    ┌───────────────────┴─────────────────────┐
                    │ agenda due: today                       │ starts within 10 min
                    ▼                                         ▼
     ┌──────────────────────────────┐         ┌────────────────────────────────┐
     │ agenda_message()             │         │ reminder_message()             │
     │ Meetings Fri 06/11           │         │ In 10 min · 10:00-11:30        │
     │ time · subject · place       │         │ skip all-day meetings and      │
     │ none → No meetings           │         │ ones already reminded          │
     └──────────────┬───────────────┘         └───────────────┬────────────────┘
                    └───────────────────┬─────────────────────┘
                                        ▼
                          ┌────────────────────────────┐        ┌──────────────────────┐
                          │ send_telegram()            │───────▶│ Telegram Bot API     │
                          │ see 5. Sending             │ HTTPS  │ api.telegram.org     │
                          │                            │◀───────│                      │
                          │                            │  JSON  │                      │
                          │                            │        │                      │
                          │                            │        │ Your chat            │
                          └─────────────┬──────────────┘        │ (TELEGRAM_CHAT_ID)   │
                                        │                       └──────────────────────┘
                                        ▼
                   ┌──────────────────────────────────────────┐
                   │ save_cal_state() → calendar_state.json   │
                   │ agenda_sent = today's date               │
                   │ reminded = meeting keys, kept 2 days     │
                   └──────────────────────────────────────────┘
```

## 5. Sending to Telegram

Retries inside `send_telegram()` and what each caller does when sending fails.

```text
┌────────────────────────────────────────────────────┐        ┌──────────────────────┐
│ send_telegram()  mail_digest.py                    │───────▶│ Telegram Bot API     │
│ 1. POST /bot<token>/sendMessage, timeout 30 s      │ HTTPS  │ api.telegram.org     │
│ 2. 200 OK → done                                   │◀───────│                      │
│ 3. 429, 5xx or network error → wait 15 s,          │  JSON  │                      │
│    then 45 s · at most 3 tries                     │        │                      │
│ 4. Other error (400, 401, ...) → TelegramError     │        │ Your chat            │
│ 5. Bot token is masked in error text               │        │ (TELEGRAM_CHAT_ID)   │
└─────────────────────────┬──────────────────────────┘        └──────────────────────┘
                          │ TelegramError
                          ▼
┌────────────────────────────────────────────────────┐
│ Who handles the error                              │
│ Watcher mail scan():                               │
│   first message never reached Telegram             │
│   (no internet / DNS)? → raise: mail stays         │
│   unseen, watcher retries after 60 s               │
│   otherwise (may have arrived) → log WARN,         │
│   skip it: no resend, no flood of copies           │
│ Watcher calendar_tick():                           │
│   → log ERROR, next calendar check in 10 min       │
│ Manual mail_digest.py:                             │
│   → log ERROR, exit 1, last_run.json not saved     │
└────────────────────────────────────────────────────┘
```

## 6. Manual commands

Running the digest or the calendar preview by hand.

```text
┌──────────────────────────┐        ┌──────────────────────────────────────────┐
│ Run Mail Digest.bat      │───────▶│ mail_digest.py                           │
│ double-click menu        │  runs  │ 1 → no flags: send and save state        │
│                          │        │ 2 → --dry-run: print only                │
│ 1. Send now              │        │ 3 → --dry-run --hours 24                 │
│ 2. Preview, since last   │        │                                          │
│ 3. Preview last 24 h     │        │ --get-chat-id: print Telegram chat ID    │
│ 4. Exit                  │        │ --scheduled: skipped, auto_run false     │
└──────────────────────────┘        └────────────────────┬─────────────────────┘
                                                         │ main()
Separate, also by hand:                                  ▼
┌──────────────────────────┐        ┌──────────────────────────────────────────┐
│ calendar_alerts.py       │        │ main()                                   │
│ by hand, prints agenda   │        │ 1. load_config() · scan_window()         │
│                          │        │ 2. collect(): same rules as watcher      │
│ (no flag)  today         │        │ 3. build_messages(): one digest          │
│ --day 1    tomorrow      │        │ 4. send_telegram() each part             │
│ --send     to Telegram   │        │ 5. save_state() → last_run.json          │
└──────────────────────────┘        │    shared with the watcher, so a         │
                                    │    mail is never sent twice              │
                                    └──────────────────────────────────────────┘
```
