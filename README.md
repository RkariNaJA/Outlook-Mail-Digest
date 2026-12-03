# Outlook Mail Digest

**Turns a busy Outlook inbox and calendar into short Telegram alerts: only the mail that matters, plus your meetings for the day.**

<p>
  <img src="https://img.shields.io/badge/Python-3.13-3776AB?logo=python&logoColor=white" alt="Python 3.13">
  <img src="https://img.shields.io/badge/pywin32-Outlook%20COM-0078D4" alt="pywin32 Outlook COM">
  <img src="https://img.shields.io/badge/Telegram-Bot%20API-26A5E4?logo=telegram&logoColor=white" alt="Telegram Bot API">
  <img src="https://img.shields.io/badge/requests-HTTP-2CA5E0" alt="requests">
  <img src="https://img.shields.io/badge/Windows-classic%20Outlook-0078D4" alt="Windows classic Outlook">
</p>

A personal tool for one office PC. A background watcher reads the classic Outlook desktop app, drops the noise, and pings your phone through your own Telegram bot. Mail and calendar are read locally through Outlook; only the short alert text goes to Telegram. Mail bodies are never sent unless you turn previews on.

```text
Outlook inbox + calendar → rules in config.json → 🔔 Telegram alert / 📅 morning agenda / ⏰ meeting reminder
```

## The problem it solves

Without it, you keep Outlook open and check it all day. Approvals, `ด่วน` requests and mail sent straight to you get buried under ticket notifications, newsletters and auto-replies. It's also easy to miss a meeting when you're away from your desk.

Things it handles that are easy to get wrong by hand or with a simple script:

- **Late-synced mail isn't missed or sent twice.** Outlook sometimes delivers a mail with an older received time. Each scan goes back an hour and remembers the IDs of mail it already handled.
- **Short codes match as whole words.** A rule for `AX` catches `[AX] PO-123` and `AX2012` but not `tax` or `max`. Thai and English keywords both work.
- **No surprise Outlook pop-ups.** After the PC wakes from sleep, Outlook shows an _Allow / Deny_ prompt to scripts until the antivirus reports in. The watcher waits for the antivirus instead of triggering that prompt.

## What you get

| Alert | When | Example |
| --- | --- | --- |
| 🔔 Important mail | Seconds after it arrives | **Approval request: PO budget** · 👤 Sender Name · 🕒 06/11 09:52 · 🏷 Keyword: approval \| Sent to you |
| 📅 Meeting agenda | 08:45, Mon–Fri | **Meetings Fri 06/11** · 1 meeting · **10:00–11:30** Project sync · 📍 Teams · 👤 Organizer |
| ⏰ Meeting reminder | 10 min before each meeting | **In 10 min** · 10:00–11:30 · **Project sync** · 📍 Teams |
| 📬 Digest | When you run it by hand, or when more than 3 mails arrive at once | A numbered list of important mail since the last check |

A mail counts as important if it matches **any** rule: VIP sender or domain (set in `.env`), subject keyword or whole word, High importance, flagged, sent to you directly, or a meeting invite. Ignore rules drop ticket systems, `noreply` senders and auto-replies first. Cancelled and declined meetings are left out of the agenda.

## Running it

```powershell
pip install pywin32 requests
python mail_digest.py --dry-run --hours 24   # preview the last 24 h of mail, nothing sent
python calendar_alerts.py                    # preview today's meetings, nothing sent
pythonw mail_watch.py                        # start the background watcher
```

First create a Telegram bot with @BotFather and copy `.env.example` to `.env` and fill in `TELEGRAM_BOT_TOKEN` and `TELEGRAM_CHAT_ID`. [The guide](docs/DEVELOPER-GUIDE.md#setup) has the steps. On the PC it runs on, the watcher starts at login from a Startup shortcut.

> ⚠️ **Windows only, and needs the classic Outlook desktop app**, open and signed in. "New Outlook" and Outlook on the web don't work. The watcher waits for you to open Outlook and never starts it itself.
>
> ⚠️ The watcher reads `config.json` only when it starts. **Restart it after changing settings.**
>
> ⚠️ Previews of the mail text (`show_preview`) are **off by default**, because Telegram bot chats are not end-to-end encrypted. Check your company's rules before turning them on.

## Under the hood

| File | What it does |
| --- | --- |
| [`mail_watch.py`](mail_watch.py) | The background watcher: listens for Outlook's new-mail event, rescans every 5 min, checks the calendar every minute, reconnects if Outlook is closed and reopened, and allows only one copy to run |
| [`mail_digest.py`](mail_digest.py) | Reads the inbox over COM, applies the rules, formats alerts and sends them to Telegram; also the manual digest command |
| [`calendar_alerts.py`](calendar_alerts.py) | Expands recurring meetings, builds the morning agenda and the reminders, and remembers what it already sent |
| [`config.json`](config.json) | All rules: keywords, whole words, ignore lists, and calendar time, days and reminder minutes |
| [`Run Mail Digest.bat`](Run%20Mail%20Digest.bat) | A double-click menu to send or preview a digest |

## Documentation

[`docs/DEVELOPER-GUIDE.md`](docs/DEVELOPER-GUIDE.md) covers Telegram setup, every rule and setting, how the watcher starts at login (Startup shortcut plus a backup Task Scheduler task), the state files, troubleshooting, and the privacy note.

<sub>Kept on the PC only and never shared: `.env` (Telegram token, chat ID, VIP addresses and domains), `last_run.json` and `calendar_state.json` (what was already sent), and `mail_digest.log`. All are created on first run except `.env`, which you write yourself.</sub>
