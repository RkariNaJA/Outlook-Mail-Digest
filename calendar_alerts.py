"""Outlook calendar -> Telegram: a morning agenda and a reminder before each meeting.

Runs inside mail_watch.py (checked once a minute). Settings: "calendar" in config.json.

Usage:
    python calendar_alerts.py              # print today's agenda (doesn't send)
    python calendar_alerts.py --day 1      # print tomorrow's agenda
    python calendar_alerts.py --send       # send today's agenda to Telegram now
"""
import argparse
import html
import json
import math
import sys
from datetime import datetime, timedelta

import win32com.client

from mail_digest import (BASE_DIR, load_config, local_naive, log, require_telegram,
                         send_telegram, short_location, wait_for_av)

CAL_STATE_PATH = BASE_DIR / "calendar_state.json"
OL_FOLDER_CALENDAR = 9
OL_RESPONSE_DECLINED = 4
OL_MEETING_CANCELED = (5, 7)  # olMeetingCanceled, olMeetingReceivedAndCanceled
MAX_ITEMS = 300               # safety cap: recurring items expand without end if a filter fails
REMINDED_KEEP = timedelta(days=2)
DAY_NAMES = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]


def calendar_settings(cfg):
    """Validated "calendar" settings, or None when turned off. Raises ValueError if invalid."""
    c = cfg.get("calendar", {})
    if not c.get("enabled"):
        return None
    try:
        agenda_time = datetime.strptime(c.get("agenda_time", "08:45"), "%H:%M").time()
    except ValueError:
        raise ValueError(f'agenda_time "{c.get("agenda_time")}" must look like "08:45"')
    days = c.get("agenda_days", DAY_NAMES[:5])
    bad = [d for d in days if d not in DAY_NAMES]
    if bad:
        raise ValueError(f"agenda_days has {bad}; use {DAY_NAMES}")
    minutes = c.get("reminder_minutes", 10)
    if not isinstance(minutes, int) or minutes < 0:
        raise ValueError("reminder_minutes must be a whole number (0 = no reminders)")
    return {
        "agenda_time": agenda_time,
        "agenda_days": days,
        "reminder": timedelta(minutes=minutes),
        "ignore_organizer": [s.lower() for s in c.get("ignore_organizer_contains", [])],
        "ignore_subject": [s.lower() for s in c.get("ignore_subject_contains", [])],
    }


def load_cal_state():
    if CAL_STATE_PATH.exists():
        return json.loads(CAL_STATE_PATH.read_text(encoding="utf-8"))
    return {"agenda_sent": "", "reminded": {}}


def save_cal_state(state, now):
    cutoff = (now - REMINDED_KEEP).isoformat()
    state["reminded"] = {k: v for k, v in state.get("reminded", {}).items() if v >= cutoff}
    CAL_STATE_PATH.write_text(json.dumps(state), encoding="utf-8")


def outlook_date(dt):
    # Month name, not numbers: Outlook reads the filter with the Windows date format,
    # so "11/06/2026" can turn into 11 June.
    return f"{dt:%d %B %Y %H:%M}"


def meetings_between(ns, start, end, s):
    """Calendar entries overlapping start..end (recurring ones expanded), sorted by start."""
    items = ns.GetDefaultFolder(OL_FOLDER_CALENDAR).Items
    items.IncludeRecurrences = True
    items.Sort("[Start]")
    found = []
    restricted = items.Restrict(f"[Start] < '{outlook_date(end)}' AND [End] > '{outlook_date(start)}'")
    for n, appt in enumerate(restricted):
        if n >= MAX_ITEMS:
            log("WARN: calendar filter returned too many items - list cut short")
            break
        try:
            begin, finish = local_naive(appt.Start), local_naive(appt.End)
            if begin >= end or finish <= start:  # double-check the Outlook filter
                continue
            subject = appt.Subject or "(no subject)"
            organizer = appt.Organizer or ""
            if (appt.MeetingStatus in OL_MEETING_CANCELED or appt.ResponseStatus == OL_RESPONSE_DECLINED
                    or subject.lower().startswith(("canceled:", "cancelled:"))):
                continue
            if (any(x in organizer.lower() for x in s["ignore_organizer"])
                    or any(x in subject.lower() for x in s["ignore_subject"])):
                continue
            found.append({"key": f"{appt.EntryID}|{begin.isoformat()}", "subject": subject,
                          "start": begin, "end": finish, "all_day": bool(appt.AllDayEvent),
                          "location": short_location(appt.Location), "organizer": organizer})
        except Exception:
            continue
    found.sort(key=lambda m: (not m["all_day"], m["start"]))
    return found


def details_line(m):
    parts = []
    if m["location"]:
        parts.append(f"📍 {html.escape(m['location'])}")
    if m["organizer"]:
        parts.append(f"👤 {html.escape(m['organizer'])}")
    return " · ".join(parts)


def time_range(m):
    if m["all_day"]:
        return "All day"
    until = f"{m['end']:%H:%M}" if m["end"].date() == m["start"].date() else f"{m['end']:%d/%m %H:%M}"
    return f"{m['start']:%H:%M}–{until}"


def agenda_message(meetings, day):
    head = f"📅 <b>Meetings {day:%a %d/%m}</b>\n"
    if not meetings:
        return head + "\nNo meetings. ✅"
    head += f"{len(meetings)} meeting{'s' if len(meetings) > 1 else ''}\n"
    blocks = [f"\n<b>{time_range(m)}</b> {html.escape(m['subject'])}\n" + details_line(m)
              for m in meetings]
    return head + "\n".join(blocks)


def reminder_message(m, now):
    minutes = max(1, math.ceil((m["start"] - now).total_seconds() / 60))
    text = f"⏰ <b>In {minutes} min</b> · {time_range(m)}\n<b>{html.escape(m['subject'])}</b>"
    details = details_line(m)
    return text + ("\n" + details if details else "")


def outlook_namespace():
    wait_for_av()  # Organizer is behind Outlook's Allow/Deny prompt, like sender addresses
    return win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")


def calendar_tick(cfg, s, state, dry_run=False):
    """Send the agenda once a day and reminders for meetings about to start.
    Returns the updated state (saved to disk unless dry_run)."""
    now = datetime.now()
    today = now.date().isoformat()
    agenda_due = (DAY_NAMES[now.weekday()] in s["agenda_days"] and now.time() >= s["agenda_time"]
                  and state.get("agenda_sent") != today)
    if not agenda_due and not s["reminder"]:
        return state

    ns = outlook_namespace()
    messages = []
    if agenda_due:
        midnight = now.replace(hour=0, minute=0, second=0, microsecond=0)
        messages.append(agenda_message(meetings_between(ns, midnight, midnight + timedelta(days=1), s),
                                       midnight))
        state["agenda_sent"] = today
    reminded = state.setdefault("reminded", {})
    if s["reminder"]:
        for m in meetings_between(ns, now, now + s["reminder"], s):
            if m["all_day"] or m["start"] <= now or m["key"] in reminded:
                continue
            messages.append(reminder_message(m, now))
            reminded[m["key"]] = m["start"].isoformat()

    for text in messages:
        if dry_run:
            print(text + "\n---")
        else:
            send_telegram(cfg, text)
    if messages:
        log(f"Calendar sent {len(messages)} message(s)" + (" (dry run)" if dry_run else ""))
    if not dry_run:
        save_cal_state(state, now)
    return state


def main():
    parser = argparse.ArgumentParser(description="Outlook calendar agenda to Telegram")
    parser.add_argument("--day", type=int, default=0, help="0 = today, 1 = tomorrow, ...")
    parser.add_argument("--send", action="store_true", help="send the agenda to Telegram")
    args = parser.parse_args()
    if sys.stdout:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    cfg = load_config()
    try:
        # Preview works even while the feature is turned off in config.json
        s = calendar_settings({"calendar": {**cfg.get("calendar", {}), "enabled": True}})
    except ValueError as e:
        sys.exit(f"config.json calendar: {e}")
    if args.send:
        require_telegram(cfg)
    day = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0) + timedelta(days=args.day)
    text = agenda_message(meetings_between(outlook_namespace(), day, day + timedelta(days=1), s), day)
    print(text)
    if args.send:
        send_telegram(cfg, text)
        print("\nSent to Telegram.")


if __name__ == "__main__":
    main()
