"""Outlook -> Telegram important-mail digest.

Reads mail from the classic Outlook desktop app (COM), keeps only emails that
match the rules in config.json, and sends sender + subject to Telegram.

Usage:
    python mail_digest.py --get-chat-id      # after messaging your bot once
    python mail_digest.py --dry-run          # print digest, don't send, don't save state
    python mail_digest.py --dry-run --hours 48
    python mail_digest.py                    # normal run (used by Task Scheduler)
"""
import argparse
import html
import json
import os
import re
import sys
import time
from datetime import datetime, timedelta
from pathlib import Path

import requests
import urllib3
import win32com.client

BASE_DIR = Path(__file__).resolve().parent
CONFIG_PATH = BASE_DIR / "config.json"
ENV_PATH = BASE_DIR / ".env"
STATE_PATH = BASE_DIR / "last_run.json"
LOG_PATH = BASE_DIR / "mail_digest.log"

OL_MAIL = 43
OL_MEETING_REQUEST = 53
OL_TO = 1
OL_FLAG_MARKED = 2
OL_IMPORTANCE_HIGH = 2
TELEGRAM_LIMIT = 4000
SYNC_OVERLAP = timedelta(hours=1)
SEEN_KEEP = timedelta(days=2)
AV_WAIT = timedelta(minutes=5)
SEND_RETRY_WAITS = (15, 45)  # seconds before the 2nd and 3rd Telegram send attempt
RECURRENCE = {0: "daily", 1: "weekly", 2: "monthly", 3: "monthly", 5: "yearly", 6: "yearly"}
HEADER_FIELDS = ("from:", "sent:", "to:", "cc:", "subject:", "date:", "when:", "where:",
                 "จาก:", "ส่งแล้ว:", "ส่ง:", "ถึง:", "สำเนาถึง:", "ชื่อเรื่อง:", "เรื่อง:",
                 "วันที่:", "เมื่อใด:", "ที่ใหน:", "ที่ไหน:")
GREETINGS = ("dear", "hi ", "hi,", "hello", "เรียน", "สวัสดี")
SIGN_OFFS = ("best regards", "regards", "thanks", "thank you", "ขอบคุณ", "ขอแสดงความนับถือ")


def log(msg):
    line = f"{datetime.now():%Y-%m-%d %H:%M:%S} {msg}"
    print(line)
    with LOG_PATH.open("a", encoding="utf-8") as f:
        f.write(line + "\n")


def load_env():
    """Read KEY=VALUE lines from .env (no extra dependency needed)."""
    env = {}
    if ENV_PATH.exists():
        for line in ENV_PATH.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                key, value = line.split("=", 1)
                env[key.strip()] = value.strip().strip('"').strip("'")
    return env


def load_config():
    with CONFIG_PATH.open(encoding="utf-8") as f:
        cfg = json.load(f)
    env = load_env()
    cfg["telegram"] = {
        "bot_token": os.environ.get("TELEGRAM_BOT_TOKEN") or env.get("TELEGRAM_BOT_TOKEN", ""),
        "chat_id": os.environ.get("TELEGRAM_CHAT_ID") or env.get("TELEGRAM_CHAT_ID", ""),
    }
    # VIP addresses/domains are kept in .env (comma-separated) so config.json holds no personal data
    rules = cfg.setdefault("rules", {})
    for key, env_key in (("vip_senders", "VIP_SENDERS"), ("vip_domains", "VIP_DOMAINS")):
        values = os.environ.get(env_key) or env.get(env_key, "")
        rules[key] = rules.get(key, []) + [v.strip() for v in values.split(",") if v.strip()]
    return cfg


def require_telegram(cfg, need_chat_id=True):
    tg = cfg["telegram"]
    if not tg["bot_token"]:
        sys.exit("TELEGRAM_BOT_TOKEN is empty in .env")
    if need_chat_id and not tg["chat_id"]:
        sys.exit("TELEGRAM_CHAT_ID is empty in .env (run --get-chat-id first)")


def load_state():
    if STATE_PATH.exists():
        state = json.loads(STATE_PATH.read_text(encoding="utf-8"))
        return datetime.fromisoformat(state["last_run"]), state.get("seen", {})
    return None, {}


def scan_window(cfg, hours_override, last_run):
    """Return (scan_from, shown_from). Scanning starts SYNC_OVERLAP before the last
    run because Outlook can sync a mail late with an older ReceivedTime; `seen`
    stops those overlap mails from being reported twice."""
    if hours_override:
        start = datetime.now() - timedelta(hours=hours_override)
        return start, start
    if last_run:
        return last_run - SYNC_OVERLAP, last_run
    start = datetime.now() - timedelta(hours=cfg.get("lookback_hours_first_run", 24))
    return start, start


def save_state(run_time, seen):
    cutoff = (run_time - SEEN_KEEP).isoformat()
    seen = {k: v for k, v in seen.items() if v >= cutoff}
    STATE_PATH.write_text(json.dumps({"last_run": run_time.isoformat(), "seen": seen}),
                          encoding="utf-8")


def smtp_of(address_entry, fallback=""):
    """Resolve Exchange (EX) addresses to a normal SMTP address."""
    try:
        if address_entry is None:
            return fallback.lower()
        if address_entry.Type == "EX":
            user = address_entry.GetExchangeUser()
            if user is not None:
                return user.PrimarySmtpAddress.lower()
        return (address_entry.Address or fallback).lower()
    except Exception:
        return fallback.lower()


def local_naive(dt):
    # pywin32 returns Outlook local time labelled as UTC; drop the tz label.
    return datetime(dt.year, dt.month, dt.day, dt.hour, dt.minute, dt.second)


def is_ignored(sender, sender_name, subject, ignore):
    if sender in [s.lower() for s in ignore.get("senders", [])]:
        return True
    if any(s.lower() in sender_name.lower() for s in ignore.get("sender_name_contains", [])):
        return True
    if any(s.lower() in sender for s in ignore.get("sender_contains", [])):
        return True
    return any(s.lower() in subject.lower() for s in ignore.get("subject_contains", []))


def match_reasons(item, sender, subject, my_smtp, rules):
    """Return the list of rule names this email matched (empty = not important)."""
    reasons = []
    subj = subject.lower()

    if sender in [s.lower() for s in rules.get("vip_senders", [])]:
        reasons.append("VIP")
    elif any(sender.endswith("@" + d.lower()) for d in rules.get("vip_domains", [])):
        reasons.append("VIP domain")

    if rules.get("high_importance_flag") and item.Importance == OL_IMPORTANCE_HIGH:
        reasons.append("High importance")

    if rules.get("flagged_items") and getattr(item, "FlagStatus", 0) == OL_FLAG_MARKED:
        reasons.append("Flagged")

    hits = [k for k in rules.get("subject_keywords", []) if k.lower() in subj]
    if hits:
        reasons.append("Keyword: " + ", ".join(hits[:3]))

    # Whole-word match so "AX" hits "[AX] PO-123" / "AX2012" but not "tax" or "max".
    words = [w for w in rules.get("subject_words", [])
             if re.search(r"(?<![a-z])" + re.escape(w.lower()) + r"(?![a-z])", subj)]
    if words:
        reasons.append("Word: " + ", ".join(words[:3]))

    if rules.get("direct_to_me") and my_smtp:
        try:
            to_list = [smtp_of(r.AddressEntry, r.Address or "")
                       for r in item.Recipients if r.Type == OL_TO]
            if my_smtp in to_list and len(to_list) <= rules.get("direct_to_me_max_recipients", 3):
                reasons.append("Sent to you")
        except Exception:
            pass

    return reasons


def my_address(ns):
    # Session.Accounts first: CurrentUser is behind Outlook's security prompt and
    # fails with "Operation aborted" when nobody clicks Allow (scheduled runs).
    try:
        for account in ns.Accounts:
            if account.SmtpAddress:
                return account.SmtpAddress.lower()
    except Exception:
        pass
    try:
        return ns.CurrentUser.AddressEntry.GetExchangeUser().PrimarySmtpAddress.lower()
    except Exception:
        return ""


def meeting_info(item):
    """Start/end/location of a meeting invite, or None if Outlook can't give it."""
    try:
        appt = item.GetAssociatedAppointment(False)
        if appt is None:
            return None
        repeat = RECURRENCE.get(appt.GetRecurrencePattern().RecurrenceType) if appt.IsRecurring else None
        return {"start": local_naive(appt.Start), "end": local_naive(appt.End),
                "location": appt.Location or "", "repeat": repeat, "all_day": bool(appt.AllDayEvent)}
    except Exception:
        return None


def preview_of(item, limit):
    """First lines the sender actually wrote: skips greetings, forward headers and
    separators; stops at the quoted mail, sign-off or Teams join block."""
    try:
        body = item.Body or ""
    except Exception:
        return ""
    lines = []
    for raw in body.splitlines():
        line = " ".join(raw.split())
        low = line.lower()
        if not line:
            continue
        boilerplate = (set(line) <= set("_-=* ") or "original message" in low
                       or low.startswith(HEADER_FIELDS) or "microsoft teams" in low)
        if boilerplate or (lines and low.startswith(SIGN_OFFS)):
            if lines:
                break
            continue
        if not lines and low.startswith(GREETINGS) and len(line) < 60:
            continue
        lines.append(line)
        if sum(map(len, lines)) >= limit:
            break
    text = " ".join(lines)
    return text if len(text) <= limit else text[:limit].rstrip() + "…"


def av_ready():
    """True when Windows Security Center reports an antivirus that is on and up to date.
    Outlook only skips its 'program is trying to access e-mail address' Allow/Deny
    prompt in that state - right after waking from sleep the AV hasn't reported yet."""
    try:
        wmi = win32com.client.GetObject(r"winmgmts:\\.\root\SecurityCenter2")
        for av in wmi.InstancesOf("AntiVirusProduct"):
            state = av.productState  # 0xAABBCC: BB 0x10 = on, CC 0x10 = out of date
            if state & 0x1000 and not state & 0x10:
                return True
    except Exception:
        return True  # can't check -> don't block the run
    return False


def wait_for_av():
    deadline = datetime.now() + AV_WAIT
    while not av_ready():
        if datetime.now() >= deadline:
            log("WARN: antivirus not reported up to date - Outlook may show an Allow/Deny prompt")
            return
        time.sleep(10)


def collect(cfg, since, seen):
    """Returns (important, total, scanned) - scanned maps EntryID -> received time
    for every mail looked at, so the next run can skip it."""
    wait_for_av()
    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")
    my_smtp = my_address(ns)
    if not my_smtp:
        log("WARN: could not read your own address - 'Sent to you' rule skipped this run")

    rules, ignore = cfg["rules"], cfg.get("ignore", {})
    allowed = {OL_MAIL} | ({OL_MEETING_REQUEST} if cfg.get("include_meeting_invites") else set())
    important, total, scanned = [], 0, {}
    # Off by default: the preview sends part of the mail text to Telegram
    show_preview = cfg.get("show_preview", False)
    preview_chars = cfg.get("preview_chars", 150)

    for folder_name in cfg.get("folders", ["Inbox"]):
        folder = ns.GetDefaultFolder(6)  # Inbox
        if folder_name.lower() != "inbox":
            folder = folder.Folders[folder_name]  # subfolder of Inbox
        items = folder.Items
        items.Sort("[ReceivedTime]", True)  # newest first

        for item in items:
            try:
                received = local_naive(item.ReceivedTime)
            except Exception:
                continue
            if received < since:
                break
            if item.Class not in allowed or item.EntryID in seen:
                continue
            scanned[item.EntryID] = received.isoformat()
            total += 1

            subject = item.Subject or "(no subject)"
            sender = smtp_of(getattr(item, "Sender", None), getattr(item, "SenderEmailAddress", "") or "")
            if is_ignored(sender, item.SenderName or "", subject, ignore):
                continue

            reasons = match_reasons(item, sender, subject, my_smtp, rules)
            if item.Class == OL_MEETING_REQUEST:
                reasons.insert(0, "Meeting invite")
            if reasons:
                is_meeting = item.Class == OL_MEETING_REQUEST
                important.append({
                    "time": received,
                    "sender_name": item.SenderName or sender,
                    "subject": subject,
                    "reasons": reasons,
                    "meeting": meeting_info(item) if is_meeting else None,
                    "preview": preview_of(item, preview_chars) if show_preview else "",
                })

    important.sort(key=lambda m: m["time"], reverse=True)
    return important, total, scanned


def short_location(loc):
    loc = (loc or "").strip()
    if "teams" in loc.lower():
        return "Teams"
    if "zoom" in loc.lower():
        return "Zoom"
    if loc.lower().startswith("http"):
        return "Online"
    return loc


def meeting_line(m, now):
    start, end = m["start"], m["end"]
    days = (start.date() - now.date()).days
    day = {0: "<b>Today</b>", 1: "<b>Tomorrow</b>"}.get(days, f"{start:%a %d/%m}")
    if m["all_day"]:
        # Outlook stores all-day events as midnight -> next midnight
        last = end - timedelta(days=1)
        line = f"📅 {day}" + (f" – {last:%a %d/%m}" if last.date() > start.date() else "") + " (all day)"
    else:
        until = f"{end:%H:%M}" if end.date() == start.date() else f"{end:%d/%m %H:%M}"
        line = f"📅 {day} {start:%H:%M}–{until}"
    loc = short_location(m["location"])
    if loc:
        line += f" · 📍 {html.escape(loc)}"
    if m["repeat"]:
        line += f" ({m['repeat']})"
    return line + "\n"


def mail_block(m, now, prefix=""):
    block = (f"<b>{prefix}{html.escape(m['subject'])}</b>\n"
             f"👤 {html.escape(m['sender_name'])} · 🕒 {m['time']:%d/%m %H:%M}\n")
    if m["meeting"]:
        block += meeting_line(m["meeting"], now)
    if m["preview"]:
        block += f"💬 {html.escape(m['preview'])}\n"
    return block + f"🏷 {html.escape(' | '.join(m['reasons']))}\n"


def build_messages(important, total, since, now):
    header = (f"📬 <b>Mail digest</b> {since:%d/%m %H:%M} → {now:%d/%m %H:%M}\n"
              f"{len(important)} important of {total} emails\n")
    if not important:
        return [header + "\nNothing important. ✅"]

    blocks = ["\n" + mail_block(m, now, f"{i}. ") for i, m in enumerate(important, 1)]

    messages, current = [], header
    for block in blocks:
        if len(current) + len(block) > TELEGRAM_LIMIT:
            messages.append(current)
            current = ""
        current += block
    messages.append(current)
    return messages


class TelegramError(RuntimeError):
    """Sending failed. `reached` is False only when no attempt got to Telegram at all
    (no internet / DNS), so the message surely wasn't delivered and is safe to resend."""

    def __init__(self, msg, reached):
        super().__init__(msg)
        self.reached = reached


def never_reached(e):
    """True when the request surely never got to Telegram (DNS or connect failure)."""
    if isinstance(e, requests.ConnectTimeout):
        return True
    reason = getattr(e.args[0], "reason", None) if e.args else None
    return isinstance(reason, urllib3.exceptions.NewConnectionError)


def send_telegram(cfg, text):
    """Send one message, retrying network errors, 429 and 5xx up to 2 more times.
    Raises TelegramError. A 502 or read timeout can still have been delivered, so a
    retry may duplicate a message - at most 3 copies, never one per minute."""
    tg = cfg["telegram"]
    reached = False
    for wait in (*SEND_RETRY_WAITS, None):
        try:
            resp = requests.post(
                f"https://api.telegram.org/bot{tg['bot_token']}/sendMessage",
                json={"chat_id": tg["chat_id"], "text": text, "parse_mode": "HTML",
                      "disable_web_page_preview": True},
                timeout=30,
            )
        except requests.RequestException as e:
            reached = reached or not never_reached(e)
            # the error text contains the URL, which contains the bot token
            error, retry = str(e).replace(tg["bot_token"], "<token>"), True
        else:
            if resp.ok:
                return
            reached = True
            error = f"Telegram error {resp.status_code}: {resp.text}"
            retry = resp.status_code == 429 or resp.status_code >= 500
        if not retry or wait is None:
            raise TelegramError(error, reached)
        time.sleep(wait)


def get_chat_id(cfg):
    token = cfg["telegram"]["bot_token"]
    resp = requests.get(f"https://api.telegram.org/bot{token}/getUpdates", timeout=30)
    if not resp.ok:  # don't raise_for_status(): its message contains the token
        desc = resp.json().get("description", resp.text)
        hint = (" -> this bot has a webhook or another program polling it; "
                "get your ID from @userinfobot instead.") if resp.status_code == 409 else ""
        print(f"Telegram error {resp.status_code}: {desc}{hint}")
        return
    chats = {}
    for u in resp.json().get("result", []):
        msg = u.get("message") or u.get("channel_post") or u.get("my_chat_member") or {}
        chat = msg.get("chat")
        if chat:
            name = chat.get("title") or chat.get("first_name", "")
            chats[chat["id"]] = f"{chat['type']}: {name}"
    if not chats:
        print("No messages found. Send a message to the bot (or in the group with the bot), "
              "then rerun within 24 hours.")
    for chat_id, name in chats.items():
        print(f"chat_id = {chat_id}  ({name})")


def main():
    parser = argparse.ArgumentParser(description="Outlook important-mail digest to Telegram")
    parser.add_argument("--dry-run", action="store_true", help="print only; don't send or save state")
    parser.add_argument("--hours", type=float, help="look back N hours instead of since last run")
    parser.add_argument("--get-chat-id", action="store_true", help="print your Telegram chat_id")
    parser.add_argument("--scheduled", action="store_true",
                        help="used by Task Scheduler; does nothing when auto_run is false in config.json")
    args = parser.parse_args()
    if sys.stdout:  # Task Scheduler/redirected output uses cp874/cp1252, which can't print emoji
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    cfg = load_config()
    if args.scheduled and not cfg.get("auto_run", True):
        log("Scheduled run skipped (auto_run is false in config.json)")
        return
    if args.get_chat_id:
        require_telegram(cfg, need_chat_id=False)
        get_chat_id(cfg)
        return
    if not args.dry_run:
        require_telegram(cfg)

    now = datetime.now()
    last_run, seen = load_state()
    scan_from, shown_from = scan_window(cfg, args.hours, last_run)
    try:
        # --hours shows the whole window, including mail already reported
        important, total, scanned = collect(cfg, scan_from, {} if args.hours else seen)
        messages = build_messages(important, total, shown_from, now)
        if args.dry_run:
            print("\n---\n".join(messages))
            return
        for text in messages:
            send_telegram(cfg, text)
        print("\n---\n".join(messages))
        save_state(now, {**seen, **scanned})
        log(f"Sent digest: {len(important)} important of {total}")
    except Exception as e:
        log(f"ERROR: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
