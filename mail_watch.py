"""Outlook -> Telegram instant alerts.

Stays running, listens for Outlook's new-mail event and sends each important
email (same rules as mail_digest.py / config.json) to Telegram right away.
Meant to be started at login from the Windows Startup folder with pythonw.exe.

Usage:
    python mail_watch.py --dry-run   # print alerts instead of sending (Ctrl+C to stop)
    pythonw mail_watch.py            # normal background run
"""
import argparse
import sys
import time
from datetime import datetime, timedelta

import pythoncom
import win32api
import win32com.client
import win32event
import winerror

from calendar_alerts import calendar_settings, calendar_tick, load_cal_state
from mail_digest import (TelegramError, build_messages, collect, load_config, load_state, log,
                         mail_block, require_telegram, save_state, scan_window, send_telegram)

SAFETY_SCAN = timedelta(minutes=5)  # rescan even without an event (missed events, late sync)
BATCH_OVER = 3                      # more matches than this in one scan -> one digest message
RETRY_WAIT = 60
CAL_CHECK = timedelta(minutes=1)    # how often to check for the agenda / meeting reminders
CAL_ERROR_WAIT = timedelta(minutes=10)


class OutlookEvents:
    new_mail = False
    closed = False

    def OnNewMailEx(self, entry_ids):
        OutlookEvents.new_mail = True

    def OnQuit(self):
        OutlookEvents.closed = True


def outlook_running():
    try:
        wmi = win32com.client.GetObject(r"winmgmts:\\.\root\cimv2")
        return len(wmi.ExecQuery("SELECT Handle FROM Win32_Process WHERE Name='OUTLOOK.EXE'")) > 0
    except Exception:
        return True  # can't check -> just try to connect


def wait_for_outlook():
    """Attach only to an Outlook the user opened, never start a hidden one."""
    while not outlook_running():
        time.sleep(30)


def scan(cfg, last_run, seen, dry_run):
    now = datetime.now()
    scan_from, shown_from = scan_window(cfg, None, last_run)
    important, total, scanned = collect(cfg, scan_from, seen)
    if len(important) > BATCH_OVER:  # e.g. catching up after the PC was off
        messages = build_messages(important, total, shown_from, now)
    else:
        messages = ["🔔 " + mail_block(m, now) for m in reversed(important)]  # oldest first
    for i, text in enumerate(messages):
        if dry_run:
            print(text + "---")
            continue
        try:
            send_telegram(cfg, text)
        except TelegramError as e:
            if i == 0 and not e.reached:
                raise  # nothing went out (no internet): mails stay unseen, retried next loop
            # Don't retry this alert next loop: it may already have arrived, and resending
            # every minute is what flooded the chat while Telegram returned 502s/timeouts.
            log(f"WARN: alert skipped after 3 send attempts (mail is still in Outlook): {e}")
    if important:
        log(f"Watcher alerted: {len(important)} important of {total}")
    if dry_run:
        return now, {**seen, **scanned}
    save_state(now, {**seen, **scanned})
    return load_state()


def watch(cfg, dry_run):
    last_run, seen = load_state()
    outlook, next_scan = None, datetime.min
    try:
        cal = calendar_settings(cfg)
    except ValueError as e:
        log(f"ERROR: calendar alerts off - fix config.json: {e}")
        cal = None
    cal_state, next_cal = load_cal_state(), datetime.min
    log("Watcher started" + (" (dry run)" if dry_run else "") + (" with calendar alerts" if cal else ""))
    while True:
        try:
            if outlook is None:
                wait_for_outlook()
                outlook = win32com.client.DispatchWithEvents("Outlook.Application", OutlookEvents)
                OutlookEvents.closed = False
                next_scan = datetime.min  # catch up on what arrived while disconnected
                log("Watcher connected to Outlook")
            pythoncom.PumpWaitingMessages()
            if OutlookEvents.closed:
                log("Outlook closed - watcher waiting for it to reopen")
                outlook = None
                time.sleep(RETRY_WAIT)
                continue
            if OutlookEvents.new_mail or datetime.now() >= next_scan:
                OutlookEvents.new_mail = False
                last_run, seen = scan(cfg, last_run, seen, dry_run)
                next_scan = datetime.now() + SAFETY_SCAN
            if cal and datetime.now() >= next_cal:
                next_cal = datetime.now() + CAL_CHECK
                try:  # a calendar problem must not stop the mail alerts
                    cal_state = calendar_tick(cfg, cal, cal_state, dry_run)
                except Exception as e:
                    log(f"ERROR (calendar, retrying in 10 min): {e}")
                    next_cal = datetime.now() + CAL_ERROR_WAIT
        except Exception as e:
            log(f"ERROR (watcher, retrying in {RETRY_WAIT}s): {e}")
            outlook = None
            time.sleep(RETRY_WAIT)
            continue
        time.sleep(1)


def main():
    parser = argparse.ArgumentParser(description="Outlook important-mail instant alerts to Telegram")
    parser.add_argument("--dry-run", action="store_true", help="print alerts; don't send or save state")
    args = parser.parse_args()
    if sys.stdout:  # pythonw has no console; elsewhere make sure emoji can print
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    mutex = win32event.CreateMutex(None, False, "OutlookMailDigestWatcher")  # noqa: F841 keep alive
    if win32api.GetLastError() == winerror.ERROR_ALREADY_EXISTS:
        log("Watcher already running - this copy exits")
        return

    cfg = load_config()
    if not args.dry_run:
        require_telegram(cfg)
    try:
        watch(cfg, args.dry_run)
    except KeyboardInterrupt:
        log("Watcher stopped")


if __name__ == "__main__":
    main()
