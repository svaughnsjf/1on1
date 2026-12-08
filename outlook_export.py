#!/usr/bin/env python3
"""
outlook_export.py
Exports raw Outlook items from the last DAYS_BACK days to a JSON file.
One record per email or calendar event. No analysis.

Exported:
    - Inbox
    - Sent Items
    - Calendar (recurring meetings are expanded into individual occurrences)
    - Extra folders listed in EXTRA_FOLDERS

Progress output:
    - Timestamped log lines for each step
    - A progress line every PROGRESS_EVERY items
    - A heartbeat every HEARTBEAT_SECONDS that shows the current step and how
      long it has been since the last progress. If that number keeps growing,
      the script is stuck on the step shown.

Output:
    outlook_analysis.json (same folder as this script, so collect_activities.py
    can archive it)

Requirements (Windows + classic desktop Outlook):
    pip install pywin32

Usage:
    python outlook_export.py
"""
import json
import re
import sys
import threading
import time
from datetime import datetime, timedelta
from pathlib import Path

import win32com.client

# ---------------- Configuration ----------------
SCRIPT_DIR = Path(__file__).resolve().parent
OUTPUT_FILE = SCRIPT_DIR / "outlook_export.json"

DAYS_BACK = 90                        # how far back to export
DAYS_AHEAD = 0                        # calendar only: include future events (0 = none)
BODY_CHARS = 1500                     # truncate bodies; 0 = leave bodies out
EXTRA_FOLDERS = ["Bethzaida", "Catrina"]

# Folder search settings
SEARCH_ALL_MAILBOXES = False          # False = only your own mailbox (fast, recommended)
SKIP_FOLDERS = ["public folders", "conversation history", "sync issues",
                "deleted items", "junk email", "rss feeds", "archive"]
MAX_DEPTH = 6                         # how deep to look for the extra folders

# Progress settings
PROGRESS_EVERY = 100                  # print a line every N items
HEARTBEAT_SECONDS = 15                # print a "still working" line this often

# Outlook constants
OL_SENT, OL_INBOX, OL_CALENDAR = 5, 6, 9
OL_APPOINTMENT_ITEM_TYPE = 1          # Folder.DefaultItemType for calendar folders
PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"


# ---------------- Progress / logging ----------------
STATUS = {"step": "starting", "detail": "", "last": time.time()}
SCRIPT_START = time.time()


def log(msg):
    elapsed = int(time.time() - SCRIPT_START)
    print(f"[{datetime.now():%H:%M:%S} +{elapsed:>4}s] {msg}", flush=True)


def set_status(step, detail=""):
    STATUS["step"] = step
    STATUS["detail"] = detail
    STATUS["last"] = time.time()


def set_detail(detail):
    STATUS["detail"] = detail
    STATUS["last"] = time.time()


def heartbeat(stop_event):
    """Background thread: periodically report what the script is doing."""
    while not stop_event.wait(HEARTBEAT_SECONDS):
        idle = int(time.time() - STATUS["last"])
        detail = f" | {STATUS['detail']}" if STATUS["detail"] else ""
        warn = "  <-- possibly stuck here" if idle >= 60 else ""
        log(f"  ...still working: {STATUS['step']}{detail} "
            f"({idle}s since last progress){warn}")


# ---------------- Helpers ----------------
def get(obj, attr, default=None):
    """Read a COM property without crashing if it is missing on this item type."""
    try:
        return getattr(obj, attr)
    except Exception:
        return default


def to_dt(com_time):
    """Outlook COM time -> timezone-naive datetime (None for Outlook's 'no date')."""
    try:
        if com_time is None or com_time.year < 1900 or com_time.year > 4000:
            return None
        return datetime(com_time.year, com_time.month, com_time.day,
                        com_time.hour, com_time.minute, com_time.second)
    except Exception:
        return None


def to_iso(com_time):
    dt = to_dt(com_time)
    return dt.isoformat() if dt else None


def clean(text):
    """Collapse whitespace and truncate to BODY_CHARS."""
    if not text or BODY_CHARS <= 0:
        return ""
    return re.sub(r"\s+", " ", str(text)).strip()[:BODY_CHARS]


def outlook_date(dt):
    """Date format for Items.Restrict() (US locale).
    If the calendar export is empty on a UK/EU locale, use "%d/%m/%Y %H:%M".
    """
    return dt.strftime("%m/%d/%Y %I:%M %p")


_smtp_cache = {}


def sender_email(item):
    """Return a real SMTP address, converting Exchange (EX) addresses when possible."""
    addr = get(item, "SenderEmailAddress") or ""
    if get(item, "SenderEmailType") != "EX":
        return addr
    if addr in _smtp_cache:
        return _smtp_cache[addr]
    smtp = addr
    try:
        sender = item.Sender
        ex_user = sender.GetExchangeUser()
        if ex_user is not None and ex_user.PrimarySmtpAddress:
            smtp = ex_user.PrimarySmtpAddress
        else:
            smtp = sender.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS) or addr
    except Exception:
        pass
    _smtp_cache[addr] = smtp
    return smtp


def attachment_count(item):
    try:
        return item.Attachments.Count
    except Exception:
        return 0


def find_folders(ns, names):
    """
    Search once for several folder names. Returns {name: [folder, ...]}.
    By default only your own mailbox is searched, skipping slow/irrelevant folders.
    """
    targets = {n.strip().lower(): n for n in names}
    found = {n: [] for n in names}
    visited = 0

    if SEARCH_ALL_MAILBOXES:
        roots = list(ns.Folders)
    else:
        roots = [ns.GetDefaultFolder(OL_INBOX).Parent]   # root of your mailbox

    def walk(folders, depth):
        nonlocal visited
        if depth > MAX_DEPTH:
            return
        for f in folders:
            try:
                name = f.Name.strip()
                path = get(f, "FolderPath", name)
                visited += 1
                set_detail(f"checking {path}")
                if visited % 25 == 0:
                    log(f"  Folder search: {visited} folders checked (now at {path})")
                if name.lower() in targets:
                    original = targets[name.lower()]
                    found[original].append(f)
                    log(f"  Found '{original}': {path}")
                if name.lower() in SKIP_FOLDERS:
                    continue
                walk(f.Folders, depth + 1)
            except Exception as e:
                log(f"  Could not read a folder: {e}")
                continue

    for root in roots:
        root_name = get(root, "Name", "?")
        if root_name.strip().lower() in SKIP_FOLDERS:
            log(f"  Skipping mailbox '{root_name}'")
            continue
        log(f"  Searching mailbox '{root_name}'...")
        walk(root.Folders, 1)

    log(f"  Folder search finished: {visited} folders checked")
    return found


# ---------------- Record builders ----------------
def mail_record(item, label, folder_path):
    return {
        "EntryID": get(item, "EntryID"),
        "Folder": label,
        "FolderPath": folder_path,
        "ItemType": get(item, "MessageClass"),
        "Received": to_iso(get(item, "ReceivedTime")),
        "Sent": to_iso(get(item, "SentOn")),
        "From": get(item, "SenderName"),
        "FromEmail": sender_email(item),
        "To": get(item, "To"),
        "CC": get(item, "CC"),
        "Subject": get(item, "Subject"),
        "ConversationTopic": get(item, "ConversationTopic"),
        "ConversationID": get(item, "ConversationID"),
        "Importance": get(item, "Importance"),       # 0 low, 1 normal, 2 high
        "Unread": get(item, "UnRead"),
        "FlagStatus": get(item, "FlagStatus"),       # 2 = flagged
        "Categories": get(item, "Categories"),
        "Attachments": attachment_count(item),
        "Body": clean(get(item, "Body")),
    }


def event_record(appt, label, folder_path):
    return {
        "EntryID": get(appt, "EntryID"),
        "Folder": label,
        "FolderPath": folder_path,
        "Start": to_iso(get(appt, "Start")),
        "End": to_iso(get(appt, "End")),
        "DurationMin": get(appt, "Duration") or 0,
        "AllDay": get(appt, "AllDayEvent"),
        "Subject": get(appt, "Subject"),
        "Organizer": get(appt, "Organizer"),
        "RequiredAttendees": get(appt, "RequiredAttendees"),
        "OptionalAttendees": get(appt, "OptionalAttendees"),
        "Location": get(appt, "Location"),
        "Categories": get(appt, "Categories"),
        "Recurring": get(appt, "IsRecurring"),
        "BusyStatus": get(appt, "BusyStatus"),        # 0 free, 1 tentative, 2 busy, 3 OOF
        "MeetingStatus": get(appt, "MeetingStatus"),  # 0 appointment, 1 meeting, 5/7 cancelled
        "ResponseStatus": get(appt, "ResponseStatus"),
        "Body": clean(get(appt, "Body")),
    }


# ---------------- Exporters ----------------
def export_mail_folder(folder, label, date_field="ReceivedTime"):
    """Export mail-type items newer than the cutoff (newest first)."""
    folder_path = get(folder, "FolderPath", label)
    set_status(f"Exporting {label}", f"opening {folder_path}")
    log(f"{label}: starting ({folder_path}, {get(folder.Items, 'Count', '?')} total items in folder)")

    cutoff = datetime.now() - timedelta(days=DAYS_BACK)
    items = folder.Items
    items.Sort(f"[{date_field}]", True)              # newest first

    rows, skipped, seen = [], 0, 0
    for item in items:
        seen += 1
        try:
            when = to_dt(get(item, date_field))
            set_detail(f"item {seen} ({when:%Y-%m-%d} - {str(get(item, 'Subject', ''))[:50]})"
                       if when else f"item {seen}")
            if when is None:
                continue
            if when < cutoff:
                break                                 # the rest are older
            msg_class = str(get(item, "MessageClass", ""))
            if not (msg_class.startswith("IPM.Note")
                    or msg_class.startswith("IPM.Schedule.Meeting")):
                continue                              # skip receipts, reports, etc.
            rows.append(mail_record(item, label, folder_path))
            if len(rows) % PROGRESS_EVERY == 0:
                log(f"  {label}: {len(rows)} exported so far (now at {when:%Y-%m-%d})")
        except Exception as e:
            skipped += 1
            log(f"  Skipped an item in {folder_path}: {e}")

    log(f"{label} ({folder_path}): {len(rows)} items"
        + (f", {skipped} skipped" if skipped else ""))
    return rows


def export_calendar_folder(folder, label):
    """Export calendar events in the window, with recurrences expanded."""
    folder_path = get(folder, "FolderPath", label)
    set_status(f"Exporting {label}", f"filtering {folder_path}")
    log(f"{label}: starting ({folder_path})")

    start = datetime.now() - timedelta(days=DAYS_BACK)
    end = datetime.now() + timedelta(days=DAYS_AHEAD)

    items = folder.Items
    items.Sort("[Start]")                             # must sort before IncludeRecurrences
    items.IncludeRecurrences = True
    items = items.Restrict(
        f"[Start] >= '{outlook_date(start)}' AND [Start] <= '{outlook_date(end)}'"
    )

    rows, skipped = [], 0
    for appt in items:
        try:
            appt_start = to_dt(get(appt, "Start"))
            set_detail(f"event {len(rows) + 1} ({appt_start:%Y-%m-%d})"
                       if appt_start else f"event {len(rows) + 1}")
            if appt_start and appt_start > end:
                break                                 # guard against endless recurrences
            rows.append(event_record(appt, label, folder_path))
            if len(rows) % PROGRESS_EVERY == 0:
                log(f"  {label}: {len(rows)} events so far (now at {appt_start:%Y-%m-%d})")
        except Exception as e:
            skipped += 1
            log(f"  Skipped an event in {folder_path}: {e}")

    log(f"{label} ({folder_path}): {len(rows)} events"
        + (f", {skipped} skipped" if skipped else ""))
    return rows


def export_extra_folders(ns, names):
    """Find the extra folders (one search for all names) and export each one."""
    set_status("Searching for extra folders", ", ".join(names))
    log(f"Searching for folders: {', '.join(names)} "
        f"({'all mailboxes' if SEARCH_ALL_MAILBOXES else 'your mailbox only'})")
    matches = find_folders(ns, names)

    results, missing = {}, []
    for name in names:
        if not matches[name]:
            log(f"{name}: folder not found - skipped")
            missing.append(name)
            results[name] = []
            continue
        rows = []
        for folder in matches[name]:
            if get(folder, "DefaultItemType") == OL_APPOINTMENT_ITEM_TYPE:
                rows += export_calendar_folder(folder, name)
            else:
                rows += export_mail_folder(folder, name, "ReceivedTime")
        results[name] = rows
    return results, missing


# ---------------- Main ----------------
def main():
    started = datetime.now()
    stop_event = threading.Event()
    threading.Thread(target=heartbeat, args=(stop_event,), daemon=True).start()

    try:
        set_status("Connecting to Outlook")
        log("Connecting to Outlook...")
        ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        log("Connected.")

        inbox = export_mail_folder(ns.GetDefaultFolder(OL_INBOX), "Inbox", "ReceivedTime")
        sent = export_mail_folder(ns.GetDefaultFolder(OL_SENT), "Sent", "SentOn")
        calendar = export_calendar_folder(ns.GetDefaultFolder(OL_CALENDAR), "Calendar")
        folders, missing = export_extra_folders(ns, EXTRA_FOLDERS)

        output = {
            "metadata": {
                "exported_at": datetime.now().isoformat(timespec="seconds"),
                "days_back": DAYS_BACK,
                "window_start": (started - timedelta(days=DAYS_BACK)).isoformat(timespec="seconds"),
                "window_end": (started + timedelta(days=DAYS_AHEAD)).isoformat(timespec="seconds"),
                "body_chars": BODY_CHARS,
                "missing_folders": missing,
                "counts": {
                    "inbox": len(inbox),
                    "sent": len(sent),
                    "calendar": len(calendar),
                    **{name: len(rows) for name, rows in folders.items()},
                },
            },
            "inbox": inbox,
            "sent": sent,
            "calendar": calendar,
            "folders": folders,
        }

        set_status("Writing JSON", str(OUTPUT_FILE))
        log(f"Writing {OUTPUT_FILE.name}...")
        tmp = OUTPUT_FILE.with_suffix(".json.tmp")
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(output, f, indent=2, ensure_ascii=False)
        tmp.replace(OUTPUT_FILE)
        size_mb = OUTPUT_FILE.stat().st_size / 1_048_576
        log(f"Done -> {OUTPUT_FILE} ({size_mb:.1f} MB)")
    finally:
        stop_event.set()


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        log(f"ERROR during '{STATUS['step']}' ({STATUS['detail']}): {e}")
        sys.exit(1)                                   # lets collect_activities.py see the failure
