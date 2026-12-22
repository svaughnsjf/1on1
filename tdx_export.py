#!/usr/bin/env python3
"""
tdx_activity.py
Scans the Outlook folder 'TeamDynamix' for emails from the last DAYS_BACK days,
extracts the ticket number from each email, fetches the ticket from the
TeamDynamix REST API, keeps tickets where TARGET_USER is in CreatedFullName,
RequestorName, or ResponsibleFullName, and exports the results to tdx_export.json.

Requirements (from an activated virtual environment):
    pip install pywin32 requests python-dotenv

Usage:
    python tdx_activity.py

Configuration:
    Credentials and API settings are read from .env in the same folder:
        TDX_BASE_URL=https://sjfc.teamdynamix.com/TDWebApi/api
        TDX_APP_ID=515
        TDX_USERNAME=your_username
        TDX_PASSWORD=your_password
"""
import datetime
import html
import json
import os
import re
import sys
import time
from pathlib import Path

import requests
import win32com.client
from dotenv import load_dotenv

# ---------------- Configuration ----------------
SCRIPT_DIR = Path(__file__).resolve().parent
load_dotenv(SCRIPT_DIR / ".env")

TARGET_USER = "Steve Vaughn"
DAYS_BACK = 90
OUTPUT_FILE = SCRIPT_DIR / "tdx_export.json"
OUTLOOK_FOLDER_NAME = "TeamDynamix"
API_PAUSE_SECONDS = 0.5          # pause between API calls to respect rate limits

OL_MAIL_ITEM = 43                # Outlook item class for an email

# Fields pulled from the TDX API (and their JSON keys)
TICKET_FIELDS = [
    "ID",
    "FormName",
    "Title",
    "Description",
    "WebUiUrl",
    "StatusName",
    "CreatedDate",
    "CreatedFullName",
    "RequestorName",
    "ResponsibleFullName",
]

# Fields checked for TARGET_USER
MATCH_FIELDS = ["CreatedFullName", "RequestorName", "ResponsibleFullName"]

REQUIRED_ENV = ["TDX_BASE_URL", "TDX_APP_ID", "TDX_USERNAME", "TDX_PASSWORD"]


# ---------------- Helpers ----------------
def load_config() -> dict:
    missing = [k for k in REQUIRED_ENV if not os.getenv(k)]
    if missing:
        sys.exit(f"Missing values in .env: {', '.join(missing)}")
    config = {k: os.getenv(k) for k in REQUIRED_ENV}
    config["TDX_BASE_URL"] = config["TDX_BASE_URL"].rstrip("/")
    return config


def clean_text(value) -> str:
    """Format a value: strip HTML, blank out placeholder dates, collapse whitespace."""
    if value is None:
        return ""
    if not isinstance(value, str):
        return str(value)
    if value.startswith("0001-01-01"):           # TDX placeholder for "no date"
        return ""
    value = re.sub(r"<br\s*/?>|</p>", " ", value, flags=re.I)
    value = re.sub(r"<[^>]+>", "", value)
    value = html.unescape(value).replace("\xa0", " ")
    return re.sub(r"\s+", " ", value).strip()


# ---------------- TeamDynamix API ----------------
def get_token(session: requests.Session, config: dict) -> str:
    resp = session.post(
        f"{config['TDX_BASE_URL']}/auth",
        json={"UserName": config["TDX_USERNAME"], "Password": config["TDX_PASSWORD"]},
        timeout=30,
    )
    if resp.status_code == 401:
        sys.exit("Authentication failed (401). Check TDX_USERNAME / TDX_PASSWORD in .env.")
    resp.raise_for_status()
    return resp.text.strip().strip('"')


def get_ticket(session: requests.Session, config: dict, ticket_id: int):
    """Return the ticket as a dict, or None if it cannot be retrieved."""
    url = f"{config['TDX_BASE_URL']}/{config['TDX_APP_ID']}/tickets/{ticket_id}"

    for attempt in range(2):
        resp = session.get(url, timeout=30)

        if resp.status_code == 429 and attempt == 0:
            # Rate limited: wait for the reset window, then retry once
            wait = 60
            reset = resp.headers.get("X-RateLimit-Reset")
            if reset:
                try:
                    reset_dt = datetime.datetime.strptime(reset, "%a, %d %b %Y %H:%M:%S GMT")
                    reset_dt = reset_dt.replace(tzinfo=datetime.timezone.utc)
                    now = datetime.datetime.now(datetime.timezone.utc)
                    wait = max(1, int((reset_dt - now).total_seconds()) + 1)
                except ValueError:
                    pass
            print(f"  [Wait] Rate limited; pausing {wait}s...", file=sys.stderr)
            time.sleep(wait)
            continue

        if resp.status_code in (403, 404):
            reason = "access denied" if resp.status_code == 403 else "not found"
            print(f"  [Skip] Ticket {ticket_id}: {reason} (HTTP {resp.status_code})",
                  file=sys.stderr)
            return None

        if not resp.ok:
            print(f"  [Skip] Ticket {ticket_id}: HTTP {resp.status_code}", file=sys.stderr)
            return None

        return resp.json()

    return None


# ---------------- Outlook ----------------
def find_folder(namespace, folder_name: str):
    """Find a folder by name, searching the primary mailbox before archives."""
    target = folder_name.lower()

    def _walk(parent):
        for f in parent.Folders:
            if f.Name.lower() == target:
                return f
            found = _walk(f)
            if found:
                return found
        return None

    # 1. Primary mailbox first (the store that holds your default Inbox)
    try:
        primary_root = namespace.GetDefaultFolder(6).Parent   # 6 = Inbox; parent = mailbox root
        if primary_root.Name.lower() == target:
            return primary_root
        found = _walk(primary_root)
        if found:
            return found
    except Exception as e:
        print(f"  [Outlook] Primary mailbox search failed: {e}", file=sys.stderr)

    # 2. Fall back to every store (archives, PSTs, shared mailboxes)
    for root in namespace.Folders:
        found = _walk(root)
        if found:
            return found
    return None


def extract_ticket_id(subject: str, body: str):
    """Find a ticket number in the email subject or body."""
    combined = f"{subject or ''} {body or ''}"

    # 1) Most reliable: the TicketID= parameter in a TDX link
    match = re.search(r"TicketID=(\d{7,9})", combined, re.IGNORECASE)
    if match:
        return int(match.group(1))

    # 2) Text such as "Ticket #31184218" or "Ticket: 31184218"
    match = re.search(r"Ticket\s*(?:ID)?\s*[#:]?\s*(\d{7,9})", combined, re.IGNORECASE)
    if match:
        return int(match.group(1))

    # 3) Fallback: a standalone 8-digit number beginning with 3 (current SJFC range)
    match = re.search(r"\b(3\d{7})\b", combined)
    if match:
        return int(match.group(1))

    return None


def get_recent_emails(folder_name: str, days: int) -> list:
    """Return [{ticket_id, email_date, subject}] for emails in the last N days, newest first."""
    try:
        namespace = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    except Exception as e:
        sys.exit(f"Failed to connect to Outlook: {e}\nMake sure desktop Outlook is installed and open.")

    folder = find_folder(namespace, folder_name)
    if not folder:
        sys.exit(f"Could not find Outlook folder '{folder_name}'.")

    print(f"  [Outlook] MATCHED FOLDER PATH: {folder.FolderPath}")

    # Let Outlook filter by date (avoids timezone issues comparing COM dates in Python)
    cutoff = datetime.datetime.now() - datetime.timedelta(days=days)

    items = folder.Items
    items.Sort("[ReceivedTime]", True)          # newest first
    print(f"  [Outlook] Folder '{folder.Name}' has {items.Count} total items. Cutoff: {cutoff:%Y-%m-%d %H:%M}")

    records = []
    idx = 0
    item = items.GetFirst()
    newest_logged = False
    while item is not None:
        try:
            received = item.ReceivedTime.replace(tzinfo=None)   # COM datetime -> plain datetime

            if not newest_logged:
                print(f"  [Outlook] Newest item in folder: {received:%Y-%m-%d %H:%M}")
                newest_logged = True

            if received < cutoff:
                print(f"  [Outlook] Reached {received:%Y-%m-%d %H:%M}, older than cutoff. Stopping.")
                break

            idx += 1
            if item.Class == OL_MAIL_ITEM:
                subj = (item.Subject or "").strip()
                ticket_id = extract_ticket_id(item.Subject, item.Body)
                if ticket_id:
                    print(f"    [{idx}] [Read] {received:%Y-%m-%d %H:%M} | Ticket #{ticket_id} | {subj[:60]}")
                    records.append({
                        "ticket_id": ticket_id,
                        "email_date": received.strftime("%Y-%m-%d %H:%M"),
                        "subject": item.Subject,
                    })
                else:
                    print(f"    [{idx}] [No Ticket #] {received:%Y-%m-%d %H:%M} | {subj[:60]}")
            else:
                print(f"    [{idx}] [Skip Non-Email] Class {item.Class}")
        except Exception as e:
            print(f"    [Skip] Unreadable item: {e}", file=sys.stderr)
        item = items.GetNext()

    print(f"  [Outlook] {idx} item(s) in window; {len(records)} with a ticket number.")
    records.sort(key=lambda r: r["email_date"], reverse=True)
    return records


# ---------------- Main ----------------
def main():
    started = datetime.datetime.now()
    config = load_config()

    print(f"Reading Outlook folder '{OUTLOOK_FOLDER_NAME}' (last {DAYS_BACK} days)...")
    email_records = get_recent_emails(OUTLOOK_FOLDER_NAME, DAYS_BACK)
    unique_ids = {r["ticket_id"] for r in email_records}
    print(f"Found {len(email_records)} email(s) referencing {len(unique_ids)} ticket(s).")

    matched_tickets = []
    seen = set()
    target = TARGET_USER.lower()

    if email_records:
        with requests.Session() as session:
            token = get_token(session, config)
            session.headers.update({"Authorization": f"Bearer {token}"})

            for record in email_records:              # newest first
                tid = record["ticket_id"]
                if tid in seen:
                    continue                          # keep the most recent email date only
                seen.add(tid)

                ticket = get_ticket(session, config, tid)
                time.sleep(API_PAUSE_SECONDS)
                if not ticket:
                    continue

                item = {"EmailDate": record["email_date"]}
                item.update({f: clean_text(ticket.get(f)) for f in TICKET_FIELDS})

                if any(target in item[f].lower() for f in MATCH_FIELDS):
                    matched_tickets.append(item)
                    print(f"  [Match] {tid}: {item['Title']} ({item['StatusName']})")

    output = {
        "metadata": {
            "exported_at": datetime.datetime.now().isoformat(timespec="seconds"),
            "days_back": DAYS_BACK,
            "target_user": TARGET_USER,
            "outlook_folder": OUTLOOK_FOLDER_NAME,
            "counts": {
                "emails_scanned": len(email_records),
                "unique_tickets_referenced": len(unique_ids),
                "matched_tickets": len(matched_tickets),
            },
        },
        "tickets": matched_tickets,
    }

    # Write to a temp file first so a crash never leaves a broken JSON
    tmp = OUTPUT_FILE.with_suffix(".json.tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(output, f, indent=2, ensure_ascii=False)
    tmp.replace(OUTPUT_FILE)

    print(f"\nDone. Wrote {len(matched_tickets)} ticket(s) to {OUTPUT_FILE}")


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"ERROR: {e}", file=sys.stderr)
        sys.exit(1)                                   # lets collect_activities.py see the failure
