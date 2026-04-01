#!/usr/bin/env python3
"""
Summit Logistics - Response Checker & Sent Tracker

Two jobs in one scheduled run:
  1. Scan Sent Items — find emails sent to leads that have a draft date but no
     sent date, and stamp the sent date automatically.
  2. Scan Inbox — find replies from leads and mark Response? = Y.

First run opens a browser login; subsequent runs use the cached token.

Usage:
    python3 response_checker.py --file leads.xlsx
    python3 response_checker.py --file leads.xlsx --dry-run
"""

import os
import sys
import openpyxl
import requests
from datetime import datetime
from pathlib import Path
from msal import PublicClientApplication, SerializableTokenCache
from dotenv import load_dotenv

load_dotenv()

LEAD_SHEET = "Lead Sheet"
SCOPES     = ["Mail.Read", "Mail.ReadWrite"]
CACHE_FILE = Path(__file__).parent / ".token_cache.json"

TOUCH_COLUMNS = {
    1: ("Draft Date (First Touch)",   "Sent Date (First Touch)"),
    2: ("Draft Date (2nd Touch)",     "Sent Date (Second Touch)"),
    3: ("Draft Date (Third Touch)",   "Sent Date (Third Touch)"),
    4: ("Draft Date (Fourth Touch)",  "Sent Date (Fourth Touch)"),
}


# ---------------------------------------------------------------------------
# Auth (with persistent token cache for headless runs)
# ---------------------------------------------------------------------------

def _load_cache():
    cache = SerializableTokenCache()
    if CACHE_FILE.exists():
        cache.deserialize(CACHE_FILE.read_text())
    return cache


def _save_cache(cache):
    if cache.has_state_changed:
        CACHE_FILE.write_text(cache.serialize())


def authenticate():
    cache  = _load_cache()
    tenant = os.getenv("TENANT_ID", "common")
    client = os.getenv("CLIENT_ID")
    if not client:
        print("✗ CLIENT_ID missing from .env")
        sys.exit(1)

    app      = PublicClientApplication(
        client,
        authority=f"https://login.microsoftonline.com/{tenant}",
        token_cache=cache,
    )
    accounts = app.get_accounts()
    result   = app.acquire_token_silent(SCOPES, account=accounts[0]) if accounts else None

    if not result:
        print("Opening browser for Outlook login (one-time setup)...")
        result = app.acquire_token_interactive(SCOPES)

    _save_cache(cache)

    if "access_token" not in result:
        print(f"✗ Auth failed: {result.get('error_description')}")
        sys.exit(1)

    print("✓ Authenticated")
    return result["access_token"]


# ---------------------------------------------------------------------------
# Excel helpers
# ---------------------------------------------------------------------------

def _col_index(ws, name):
    for c in range(1, ws.max_column + 1):
        h = ws.cell(row=1, column=c).value
        if h and str(h).strip().lower() == name.strip().lower():
            return c
    return None


def _ensure_col(ws, name):
    idx = _col_index(ws, name)
    if idx:
        return idx
    idx = ws.max_column + 1
    ws.cell(row=1, column=idx, value=name)
    return idx


def _as_date(value):
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()
    return value


def load_leads(excel_file):
    """
    Load all non-responded leads with their touch draft/sent state.
    Returns (wb, ws, leads) where leads is a list of dicts.
    """
    wb = openpyxl.load_workbook(excel_file)
    ws = wb[LEAD_SHEET]

    email_col    = _col_index(ws, "Email")
    response_col = _col_index(ws, "Response?")

    if not email_col:
        print("✗ 'Email' column not found in Lead Sheet")
        sys.exit(1)

    leads = []
    for row in range(2, ws.max_row + 1):
        email = ws.cell(row=row, column=email_col).value
        if not email:
            continue
        resp = ws.cell(row=row, column=response_col).value if response_col else None
        if resp and str(resp).strip().upper() == "Y":
            continue

        # Collect touch state: which touches are drafted but not yet sent
        pending_touches = []
        for t, (draft_col_name, sent_col_name) in TOUCH_COLUMNS.items():
            dc = _col_index(ws, draft_col_name)
            sc = _col_index(ws, sent_col_name)
            draft_val = ws.cell(row=row, column=dc).value if dc else None
            sent_val  = ws.cell(row=row, column=sc).value if sc else None
            if draft_val and not sent_val:
                pending_touches.append({
                    "touch":      t,
                    "draft_date": _as_date(draft_val),
                    "sent_col":   sent_col_name,
                })

        leads.append({
            "email":           str(email).strip().lower(),
            "row":             row,
            "pending_touches": pending_touches,
        })

    return wb, ws, leads, response_col


# ---------------------------------------------------------------------------
# Graph API helpers
# ---------------------------------------------------------------------------

def _graph_get_chunked(token, folder_path, email_list, extra_select=""):
    """
    Query a mail folder for messages to/from a list of emails (chunked to
    avoid URL length limits). Returns a dict: {lowercase_email: [message, ...]}
    """
    headers    = {"Authorization": f"Bearer {token}"}
    results    = {}
    chunk_size = 10

    for i in range(0, len(email_list), chunk_size):
        chunk        = email_list[i : i + chunk_size]
        filter_parts = [f"contains(toRecipients/any(r:r/emailAddress/address), '{e}')" for e in chunk]
        filter_str   = " or ".join(filter_parts)
        select       = f"toRecipients,sentDateTime,subject{extra_select}"

        url = (
            f"https://graph.microsoft.com/v1.0/me/mailFolders/{folder_path}/messages"
            f"?$filter={filter_str}&$select={select}&$top=100"
        )
        r = requests.get(url, headers=headers, timeout=15)
        if r.status_code != 200:
            print(f"  ✗ Graph error {r.status_code}: {r.text[:200]}")
            continue

        for msg in r.json().get("value", []):
            sent_dt = msg.get("sentDateTime")
            for recipient in msg.get("toRecipients", []):
                addr = recipient.get("emailAddress", {}).get("address", "").lower()
                if addr in chunk:
                    results.setdefault(addr, []).append({
                        "sentDateTime": sent_dt,
                        "subject":      msg.get("subject", ""),
                    })

    return results


def find_sent(token, leads):
    """
    Check Sent Items for emails to leads that have pending (drafted, unsent)
    touches. Only counts a message as "sent" if it was sent on or after the
    draft date for that touch.

    Returns: {email: touch_number} for the highest pending touch confirmed sent.
    """
    pending = [l for l in leads if l["pending_touches"]]
    if not pending:
        return {}

    email_list = [l["email"] for l in pending]
    sent_map   = _graph_get_chunked(token, "sentitems", email_list)

    confirmed = {}
    for lead in pending:
        email   = lead["email"]
        msgs    = sent_map.get(email, [])
        if not msgs:
            continue

        # Find the highest touch whose draft_date is on or before a sent message
        for touch_info in sorted(lead["pending_touches"], key=lambda x: x["touch"], reverse=True):
            draft_date = touch_info["draft_date"]
            for msg in msgs:
                raw_dt = msg.get("sentDateTime")
                if not raw_dt:
                    continue
                sent_date = datetime.fromisoformat(raw_dt.replace("Z", "+00:00")).date()
                if sent_date >= draft_date:
                    confirmed[email] = touch_info
                    break
            if email in confirmed:
                break

    return confirmed


def find_replies(token, lead_emails):
    """
    Search inbox for messages from lead addresses.
    Returns a set of email addresses (lowercase) that have replied.
    """
    replied  = set()
    headers  = {"Authorization": f"Bearer {token}"}
    email_list = list(lead_emails)
    chunk_size = 15

    for i in range(0, len(email_list), chunk_size):
        chunk        = email_list[i : i + chunk_size]
        filter_parts = [f"from/emailAddress/address eq '{e}'" for e in chunk]
        filter_str   = " or ".join(filter_parts)

        url = (
            "https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages"
            f"?$filter={filter_str}&$select=from,subject&$top=100"
        )
        r = requests.get(url, headers=headers, timeout=15)
        if r.status_code != 200:
            print(f"  ✗ Graph error {r.status_code}: {r.text[:200]}")
            continue

        for msg in r.json().get("value", []):
            sender = (
                msg.get("from", {})
                   .get("emailAddress", {})
                   .get("address", "")
                   .lower()
            )
            if sender in set(chunk):
                replied.add(sender)

    return replied


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    import argparse

    parser = argparse.ArgumentParser(
        description="Check Outlook sent/inbox to auto-track sends and responses"
    )
    parser.add_argument("--file",    required=True, help="Excel file with leads")
    parser.add_argument("--dry-run", action="store_true",
                        help="Print findings without updating Excel")
    args = parser.parse_args()

    if not Path(args.file).exists():
        print(f"✗ File not found: {args.file}")
        sys.exit(1)

    wb, ws, leads, response_col = load_leads(args.file)
    print(f"✓ Loaded {len(leads)} active leads from {args.file}")

    if not leads:
        print("No active leads — nothing to check.")
        sys.exit(0)

    token = authenticate()
    dirty = False

    # ------------------------------------------------------------------
    # 1. Check Sent Items → auto-stamp sent dates
    # ------------------------------------------------------------------
    print("\n--- Checking Sent Items ---")
    confirmed_sent = find_sent(token, leads)

    if not confirmed_sent:
        print("✓ No new sent emails detected")
    else:
        print(f"{len(confirmed_sent)} sent email(s) detected:")
        for email, touch_info in sorted(confirmed_sent.items()):
            print(f"  Touch {touch_info['touch']} sent: {email}")

        if not args.dry_run:
            today = datetime.now().date()
            for lead in leads:
                touch_info = confirmed_sent.get(lead["email"])
                if not touch_info:
                    continue
                sent_col = _ensure_col(ws, touch_info["sent_col"])
                ws.cell(row=lead["row"], column=sent_col).value = today
            dirty = True

    # ------------------------------------------------------------------
    # 2. Check Inbox → mark responses
    # ------------------------------------------------------------------
    print("\n--- Checking Inbox for Replies ---")
    all_emails = {l["email"] for l in leads}
    replied    = find_replies(token, all_emails)

    if not replied:
        print("✓ No new replies found")
    else:
        print(f"{len(replied)} new reply(s) found:")
        for e in sorted(replied):
            print(f"  {e}")

        if not args.dry_run:
            if not response_col:
                response_col = _ensure_col(ws, "Response?")
            email_to_row = {l["email"]: l["row"] for l in leads}
            for email in replied:
                row = email_to_row.get(email)
                if row:
                    ws.cell(row=row, column=response_col).value = "Y"
            dirty = True

    # ------------------------------------------------------------------
    # Save once if anything changed
    # ------------------------------------------------------------------
    if dirty:
        wb.save(args.file)
        print(f"\n✓ Excel updated: {args.file}")
    elif args.dry_run:
        print("\n[dry-run] Excel not updated")
    else:
        print("\n✓ No changes needed")


if __name__ == "__main__":
    main()
