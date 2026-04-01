#!/usr/bin/env python3
"""
Summit Logistics - Lead Status Checker & Backfill

Scans Outlook Sent Items and Inbox to build a complete picture of your
outreach pipeline:

  · Which leads have been emailed, and how many touches
  · Whether each lead has responded
  · What stage non-responders are at (awaiting Touch 2, 3, etc.)
  · Any leads not yet contacted at all
  · Excel gaps — sent emails detected in Outlook but not yet recorded

Optionally backfills missing sent dates into the Excel file, and
optionally exports a CSV report.

Usage:
    python3 check_lead_status.py --file ../summit_leadsheet.xlsx
    python3 check_lead_status.py --file ../summit_leadsheet.xlsx --backfill
    python3 check_lead_status.py --file ../summit_leadsheet.xlsx --csv status_report.csv
    python3 check_lead_status.py --file ../summit_leadsheet.xlsx --backfill --csv status_report.csv
"""

import os
import sys
import csv
import argparse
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
# Auth — identical pattern to response_checker.py (reuses cached token)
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


def load_all_leads(excel_file):
    """Load ALL leads — including those already marked as responded."""
    wb = openpyxl.load_workbook(excel_file)
    ws = wb[LEAD_SHEET]

    # Locate named columns
    named = {}
    for name in ["Email", "First Name", "Last Name", "Company", "Response?"]:
        named[name] = _col_index(ws, name)

    if not named["Email"]:
        print("✗ 'Email' column not found in Lead Sheet")
        sys.exit(1)

    leads = []
    for row in range(2, ws.max_row + 1):
        email = ws.cell(row=row, column=named["Email"]).value
        if not email:
            continue

        def get(col_name):
            c = named.get(col_name)
            return ws.cell(row=row, column=c).value if c else None

        # Collect all touch draft/sent dates already in Excel
        excel_touches = {}
        for t, (draft_col_name, sent_col_name) in TOUCH_COLUMNS.items():
            dc = _col_index(ws, draft_col_name)
            sc = _col_index(ws, sent_col_name)
            excel_touches[t] = {
                "draft": _as_date(ws.cell(row=row, column=dc).value) if dc else None,
                "sent":  _as_date(ws.cell(row=row, column=sc).value) if sc else None,
            }

        resp = get("Response?")
        leads.append({
            "email":         str(email).strip().lower(),
            "first_name":    str(get("First Name") or "").strip(),
            "last_name":     str(get("Last Name") or "").strip(),
            "company":       str(get("Company") or "").strip(),
            "responded":     bool(resp and str(resp).strip().upper() == "Y"),
            "excel_touches": excel_touches,
            "row":           row,
        })

    return wb, ws, leads


# ---------------------------------------------------------------------------
# Graph API — paginated scans of Sent Items and Inbox
# ---------------------------------------------------------------------------

def _graph_fetch_all(token, url):
    """Follow @odata.nextLink pages and return all messages."""
    headers  = {"Authorization": f"Bearer {token}"}
    messages = []
    while url:
        r = requests.get(url, headers=headers, timeout=20)
        if r.status_code != 200:
            print(f"  ✗ Graph error {r.status_code}: {r.text[:200]}")
            break
        data = r.json()
        messages.extend(data.get("value", []))
        url = data.get("@odata.nextLink")
    return messages


def scan_sent_items(token, email_list):
    """
    Returns {email: [sorted list of sent date objects]} for every lead
    address found in Sent Items.

    Queries in chunks of 10 to stay within URL length limits.
    Note: if you exchange non-outreach email with a lead (e.g. replies,
    admin threads), those will also appear here. The touch count inferred
    from Outlook is best-effort; use --backfill to reconcile with Excel.
    """
    results    = {}
    chunk_size = 10

    for i in range(0, len(email_list), chunk_size):
        chunk        = email_list[i : i + chunk_size]
        filter_parts = [
            f"contains(toRecipients/any(r:r/emailAddress/address), '{e}')"
            for e in chunk
        ]
        filter_str = " or ".join(filter_parts)

        url = (
            "https://graph.microsoft.com/v1.0/me/mailFolders/sentitems/messages"
            f"?$filter={filter_str}"
            f"&$select=toRecipients,sentDateTime,subject"
            f"&$top=100"
            f"&$orderby=sentDateTime asc"
        )
        messages = _graph_fetch_all(token, url)

        for msg in messages:
            sent_raw = msg.get("sentDateTime")
            if not sent_raw:
                continue
            sent_dt = datetime.fromisoformat(sent_raw.replace("Z", "+00:00"))
            for recipient in msg.get("toRecipients", []):
                addr = recipient.get("emailAddress", {}).get("address", "").lower()
                if addr in set(chunk):
                    results.setdefault(addr, []).append(sent_dt)

    # Ensure each list is sorted oldest → newest
    for email in results:
        results[email].sort()

    return results


def scan_inbox_replies(token, email_list):
    """
    Returns {email: most-recent reply datetime} for any lead who has
    sent a message to your inbox.
    """
    results    = {}
    chunk_size = 15

    for i in range(0, len(email_list), chunk_size):
        chunk        = email_list[i : i + chunk_size]
        filter_parts = [f"from/emailAddress/address eq '{e}'" for e in chunk]
        filter_str   = " or ".join(filter_parts)

        url = (
            "https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages"
            f"?$filter={filter_str}"
            f"&$select=from,subject,receivedDateTime"
            f"&$top=100"
        )
        messages = _graph_fetch_all(token, url)

        for msg in messages:
            sender = (
                msg.get("from", {})
                   .get("emailAddress", {})
                   .get("address", "")
                   .lower()
            )
            if sender in set(chunk):
                recv_raw = msg.get("receivedDateTime", "")
                recv_dt  = (
                    datetime.fromisoformat(recv_raw.replace("Z", "+00:00"))
                    if recv_raw else None
                )
                # Keep the most recent reply date
                if sender not in results or (recv_dt and recv_dt > results[sender]):
                    results[sender] = recv_dt

    return results


# ---------------------------------------------------------------------------
# Status computation — merges Excel data with Outlook data
# ---------------------------------------------------------------------------

def compute_status(lead, sent_map, reply_map):
    """
    Merge Outlook evidence with Excel records to produce a per-lead status.

    Touch count precedence:
      - Excel "Sent Date" columns are the authoritative record.
      - Outlook Sent Items provide an independent check and can fill gaps.
      - We take the higher of the two as the best-effort touch count.

    Returns a dict describing the lead's current stage.
    """
    email = lead["email"]

    # --- From Outlook ---
    outlook_sent_dts   = sent_map.get(email, [])
    outlook_sent_dates = [dt.date() for dt in outlook_sent_dts]
    # Cap at 4 (outreach sequence max) to avoid counting unrelated emails
    outlook_sent_dates = outlook_sent_dates[:4]

    # --- From Excel ---
    excel_sent_nums  = sorted([t for t, v in lead["excel_touches"].items() if v["sent"]])
    excel_sent_dates = [lead["excel_touches"][t]["sent"] for t in excel_sent_nums]

    # Best-effort authoritative count
    touches_sent = max(len(outlook_sent_dates), len(excel_sent_nums))

    # Which touches Outlook shows as sent but Excel doesn't record
    missing_in_excel = []
    for t_idx in range(len(outlook_sent_dates)):
        touch_num = t_idx + 1
        if lead["excel_touches"][touch_num]["sent"] is None:
            missing_in_excel.append(touch_num)

    # --- Responded? ---
    reply_dt   = reply_map.get(email)
    responded  = lead["responded"] or (reply_dt is not None)
    reply_date = reply_dt.date() if reply_dt else None

    # --- Stage ---
    if touches_sent == 0:
        stage_label = "Not yet contacted"
        next_touch  = 1
    elif responded:
        stage_label = f"Responded  (after {touches_sent} touch{'es' if touches_sent > 1 else ''})"
        next_touch  = None
    elif touches_sent >= 4:
        stage_label = "All 4 touches sent — no response"
        next_touch  = None
    else:
        next_touch  = touches_sent + 1
        stage_label = f"Touch {touches_sent} sent — awaiting response  →  next: Touch {next_touch}"

    # Use Outlook dates when available, fall back to Excel dates for display
    display_sent_dates = outlook_sent_dates if outlook_sent_dates else excel_sent_dates

    return {
        "email":              email,
        "name":               f"{lead['first_name']} {lead['last_name']}".strip(),
        "company":            lead["company"],
        "responded":          responded,
        "touches_sent":       touches_sent,
        "display_sent_dates": display_sent_dates,
        "outlook_sent_dates": outlook_sent_dates,
        "excel_sent_nums":    excel_sent_nums,
        "next_touch":         next_touch,
        "stage_label":        stage_label,
        "reply_date":         reply_date,
        "missing_in_excel":   missing_in_excel,
        "row":                lead["row"],
    }


# ---------------------------------------------------------------------------
# Report printing
# ---------------------------------------------------------------------------

def print_report(statuses, today):
    not_contacted = [s for s in statuses if s["touches_sent"] == 0 and not s["responded"]]
    responded     = [s for s in statuses if s["responded"]]
    in_sequence   = [s for s in statuses if s["touches_sent"] > 0
                     and not s["responded"] and s["next_touch"] is not None]
    completed     = [s for s in statuses if s["touches_sent"] >= 4 and not s["responded"]]

    print(f"\n{'='*80}")
    print(f"LEAD STATUS REPORT  —  {today}")
    print(f"{'='*80}")
    print(f"\n  Total leads:             {len(statuses)}")
    print(f"  Not yet contacted:       {len(not_contacted)}")
    print(f"  In sequence (no reply):  {len(in_sequence)}")
    print(f"  All 4 touches sent:      {len(completed)}")
    print(f"  Responded:               {len(responded)}")

    # -- In sequence --
    if in_sequence:
        print(f"\n{'─'*80}")
        print("IN SEQUENCE — No Response Yet")
        print(f"{'─'*80}")
        for next_t in [1, 2, 3, 4]:
            group = sorted(
                [s for s in in_sequence if s["next_touch"] == next_t],
                key=lambda x: x["name"] or x["email"]
            )
            if not group:
                continue
            print(f"\n  Awaiting Touch {next_t}  ({len(group)} lead{'s' if len(group) > 1 else ''}):")
            for s in group:
                name_co   = f"{s['name']} / {s['company']}" if s["company"] else s["name"] or s["email"]
                last_sent = (s["display_sent_dates"][-1].strftime("%b %d, %Y")
                             if s["display_sent_dates"] else "date unknown")
                gap_flag  = "  ⚠ not fully recorded in Excel" if s["missing_in_excel"] else ""
                print(f"    {s['email']:<42} {name_co}")
                print(f"      Last emailed: {last_sent}{gap_flag}")

    # -- Responded --
    if responded:
        print(f"\n{'─'*80}")
        print(f"RESPONDED  ({len(responded)} lead{'s' if len(responded) > 1 else ''})")
        print(f"{'─'*80}")
        for s in sorted(responded, key=lambda x: x["name"] or x["email"]):
            name_co    = f"{s['name']} / {s['company']}" if s["company"] else s["name"] or s["email"]
            reply_str  = s["reply_date"].strftime("%b %d, %Y") if s["reply_date"] else "date unknown"
            print(f"  {s['email']:<42} {name_co}")
            print(f"    Replied: {reply_str}  |  Touches sent before reply: {s['touches_sent']}")

    # -- Sequence complete, no response --
    if completed:
        print(f"\n{'─'*80}")
        print(f"SEQUENCE COMPLETE — NO RESPONSE  ({len(completed)} lead{'s' if len(completed) > 1 else ''})")
        print(f"{'─'*80}")
        for s in sorted(completed, key=lambda x: x["name"] or x["email"]):
            name_co   = f"{s['name']} / {s['company']}" if s["company"] else s["name"] or s["email"]
            last_sent = (s["display_sent_dates"][-1].strftime("%b %d, %Y")
                         if s["display_sent_dates"] else "date unknown")
            print(f"  {s['email']:<42} {name_co}")
            print(f"    Last emailed: {last_sent}")

    # -- Not yet contacted --
    if not_contacted:
        print(f"\n{'─'*80}")
        print(f"NOT YET CONTACTED  ({len(not_contacted)} lead{'s' if len(not_contacted) > 1 else ''})")
        print(f"{'─'*80}")
        for s in sorted(not_contacted, key=lambda x: x["name"] or x["email"]):
            name_co = f"{s['name']} / {s['company']}" if s["company"] else s["name"] or s["email"]
            print(f"  {s['email']:<42} {name_co}")

    # -- Excel gap warnings --
    needs_backfill = [s for s in statuses if s["missing_in_excel"]]
    if needs_backfill:
        print(f"\n{'─'*80}")
        print(f"⚠  EXCEL GAPS — {len(needs_backfill)} lead(s) have Outlook-detected sends not in Excel")
        print(f"   Run with --backfill to write these dates into the spreadsheet.")
        print(f"{'─'*80}")
        for s in sorted(needs_backfill, key=lambda x: x["email"]):
            missing_str = ", ".join(f"Touch {t}" for t in s["missing_in_excel"])
            print(f"  {s['email']:<42} missing: {missing_str}")

    print(f"\n{'='*80}\n")


# ---------------------------------------------------------------------------
# CSV export
# ---------------------------------------------------------------------------

def export_csv(statuses, csv_path):
    fieldnames = [
        "Email", "Name", "Company",
        "Responded", "Reply Date",
        "Touches Sent", "Stage", "Next Touch",
        "Touch 1 Date", "Touch 2 Date", "Touch 3 Date", "Touch 4 Date",
        "Excel Gaps",
    ]
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for s in sorted(statuses, key=lambda x: (not x["responded"], -(x["touches_sent"]), x["name"] or x["email"])):
            dates = s["display_sent_dates"]
            writer.writerow({
                "Email":        s["email"],
                "Name":         s["name"],
                "Company":      s["company"],
                "Responded":    "Y" if s["responded"] else "N",
                "Reply Date":   s["reply_date"].strftime("%Y-%m-%d") if s["reply_date"] else "",
                "Touches Sent": s["touches_sent"],
                "Stage":        s["stage_label"],
                "Next Touch":   s["next_touch"] if s["next_touch"] else "",
                "Touch 1 Date": dates[0].strftime("%Y-%m-%d") if len(dates) > 0 else "",
                "Touch 2 Date": dates[1].strftime("%Y-%m-%d") if len(dates) > 1 else "",
                "Touch 3 Date": dates[2].strftime("%Y-%m-%d") if len(dates) > 2 else "",
                "Touch 4 Date": dates[3].strftime("%Y-%m-%d") if len(dates) > 3 else "",
                "Excel Gaps":   ", ".join(f"T{t}" for t in s["missing_in_excel"]),
            })
    print(f"✓ CSV exported: {csv_path}")


# ---------------------------------------------------------------------------
# Backfill — write Outlook-detected sent dates back into Excel
# ---------------------------------------------------------------------------

def backfill_excel(wb, ws, statuses):
    """
    For any lead where Outlook shows a touch was sent but Excel has no
    sent date for it, write the Outlook sent date into the spreadsheet.

    Touch assignment is positional: the oldest sent email = Touch 1,
    second oldest = Touch 2, etc.  This is best-effort — if you sent
    any non-outreach emails to a lead those may shift the count.
    Review the backfilled dates before relying on them.
    """
    changes = 0
    for s in statuses:
        if not s["missing_in_excel"]:
            continue
        for touch_num in s["missing_in_excel"]:
            idx = touch_num - 1  # 0-based into outlook_sent_dates
            if idx >= len(s["outlook_sent_dates"]):
                continue
            _, sent_col_name = TOUCH_COLUMNS[touch_num]
            col = _ensure_col(ws, sent_col_name)
            sent_date = s["outlook_sent_dates"][idx].date()
            ws.cell(row=s["row"], column=col).value = sent_date
            print(f"  ↳ Touch {touch_num} → {s['email']}  ({sent_date})")
            changes += 1
    return changes


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description=(
            "Check which leads have been emailed, whether they've responded, "
            "and what stage they're at."
        )
    )
    parser.add_argument(
        "--file", required=True,
        help="Path to the Excel leads file (e.g. ../summit_leadsheet.xlsx)",
    )
    parser.add_argument(
        "--backfill", action="store_true",
        help="Write any missing sent dates (detected from Outlook) back into Excel",
    )
    parser.add_argument(
        "--csv", metavar="PATH",
        help="Also export the full status table to a CSV file",
    )
    args = parser.parse_args()

    excel_path = Path(args.file)
    if not excel_path.exists():
        print(f"✗ File not found: {excel_path}")
        sys.exit(1)

    # --- Load ---
    print(f"Loading leads from {excel_path}...")
    wb, ws, leads = load_all_leads(excel_path)
    print(f"✓ {len(leads)} leads loaded (including responded)")

    if not leads:
        print("No leads found — nothing to check.")
        sys.exit(0)

    # --- Auth ---
    token = authenticate()

    # --- Scan Outlook ---
    all_emails = [l["email"] for l in leads]

    print(f"\nScanning Sent Items for {len(all_emails)} lead address(es)...")
    sent_map = scan_sent_items(token, all_emails)
    print(f"✓ Sent emails found for {len(sent_map)} lead(s)")

    print(f"Scanning Inbox for replies from leads...")
    reply_map = scan_inbox_replies(token, all_emails)
    print(f"✓ Replies found from {len(reply_map)} lead(s)")

    # --- Compute status ---
    today    = datetime.now().date()
    statuses = [compute_status(lead, sent_map, reply_map) for lead in leads]

    # --- Print report ---
    print_report(statuses, today)

    # --- CSV export ---
    if args.csv:
        export_csv(statuses, args.csv)

    # --- Backfill ---
    needs_backfill = [s for s in statuses if s["missing_in_excel"]]
    if args.backfill:
        if not needs_backfill:
            print("✓ No backfill needed — Excel sent dates are up to date.")
        else:
            print(f"Backfilling {len(needs_backfill)} lead(s)...")
            changes = backfill_excel(wb, ws, statuses)
            if changes:
                wb.save(excel_path)
                print(f"✓ Excel updated with {changes} backfilled date(s): {excel_path}")
            else:
                print("✓ No changes written.")
    elif needs_backfill:
        print(f"Tip: run with --backfill to write {len(needs_backfill)} detected gap(s) into Excel.\n")


if __name__ == "__main__":
    main()
