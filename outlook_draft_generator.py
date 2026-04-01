#!/usr/bin/env python3
"""
Summit Logistics - Outlook Draft Generator

Reads leads from the Excel 'Lead Sheet' and templates from templates_SummitLogistics.docx,
then creates personalized draft emails in Outlook via Microsoft Graph.

Setup:
    pip install openpyxl requests msal python-dotenv python-docx
    Add TENANT_ID and CLIENT_ID to a .env file (no client secret needed —
    uses interactive browser login).

Usage:
    python3 outlook_draft_generator.py --file leads.xlsx --templates templates_SummitLogistics.docx --touch 1
    python3 outlook_draft_generator.py --file leads.xlsx --templates templates_SummitLogistics.docx --touch 2 --limit 50
    python3 outlook_draft_generator.py --file leads.xlsx --templates templates_SummitLogistics.docx --touch 1 --dry-run
"""

import os
import sys
import openpyxl
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta
from pathlib import Path
import requests
from msal import PublicClientApplication
from dotenv import load_dotenv

load_dotenv()

LEAD_SHEET = "Lead Sheet"
SCOPES     = ["Mail.ReadWrite"]

# Maps touch number → (draft col header, sent col header) in Lead Sheet
TOUCH_COLUMNS = {
    1: ("Draft Date (First Touch)",   "Sent Date (First Touch)"),
    2: ("Draft Date (2nd Touch)",     "Sent Date (Second Touch)"),
    3: ("Draft Date (Third Touch)",   "Sent Date (Third Touch)"),
    4: ("Draft Date (Fourth Touch)",  "Sent Date (Fourth Touch)"),
}

TOUCH_LABELS = {
    1: "First Touch:",
    2: "Second Touch:",
    3: "Third Touch:",
    4: "Fourth Touch:",
}


# ---------------------------------------------------------------------------
# Template loading from docx
# ---------------------------------------------------------------------------


def _parse_docx_properly(docx_path):
    """
    Parse templates_SummitLogistics.docx.

    Structure in the docx:
      - Category names  → Heading 1 style
      - Subject:        → bold Normal
      - First Touch:    → bold Normal  (and Second/Third/Fourth)
      - Body lines      → regular Normal
    """
    try:
        from docx import Document
    except ImportError:
        print("✗ python-docx not installed. Run: pip install python-docx")
        sys.exit(1)

    doc = Document(docx_path)
    templates = {}
    cat       = None
    touch_key = None
    buf       = []

    TOUCH_MAP = {
        "first touch:":  "touch_1",
        "second touch:": "touch_2",
        "third touch:":  "touch_3",
        "fourth touch:": "touch_4",
    }

    def flush():
        if cat and touch_key and buf:
            text = "\n".join(buf).rstrip()
            if text:
                templates[cat][touch_key] = text
        buf.clear()

    for para in doc.paragraphs:
        text  = para.text.strip()
        lower = text.lower()

        if not text:
            continue

        # New category — Heading 1
        if para.style.name.startswith("Heading"):
            flush()
            cat       = text
            touch_key = None
            templates[cat] = {}
            continue

        # Subject line
        if lower.startswith("subject:"):
            flush()
            touch_key = "subject"
            buf.append(text[len("subject:"):].strip())
            continue

        # Touch header (bold lines like "First Touch:")
        matched = next((k for l, k in TOUCH_MAP.items() if lower.startswith(l)), None)
        if matched:
            flush()
            touch_key = matched
            continue

        # Body text
        if cat and touch_key:
            buf.append(text)

    flush()
    return templates


# ---------------------------------------------------------------------------
# Excel helpers
# ---------------------------------------------------------------------------

def col_index(ws, name):
    for c in range(1, ws.max_column + 1):
        h = ws.cell(row=1, column=c).value
        if h and str(h).strip().lower() == name.strip().lower():
            return c
    return None


def _ensure_col(ws, name):
    idx = col_index(ws, name)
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


def _next_draft_date(sent_date):
    """Monday sent → Friday draft (4 days). Any other day → 6 days."""
    d = sent_date if isinstance(sent_date, datetime) else datetime.combine(sent_date, datetime.min.time())
    days = 4 if d.weekday() == 0 else 6
    return (d + timedelta(days=days)).date()


def load_leads(wb, touch_number):
    """
    Return leads eligible for drafting at this touch number.
    - Touch 1: all leads without a sent date for touch 1 (draft date optional).
    - Touch 2-4: leads where previous touch was sent and the follow-up date is due,
                 and this touch has no sent date yet.
    Each lead includes a 'needs_draft_stamp' flag and 'draft_col' so the caller
    can stamp the draft date after successfully creating the Outlook draft.
    """
    ws    = wb[LEAD_SHEET]
    today = datetime.now().date()

    fn_col = col_index(ws, "First Name")
    ln_col = col_index(ws, "Last Name")
    em_col = col_index(ws, "Email")
    co_col = col_index(ws, "Company")
    in_col = col_index(ws, "Industry")
    tc_col = col_index(ws, "Template Category")
    rp_col = col_index(ws, "Response?")

    draft_col_name, sent_col_name = TOUCH_COLUMNS[touch_number]
    sn_col = col_index(ws, sent_col_name)

    if touch_number > 1:
        prev_draft_col_name, prev_sent_col_name = TOUCH_COLUMNS[touch_number - 1]
        prev_sn_col = col_index(ws, prev_sent_col_name)
        if not prev_sn_col:
            print(f"⚠ No sent dates found for Touch {touch_number - 1} — nothing to draft yet")
            return []

    leads = []
    for row in range(2, ws.max_row + 1):
        email = ws.cell(row=row, column=em_col).value if em_col else None
        if not email:
            continue

        if rp_col:
            resp = ws.cell(row=row, column=rp_col).value
            if resp and str(resp).strip().upper() == "Y":
                continue

        # Skip if already sent for this touch
        has_sent = ws.cell(row=row, column=sn_col).value if sn_col else False
        if has_sent:
            continue

        # For touch 2-4: require previous touch sent and follow-up date due
        if touch_number > 1:
            prev_sent_val = ws.cell(row=row, column=prev_sn_col).value
            if not prev_sent_val:
                continue
            if today < _next_draft_date(_as_date(prev_sent_val)):
                continue

        # Check if draft date already stamped
        dr_col_idx    = col_index(ws, draft_col_name)
        has_draft     = ws.cell(row=row, column=dr_col_idx).value if dr_col_idx else None
        needs_stamp   = not has_draft

        tc_val   = ws.cell(row=row, column=tc_col).value if tc_col else None
        category = str(tc_val).strip() if tc_val else "General"

        leads.append({
            "first_name":        ws.cell(row=row, column=fn_col).value if fn_col else "",
            "last_name":         ws.cell(row=row, column=ln_col).value if ln_col else "",
            "email":             str(email).strip(),
            "company":           ws.cell(row=row, column=co_col).value if co_col else "",
            "industry":          ws.cell(row=row, column=in_col).value if in_col else "",
            "template_category": category,
            "row":               row,
            "draft_col_name":    draft_col_name,
            "needs_draft_stamp": needs_stamp,
        })

    return leads


# ---------------------------------------------------------------------------
# Email builder
# ---------------------------------------------------------------------------

def build_email(lead, touch_number, templates):
    category = lead["template_category"]
    tmpl = templates.get(category) or templates.get("General")
    if not tmpl:
        print(f"✗ No template for category '{category}'")
        return None, None

    touch_key = f"touch_{touch_number}"
    body = tmpl.get(touch_key, "")
    if not body:
        print(f"✗ No Touch {touch_number} body for '{category}'")
        return None, None

    subject = tmpl.get("subject", "Summit Logistics - Seeking Guidance")
    first   = str(lead["first_name"] or "").strip()
    company = str(lead["company"] or "").strip()

    body    = body.replace("(First name)", first).replace("(first name)", first)
    body    = body.replace("(business name)", company).replace("(Business name)", company)
    subject = subject.replace("(First name)", first).replace("(business name)", company)

    return subject, body


# ---------------------------------------------------------------------------
# Outlook / Graph API
# ---------------------------------------------------------------------------

def authenticate():
    tenant = os.getenv("TENANT_ID", "common")
    client = os.getenv("CLIENT_ID")
    if not client:
        print("✗ CLIENT_ID missing from .env file")
        sys.exit(1)

    app      = PublicClientApplication(client, authority=f"https://login.microsoftonline.com/{tenant}")
    accounts = app.get_accounts()
    result   = app.acquire_token_silent(SCOPES, account=accounts[0]) if accounts else None
    if not result:
        print("Opening browser for Outlook login...")
        result = app.acquire_token_interactive(SCOPES)

    if "access_token" not in result:
        print(f"✗ Authentication failed: {result.get('error_description')}")
        sys.exit(1)

    print("✓ Authenticated")
    return result["access_token"]


def create_draft(token, to_email, subject, body):
    url     = "https://graph.microsoft.com/v1.0/me/messages"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    payload = {
        "subject": subject,
        "body":    {"contentType": "HTML", "content": body.replace("\n", "<br>")},
        "toRecipients": [{"emailAddress": {"address": to_email}}],
    }
    r = requests.post(url, headers=headers, json=payload, timeout=15)
    if r.status_code == 201:
        return r.json().get("id")
    print(f"  ✗ Graph error {r.status_code}: {r.text[:200]}")
    return None


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    import argparse

    parser = argparse.ArgumentParser(description="Create Outlook drafts from Summit leads")
    parser.add_argument("--file",      required=True, help="Excel file with leads")
    parser.add_argument("--templates", required=True, help="Path to templates_SummitLogistics.docx")
    parser.add_argument("--touch",     required=True, type=int, choices=[1, 2, 3, 4])
    parser.add_argument("--limit",     type=int, help="Max number of drafts to create")
    parser.add_argument("--dry-run",   action="store_true",
                        help="Print emails without creating Outlook drafts")
    args = parser.parse_args()

    for p in [args.file, args.templates]:
        if not Path(p).exists():
            print(f"✗ File not found: {p}")
            sys.exit(1)

    print(f"Loading templates from {args.templates}...")
    templates = _parse_docx_properly(args.templates)
    print(f"  Found {len(templates)} template categories: {', '.join(templates.keys())}")

    wb    = openpyxl.load_workbook(args.file)
    ws    = wb[LEAD_SHEET]
    leads = load_leads(wb, args.touch)

    if not leads:
        print(f"\nNo leads ready for Touch {args.touch}.")
        sys.exit(0)

    if args.limit:
        leads = leads[:args.limit]

    print(f"\n{len(leads)} leads ready for Touch {args.touch}\n")

    if args.dry_run:
        for lead in leads:
            subj, body = build_email(lead, args.touch, templates)
            stamp_note = " [draft date will be stamped]" if lead["needs_draft_stamp"] else ""
            print(f"  To:      {lead['email']}{stamp_note}")
            print(f"  Subject: {subj}")
            print(f"  Body:    {str(body)[:150].strip()}...\n")
        return

    token   = authenticate()
    today   = datetime.now().date()
    created = 0
    failed  = 0

    def _create(lead):
        subj, body = build_email(lead, args.touch, templates)
        if not subj:
            return lead, False
        draft_id = create_draft(token, lead["email"], subj, body)
        return lead, bool(draft_id)

    with ThreadPoolExecutor(max_workers=10) as executor:
        futures = {executor.submit(_create, lead): lead for lead in leads}
        for future in as_completed(futures):
            lead, ok = future.result()
            if ok:
                name = f"{lead['first_name']} {lead['last_name']}".strip()
                print(f"  ✓ {name} <{lead['email']}> — {lead['template_category']}")
                created += 1
                if lead["needs_draft_stamp"]:
                    dc = _ensure_col(ws, lead["draft_col_name"])
                    ws.cell(row=lead["row"], column=dc).value = today
            else:
                failed += 1

    if created:
        wb.save(args.file)
        print(f"\n✓ {created} drafts created in Outlook, draft dates stamped in Excel")
    else:
        print(f"\n✗ No drafts created")
    if failed:
        print(f"✗ {failed} failed")
    print("Open Outlook to review and send drafts.")


if __name__ == "__main__":
    main()
