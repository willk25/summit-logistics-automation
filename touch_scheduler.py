#!/usr/bin/env python3
"""
Summit Logistics - Touch Scheduling & Tracking

Reads the Excel file, tracks draft/sent dates, and calculates when next
touches should be drafted.

Rules:
  - Sent on Monday → draft follow-up on Friday (4 days later)
  - Sent any other day → draft 6 days later
  - Stop if lead responded (Response? = "Y")
  - Stop after 4 touches

Usage:
    python3 touch_scheduler.py --file leads.xlsx --action status
    python3 touch_scheduler.py --file leads.xlsx --action draft --touch 1
    python3 touch_scheduler.py --file leads.xlsx --action sent --emails a@b.com,c@d.com
    python3 touch_scheduler.py --file leads.xlsx --action respond --emails a@b.com
    python3 touch_scheduler.py --file leads.xlsx --action schedule
"""

import sys
import openpyxl
from datetime import datetime, timedelta
from pathlib import Path

SHEET_NAME = "Lead Sheet"

# Maps touch number → (draft column header, sent column header)
TOUCH_COLUMNS = {
    1: ("Draft Date (First Touch)",   "Sent Date (First Touch)"),
    2: ("Draft Date (2nd Touch)",     "Sent Date (Second Touch)"),
    3: ("Draft Date (Third Touch)",   "Sent Date (Third Touch)"),
    4: ("Draft Date (Fourth Touch)",  "Sent Date (Fourth Touch)"),
}


class TouchScheduler:
    def __init__(self, excel_file):
        self.file = excel_file
        self.wb = None
        self.ws = None
        self._load()

    def _load(self):
        if not Path(self.file).exists():
            print(f"✗ File not found: {self.file}")
            sys.exit(1)
        try:
            self.wb = openpyxl.load_workbook(self.file)
            self.ws = self.wb[SHEET_NAME]
            print(f"✓ Loaded {self.file}")
        except KeyError:
            print(f"✗ Sheet '{SHEET_NAME}' not found in workbook")
            sys.exit(1)
        except Exception as e:
            print(f"✗ Error loading file: {e}")
            sys.exit(1)

    def _col_index(self, name):
        """Return 1-based column index for a header name, or None."""
        for col in range(1, self.ws.max_column + 1):
            h = self.ws.cell(row=1, column=col).value
            if h and str(h).strip().lower() == name.strip().lower():
                return col
        return None

    def _ensure_col(self, name):
        """Return column index, creating the column if missing."""
        idx = self._col_index(name)
        if idx:
            return idx
        idx = self.ws.max_column + 1
        self.ws.cell(row=1, column=idx, value=name)
        return idx

    def _row_for_email(self, email):
        email_col = self._col_index("Email")
        if not email_col:
            return None
        for row in range(2, self.ws.max_row + 1):
            v = self.ws.cell(row=row, column=email_col).value
            if v and str(v).strip().lower() == email.strip().lower():
                return row
        return None

    def _as_date(self, value):
        if value is None:
            return None
        if isinstance(value, datetime):
            return value.date()
        return value

    def _next_draft_date(self, sent_date):
        """Monday sent → Friday draft (4 days). Any other day → 6 days."""
        d = sent_date if isinstance(sent_date, datetime) else datetime.combine(sent_date, datetime.min.time())
        days = 4 if d.weekday() == 0 else 6
        return (d + timedelta(days=days)).date()

    def _save(self):
        try:
            self.wb.save(self.file)
        except Exception as e:
            print(f"✗ Error saving: {e}")
            sys.exit(1)

    # -------------------------------------------------------------------------
    # Actions
    # -------------------------------------------------------------------------

    def draft_touch(self, touch_number, today=None):
        """Set draft date to today for all leads missing it at this touch."""
        if today is None:
            today = datetime.now().date()

        draft_col_name, sent_col_name = TOUCH_COLUMNS[touch_number]

        if touch_number == 1:
            draft_col = self._ensure_col(draft_col_name)
            count = 0
            for row in range(2, self.ws.max_row + 1):
                first_name = self.ws.cell(row=row, column=1).value
                if not first_name:
                    continue
                cell = self.ws.cell(row=row, column=draft_col)
                if not cell.value:
                    cell.value = today
                    count += 1
            self._save()
            print(f"✓ Drafted Touch 1 for {count} leads (date: {today})")
            return count

        # Touch 2–4: only draft if previous touch was sent and date is due
        prev_draft_col_name, prev_sent_col_name = TOUCH_COLUMNS[touch_number - 1]
        prev_sent_col = self._col_index(prev_sent_col_name)
        response_col = self._col_index("Response?")
        draft_col = self._ensure_col(draft_col_name)

        if not prev_sent_col:
            print(f"⚠ Column '{prev_sent_col_name}' not found — no Touch {touch_number-1} sent dates yet")
            return 0

        count = 0
        for row in range(2, self.ws.max_row + 1):
            first_name = self.ws.cell(row=row, column=1).value
            if not first_name:
                continue

            # Skip if responded
            if response_col:
                resp = self.ws.cell(row=row, column=response_col).value
                if resp and str(resp).strip().upper() == "Y":
                    continue

            # Skip if already drafted this touch
            if self.ws.cell(row=row, column=draft_col).value:
                continue

            # Skip if previous touch not sent
            sent_val = self.ws.cell(row=row, column=prev_sent_col).value
            if not sent_val:
                continue

            sent_date = self._as_date(sent_val)
            if today >= self._next_draft_date(sent_date):
                self.ws.cell(row=row, column=draft_col).value = today
                email = self.ws.cell(row=row, column=self._col_index("Email") or 3).value
                print(f"  ✓ Touch {touch_number} ready: {email}")
                count += 1

        self._save()
        print(f"✓ Drafted Touch {touch_number} for {count} leads")
        return count

    def mark_sent(self, emails, today=None):
        """Mark emails as sent for the most recent drafted (but unsent) touch."""
        if today is None:
            today = datetime.now().date()

        for email in emails:
            row = self._row_for_email(email)
            if not row:
                print(f"✗ Not found: {email}")
                continue

            # Find the highest touch that has a draft date but no sent date
            marked = False
            for t in [4, 3, 2, 1]:
                draft_col_name, sent_col_name = TOUCH_COLUMNS[t]
                draft_col = self._col_index(draft_col_name)
                sent_col = self._ensure_col(sent_col_name)
                if not draft_col:
                    continue
                if self.ws.cell(row=row, column=draft_col).value and \
                   not self.ws.cell(row=row, column=sent_col).value:
                    self.ws.cell(row=row, column=sent_col).value = today
                    print(f"✓ Marked Touch {t} sent: {email}")
                    marked = True
                    break

            if not marked:
                print(f"⚠ No pending unsent touch found for: {email}")

        self._save()

    def mark_response(self, emails):
        """Set Response? = Y for given emails."""
        response_col = self._ensure_col("Response?")
        for email in emails:
            row = self._row_for_email(email)
            if row:
                self.ws.cell(row=row, column=response_col).value = "Y"
                print(f"✓ Marked responded: {email}")
            else:
                print(f"✗ Not found: {email}")
        self._save()

    def show_schedule(self):
        """Show what's ready for next touch and overall status."""
        email_col = self._col_index("Email")
        response_col = self._col_index("Response?")
        today = datetime.now().date()

        print(f"\n{'='*80}")
        print(f"TOUCH SCHEDULE STATUS  ({today})")
        print(f"{'='*80}")

        ready_by_touch = {2: [], 3: [], 4: []}

        for row in range(2, self.ws.max_row + 1):
            email = self.ws.cell(row=row, column=email_col).value if email_col else None
            if not email:
                continue
            resp = self.ws.cell(row=row, column=response_col).value if response_col else None
            if resp and str(resp).strip().upper() == "Y":
                continue

            for t in [2, 3, 4]:
                prev_draft_name, prev_sent_name = TOUCH_COLUMNS[t - 1]
                draft_name, sent_name = TOUCH_COLUMNS[t]
                prev_sent_col = self._col_index(prev_sent_name)
                draft_col = self._col_index(draft_name)

                if not prev_sent_col:
                    continue
                sent_val = self.ws.cell(row=row, column=prev_sent_col).value
                if not sent_val:
                    continue

                if draft_col and self.ws.cell(row=row, column=draft_col).value:
                    continue  # already drafted

                sent_date = self._as_date(sent_val)
                due = self._next_draft_date(sent_date)
                overdue = (today - due).days

                ready_by_touch[t].append({
                    "email": email,
                    "due": due,
                    "overdue": overdue,
                })

        for t in [2, 3, 4]:
            leads = ready_by_touch[t]
            if leads:
                print(f"\nTouch {t} — {len(leads)} ready:")
                for l in sorted(leads, key=lambda x: x["due"]):
                    tag = f" (overdue {l['overdue']}d)" if l["overdue"] > 0 else " (due today)" if l["overdue"] == 0 else f" (due in {-l['overdue']}d)"
                    print(f"  {l['email']}{tag}")
            else:
                print(f"\nTouch {t}: nothing ready")

        print(f"\n{'='*80}\n")

    def show_status(self):
        """Print full lead-by-lead status."""
        email_col = self._col_index("Email")
        response_col = self._col_index("Response?")

        print(f"\n{'='*80}")
        print("LEAD STATUS")
        print(f"{'='*80}")

        for row in range(2, self.ws.max_row + 1):
            email = self.ws.cell(row=row, column=email_col).value if email_col else None
            if not email:
                continue
            resp = self.ws.cell(row=row, column=response_col).value if response_col else None
            responded = resp and str(resp).strip().upper() == "Y"

            print(f"\n{email}  {'[RESPONDED]' if responded else ''}")
            for t in [1, 2, 3, 4]:
                draft_name, sent_name = TOUCH_COLUMNS[t]
                dc = self._col_index(draft_name)
                sc = self._col_index(sent_name)
                dv = self.ws.cell(row=row, column=dc).value if dc else None
                sv = self.ws.cell(row=row, column=sc).value if sc else None

                if dv:
                    line = f"  Touch {t}: drafted {self._as_date(dv)}"
                    line += f" → sent {self._as_date(sv)}" if sv else " → not yet sent"
                    print(line)
                else:
                    print(f"  Touch {t}: —")

        print(f"\n{'='*80}\n")


def main():
    import argparse

    parser = argparse.ArgumentParser(description="Summit Logistics touch scheduler")
    parser.add_argument("--file", required=True, help="Excel file with leads")
    parser.add_argument("--action", required=True,
                        choices=["draft", "sent", "respond", "schedule", "status"])
    parser.add_argument("--touch", type=int, choices=[1, 2, 3, 4],
                        help="Touch number (required for --action draft)")
    parser.add_argument("--emails", help="Comma-separated email addresses")
    parser.add_argument("--date", help="Override today's date (YYYY-MM-DD)")
    args = parser.parse_args()

    today = None
    if args.date:
        try:
            today = datetime.strptime(args.date, "%Y-%m-%d").date()
        except ValueError:
            print("✗ Invalid date format — use YYYY-MM-DD")
            sys.exit(1)

    s = TouchScheduler(args.file)

    if args.action == "draft":
        if not args.touch:
            print("✗ --touch required for draft action")
            sys.exit(1)
        s.draft_touch(args.touch, today)

    elif args.action == "sent":
        if not args.emails:
            print("✗ --emails required")
            sys.exit(1)
        s.mark_sent([e.strip() for e in args.emails.split(",")], today)

    elif args.action == "respond":
        if not args.emails:
            print("✗ --emails required")
            sys.exit(1)
        s.mark_response([e.strip() for e in args.emails.split(",")])

    elif args.action == "schedule":
        s.show_schedule()

    elif args.action == "status":
        s.show_status()


if __name__ == "__main__":
    main()
