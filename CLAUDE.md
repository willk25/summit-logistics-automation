# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Setup

```bash
cd summit-logistics-automation-master
pip install -r requirements.txt
```

Create a `.env` file in `summit-logistics-automation-master/`:
```
TENANT_ID=your-tenant-id
CLIENT_ID=your-client-id
```

## Key Files

| File | Purpose |
|---|---|
| `summit-logistics-automation-master/touch_scheduler.py` | Tracks draft/sent dates in the Excel; calculates when next touches are due |
| `summit-logistics-automation-master/outlook_draft_generator.py` | Creates personalized Outlook drafts via Microsoft Graph API |
| `summit_leadsheet.xlsx` | Master leads file (outside the code directory) |
| `templates_SummitLogistics_outbound.docx` | Email templates (outside the code directory) |

## Common Commands

All commands run from `summit-logistics-automation-master/` and require `--file` pointing to the Excel leads sheet.

```bash
# Check what leads are ready for next touch
python3 touch_scheduler.py --file ../summit_leadsheet.xlsx --action schedule

# Full status per lead
python3 touch_scheduler.py --file ../summit_leadsheet.xlsx --action status

# Preview emails without creating Outlook drafts
python3 outlook_draft_generator.py \
  --file ../summit_leadsheet.xlsx \
  --templates ../templates_SummitLogistics_outbound.docx \
  --touch 1 --dry-run

# Create Outlook drafts (opens browser login on first run)
python3 outlook_draft_generator.py \
  --file ../summit_leadsheet.xlsx \
  --templates ../templates_SummitLogistics_outbound.docx \
  --touch 1

# Mark emails as sent
python3 touch_scheduler.py --file ../summit_leadsheet.xlsx --action sent \
  --emails email1@co.com,email2@co.com

# Mark a lead as responded (stops future touches)
python3 touch_scheduler.py --file ../summit_leadsheet.xlsx --action respond \
  --emails email@co.com
```

## Architecture

**Two-script pipeline:**

1. `touch_scheduler.py` — Pure Excel manipulation via `openpyxl`. The `TouchScheduler` class reads/writes the `Lead Sheet` tab, stamping draft and sent dates. The scheduling rule: sent on Monday → follow-up drafted Friday (4 days); any other day → 6 days later. Stops at 4 touches or when `Response? = Y`.

2. `outlook_draft_generator.py` — Reads leads from Excel + templates from the `.docx`, then posts to Microsoft Graph API (`https://graph.microsoft.com/v1.0/me/messages`). Auth uses MSAL interactive browser flow (no client secret). Templates are parsed from the `.docx` by heading style (Heading 1 = category) with bold lines as section markers (`Subject:`, `First Touch:`, etc.).

**Excel schema** (`Lead Sheet` tab): First Name, Last Name, Email, Company, Industry, Template Category, Response?, plus date columns for each touch (`Draft Date (First Touch)`, `Sent Date (First Touch)`, `Draft Date (2nd Touch)`, etc.).

**Template matching**: Each lead's `Template Category` column maps to a Heading 1 section in the `.docx`. Falls back to `"General"` if the category isn't found. Placeholders `(First name)` and `(business name)` are substituted at send time.

## Automated Response Checker

`response_checker.py` scans the Outlook inbox for replies from leads and marks `Response? = Y` in the Excel. First run opens a browser login; subsequent runs use `.token_cache.json` for headless operation.

```bash
# Manual run
python3 response_checker.py --file ../summit_leadsheet.xlsx

# Dry run (no Excel changes)
python3 response_checker.py --file ../summit_leadsheet.xlsx --dry-run
```

**Windows scheduled task** — run once as Administrator to register it (runs every 2 hours, 8am–6pm Mon–Fri):
```powershell
.\setup_scheduled_task.ps1
```
Logs to `response_checker.log` in the same directory. Manage via `taskschd.msc` or:
```powershell
Start-ScheduledTask -TaskName "SummitResponseChecker"   # run now
Unregister-ScheduledTask -TaskName "SummitResponseChecker" -Confirm:$false  # remove
```

## Scheduling Rules

- 4 touches max per lead
- Monday sends → follow-up drafted Friday; all other days → 6 days later
- Touch 2–4 only drafts when previous touch is marked sent AND the due date has passed
- `Response? = Y` stops all further touches for that lead
