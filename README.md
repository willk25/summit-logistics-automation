# Summit Logistics - Outbound Email System

## Files

| File | Purpose |
|---|---|
| `templates_SummitLogistics.docx` | Email templates — edit in Word |
| `summit_outbound_wk_X.xlsx` | Lead tracking — all dates, responses, statuses |
| `touch_scheduler.py` | Track draft/sent dates; see what's ready for next touch |
| `outlook_draft_generator.py` | Create Outlook drafts from leads + templates |
| `.env` | Microsoft credentials (TENANT_ID, CLIENT_ID) |

---

## Setup

```bash
pip install -r requirements.txt
```

Create a `.env` file:
```
TENANT_ID=your-tenant-id
CLIENT_ID=your-client-id
```

---

## Workflow

### 1. Mark Touch 1 drafted
Run after pulling the leads into the Excel and before sending:
```bash
python3 touch_scheduler.py --file leads.xlsx --action draft --touch 1
```

### 2. Preview emails (dry run)
```bash
python3 outlook_draft_generator.py \
  --file leads.xlsx \
  --templates templates_SummitLogistics.docx \
  --touch 1 --dry-run
```

### 3. Create Outlook drafts
```bash
python3 outlook_draft_generator.py \
  --file leads.xlsx \
  --templates templates_SummitLogistics.docx \
  --touch 1
```
Opens a browser login once, then creates drafts silently. Review and send from Outlook.

### 4. Mark emails as sent
```bash
python3 touch_scheduler.py --file leads.xlsx --action sent \
  --emails email1@co.com,email2@co.com
```

### 5. Mark a lead as responded
```bash
python3 touch_scheduler.py --file leads.xlsx --action respond \
  --emails email@co.com
```

### 6. See what's ready for next touch
```bash
python3 touch_scheduler.py --file leads.xlsx --action schedule
```

### 7. Repeat for Touch 2, 3, 4
Same flow — the scheduler auto-calculates when each follow-up is due:
- Sent Monday → draft Friday (4 days)
- Any other day → draft 6 days later

---

## Scheduling Rules
- Stops after 4 touches per lead
- Stops automatically if lead responds (Response? = Y in Excel)
- Monday sends → follow-up drafted Friday; all others → 6 days out
