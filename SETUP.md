# Summit Logistics Outbound Automation — Setup Guide

## Prerequisites

- Python 3.9+ installed and on your PATH
- Microsoft 365 account with access to Outlook
- Admin access to register an Azure app (one-time)

---

## 1. Install Python Dependencies

Open a terminal in the `summit-logistics-automation-master` folder and run:

```bash
pip install -r requirements.txt
```

---

## 2. Register an Azure App (One-Time)

This gives the scripts permission to read and create Outlook emails on your behalf.

1. Go to [portal.azure.com](https://portal.azure.com) and sign in with your Microsoft 365 account
2. Search for **App registrations** → click **New registration**
3. Fill in:
   - **Name:** `Summit Logistics Automation` (or anything you like)
   - **Supported account types:** *Accounts in this organizational directory only*
   - **Redirect URI:** Select **Public client/native** → enter `http://localhost`
4. Click **Register**
5. On the app overview page, copy:
   - **Application (client) ID** → this is your `CLIENT_ID`
   - **Directory (tenant) ID** → this is your `TENANT_ID`

### Grant API Permissions

6. In the left sidebar click **API permissions** → **Add a permission** → **Microsoft Graph** → **Delegated permissions**
7. Search for and add:
   - `Mail.ReadWrite` — needed to create Outlook drafts
   - `Mail.Read` — needed to check inbox for replies
8. Click **Add permissions**
9. Click **Grant admin consent for [your org]** → confirm

> If you don't have admin rights to grant consent, ask your IT admin to approve the permissions for this app registration.

---

## 3. Create the .env File

In the `summit-logistics-automation-master` folder, create a file named `.env`:

```
TENANT_ID=paste-your-tenant-id-here
CLIENT_ID=paste-your-client-id-here
```

---

## 4. First-Time Authentication

Each script that talks to Outlook (the draft generator and response checker) will open a browser window the first time it runs. Sign in with your Microsoft 365 account when prompted.

**Run this once to cache your credentials:**

```bash
python response_checker.py --file ../summit_leadsheet.xlsx --dry-run
```

A browser window will open → sign in → close it. The script will save a `.token_cache.json` file. All future runs (including the scheduled task) will use this cache silently.

> Keep `.token_cache.json` in the same folder as the scripts. Do not share or commit this file — it contains your auth token.

---

## 5. Verify the Setup

**Check that the leads file loads and templates parse correctly:**

```bash
# See lead status
python touch_scheduler.py --file ../summit_leadsheet.xlsx --action status

# Preview a Touch 1 email (no Outlook connection needed)
python outlook_draft_generator.py \
  --file ../summit_leadsheet.xlsx \
  --templates ../templates_SummitLogistics_outbound.docx \
  --touch 1 --dry-run

# Check inbox for existing replies (dry run — won't change Excel)
python response_checker.py --file ../summit_leadsheet.xlsx --dry-run
```

---

## 6. Set Up the Windows Scheduled Task

This registers a task that automatically checks the inbox every 2 hours between 8am–6pm, Monday–Friday.

1. Open **PowerShell as Administrator** (right-click PowerShell → *Run as administrator*)
2. Navigate to the scripts folder:
   ```powershell
   cd "C:\path\to\summit-logistics-automation-master"
   ```
3. Run the setup script:
   ```powershell
   .\setup_scheduled_task.ps1
   ```
4. Confirm it was created:
   ```powershell
   Get-ScheduledTask -TaskName "SummitResponseChecker"
   ```

**To test it runs correctly:**
```powershell
Start-ScheduledTask -TaskName "SummitResponseChecker"
```
Then check the log:
```powershell
Get-Content response_checker.log
```

**To view or edit the task visually:** open `taskschd.msc` (Task Scheduler).

> The task runs under your Windows user account. Your machine must be on and logged in for the task to fire. If the machine is asleep at a scheduled time, Windows will run the task when it wakes up (the `StartWhenAvailable` setting handles this).

---

## 7. Daily Workflow (After Setup)

The scheduled task handles two things automatically every 2 hours:
- Detects when drafted emails have been sent (stamps the sent date in Excel)
- Detects replies from leads (marks `Response? = Y` in Excel)

The only manual steps are drafting and actually sending from Outlook:

| Step | Command |
|---|---|
| Preview emails | `python outlook_draft_generator.py --file ... --templates ... --touch 1 --dry-run` |
| Create Outlook drafts | `python outlook_draft_generator.py --file ... --templates ... --touch 1` |
| *(Go to Outlook and send the drafts)* | — |
| Check what's due next | `python touch_scheduler.py --file ... --action schedule` |

> Draft dates are stamped automatically when `outlook_draft_generator.py` creates each draft. Sent dates and responses are detected automatically by the scheduled task — no manual tracking needed.

---

#8 BACKFILL TO ENSURE YOU HAVE ALL EMAILS ALREADY SENT ACCOUNTED FOR, AND TRACKED RESPONSES

---

## Troubleshooting

**`CLIENT_ID missing from .env`** — Check that `.env` exists in the scripts folder and has the right variable names (no spaces around `=`).

**Browser login keeps re-appearing** — The token cache (`token_cache.json`) is missing or was deleted. Run the dry-run command in Step 4 again to re-authenticate.

**`Sheet 'Lead Sheet' not found`** — The Excel file must have a tab named exactly `Lead Sheet` (case-sensitive).

**Scheduled task runs but log shows errors** — Open `response_checker.log` and check the error. The most common cause is a wrong file path in `setup_scheduled_task.ps1` — verify the paths to `summit_leadsheet.xlsx` and the scripts folder match your actual directory structure.

**Graph API 403 error** — Admin consent for the API permissions wasn't granted. Go back to Step 2 → API permissions and grant consent.
