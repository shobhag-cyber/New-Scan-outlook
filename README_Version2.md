# New-Scan-outlook

Python project to read Outlook GoldenGate status emails, build a single summary report, save it locally, and optionally send the summary through Outlook.

## Features

- Reads Outlook mail from desktop Outlook on Windows
- Filters GoldenGate status mails by subject
- Supports:
  - OGG-PRD-ORA-running
  - OGG-PRD-PG-running
  - OGG-TST-ORA-running
  - OGG-TST-PG-running
- Parses service/process rows
- Detects stopped or abended processes
- Detects lag
- Generates a daily summary report
- Saves output to a local folder
- Optionally sends the summary back through Outlook

## Files

- `summarize_outlook.py` - main script
- `config.json` - settings
- `requirements.txt` - Python dependency
- `output/` - generated reports

## Prerequisites

- Windows
- Microsoft Outlook desktop installed and configured
- Python 3.10 or later
- VS Code
- PowerShell

## Setup in VS Code

### 1. Open the project folder

Open `New-Scan-outlook` in VS Code.

### 2. Create virtual environment

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
```

### 3. Install dependency

```powershell
pip install -r requirements.txt
```

## Configuration

Update `config.json` as needed.

Example:

```json
{
  "mailbox_name": "",
  "folder_name": "Inbox",
  "subject_keywords": [
    "OGG-PRD-ORA-running",
    "OGG-PRD-PG-running",
    "OGG-TST-ORA-running",
    "OGG-TST-PG-running"
  ],
  "hours_back": 48,
  "max_emails": 100,
  "lag_threshold_seconds": 10,
  "send_summary_email": false,
  "summary_mail_to": "your.email@company.com",
  "summary_mail_cc": "",
  "summary_subject": "OGG_ORA_PG_Mails – Summary",
  "output_dir": "output"
}
```

### Important fields

- `mailbox_name`: leave blank for default Outlook mailbox
- `folder_name`: usually `Inbox`
- `subject_keywords`: subject filters
- `hours_back`: how far back to search
- `max_emails`: max matching emails to inspect
- `lag_threshold_seconds`: threshold for minor lag
- `send_summary_email`: `true` to send summary email
- `summary_mail_to`: email recipient
- `summary_mail_cc`: optional CC
- `summary_subject`: summary mail subject
- `output_dir`: output folder name

## Run

```powershell
python summarize_outlook.py
```

## Output

The script will:
1. Read matching Outlook emails
2. Create the summary report
3. Save report in the `output` folder
4. Optionally send the summary email

## Example output

- `output/ogg_summary_20260527_193000.txt`

## Git commands to push

```powershell
git add .
git commit -m "Add Outlook GoldenGate summary project"
git push origin main
```

## Notes

- Keep `send_summary_email` as `false` for first test
- If your actual mail body format differs, regex may need small updates
- If you share one real sample mail body, the parser can be made more accurate