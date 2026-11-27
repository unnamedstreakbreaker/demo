# Mail Scheduler

Load a CSV/Excel file, pick a mail template, and send now or schedule Outlook mails —
DM in **To**, the person in **CC**. Sends through the Outlook desktop app already signed
in on your Windows laptop (no SMTP password or Azure app needed).

## Files

| File | What it is |
|---|---|
| `mailer_app.py` | Desktop UI (Tkinter): choose file, choose/edit/save templates, send now or schedule, preview, log |
| `csv_mailer.py` | Command-line version (also used by the UI for reading files) |
| `CsvMailer.bas` | Excel VBA macro alternative — no Python needed |
| `sample_mail_list.csv` | Sample input |
| `web-mock/index.html` | Clickable browser mock of the UI (simulated, sends nothing) |

## Setup (Windows)

```
pip install pywin32 openpyxl
python mailer_app.py
```

CLI:

```
python csv_mailer.py sample_mail_list.csv --dry-run   # print only
python csv_mailer.py sample_mail_list.csv             # open each mail for review
python csv_mailer.py sample_mail_list.csv --send      # send / schedule
```

## Input columns

| Column | Required | Notes |
|---|---|---|
| `DMEmail` | yes | To address |
| `CCEmail` | no | CC address, `;` for many |
| `SendTime` | no | e.g. `2026-11-28 09:30`; blank = now, future = scheduled |
| anything else | no | use in templates as `{ColumnName}` |

Scheduled mails wait in the Outbox (Outlook `DeferredDeliveryTime`). On Exchange /
Microsoft 365 accounts they are released by the server even if Outlook is closed.
