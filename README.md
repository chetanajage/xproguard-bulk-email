# XProGuard Bulk Email Dashboard

A small Streamlit app that sends the same email to every address in an Excel/CSV list, one mail per recipient.

## Features
- Upload `.xlsx`, `.xls` or `.csv`; the email column is found automatically (header row optional).
- Personalise subject and body with `{ColumnName}` placeholders, e.g. `{Name}`, `{Company}`.
- Invalid addresses (e.g. `abc.@gmail.com`) are skipped and marked "Email not valid".
- Optional clickable image inside the body, plus any number of attachments.
- Start / Pause / Resume / Stop; resumes from the next unsent row.
- Live status table and a downloadable CSV report.
- Light / dark mode.
- Gmail / Google Workspace by default; any SMTP server under "SMTP server (advanced)" (465 = SSL, 587 = STARTTLS).

## Run
```bash
python3 -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

## Sending account
1. Use a Gmail / Google Workspace account with 2-step verification on.
2. Create an App Password: Google Account → Security → App Passwords.
3. Type the sender email and App Password in the sidebar. They stay in the browser session only and are never saved to disk.

Keep the delay at 2–5 seconds between mails. Gmail allows about 500 mails a day (Workspace about 2,000).

## Recipient file
See `sample_recipients.csv`. Only an email column is required; any other column can be used as a `{placeholder}`.

Do not commit recipient lists, reports or passwords to this repo (`.gitignore` blocks `.csv`/`.xlsx` except the sample).
