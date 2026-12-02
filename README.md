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
- Send through the **Outlook desktop app** (Windows, no password; send or save as drafts), or Gmail / Google Workspace / any SMTP server under "SMTP server (advanced)" (465 = SSL, 587 = STARTTLS).

## Easy start (double-click)
**Windows**
1. Install Python 3.10+ from https://www.python.org/downloads/ (tick **"Add python.exe to PATH"**).
2. Download this repo (green **Code** button → **Download ZIP**) and unzip it.
3. Double-click **`1-Setup (Windows).bat`** once. It installs everything.
4. Every day: double-click **`2-Start (Windows).bat`**. The dashboard opens in the browser. Keep the black window open while mails are sending.

**Mac**: same steps with `1-Setup (Mac).command` and `2-Start (Mac).command` (first time: right-click → Open).

## Daily use
1. Sidebar: choose **Outlook desktop** (or enter Gmail + App Password).
2. Upload the Excel/CSV of recipients.
3. Write the subject and body (draft). Add an image or attachments if needed.
4. Send yourself a test first (a 1-row file with your own email).
5. Press **Start / Resume**. Pause or Stop any time; Start continues from the next unsent row.
6. Download the status report at the end.

## Run (manual)
```bash
python3 -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

## Sending with Outlook on Mac
1. Outlook for Mac must be in **Legacy Outlook**: menu bar **Outlook → untick "New Outlook"** (or Help → Revert to Legacy Outlook), then sign in. New Outlook for Mac cannot be scripted.
2. In the sidebar choose **Send via → Outlook desktop**. Tick **Save to Drafts only** for a first test.
3. The first time, macOS asks to let the app control "Microsoft Outlook": click **OK**.
4. On Mac the body image is sent as an attachment (with the link as text); attachments work as usual.

## Sending with Outlook (Windows, recommended for the team)
1. Use the **classic Outlook desktop app**, signed in to your work account, and keep it open. ("New Outlook" and Outlook on the web do not work with this mode.)
2. In the sidebar choose **Send via → Outlook desktop (Windows)**. No password is needed.
3. Tick **Save to Drafts only** to create one draft per recipient in Outlook › Drafts, check them, and send from Outlook. Untick it to send directly.
4. If Outlook has more than one account, type the one to send from in **From account**.
5. The first time, Outlook may ask "A program is trying to send e-mail…": click **Allow**.

Sent mails show in Outlook's **Sent Items**. Microsoft 365 allows about 10,000 recipients a day and 30 mails a minute, so keep the delay at 2–5 seconds.

## Sending account (Gmail / SMTP)
1. Use a Gmail / Google Workspace account with 2-step verification on.
2. Create an App Password: Google Account → Security → App Passwords.
3. Type the sender email and App Password in the sidebar. They stay in the browser session only and are never saved to disk.

Keep the delay at 2–5 seconds between mails. Gmail allows about 500 mails a day (Workspace about 2,000).

## Recipient file
See `sample_recipients.csv`. Only an email column is required; any other column can be used as a `{placeholder}`.

Do not commit recipient lists, reports or passwords to this repo (`.gitignore` blocks `.csv`/`.xlsx` except the sample).
