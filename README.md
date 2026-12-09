# Engineers Shift Rota – Streamlit Dashboard

Shows who is on duty today, the rota for any date range, workload fairness, and exports
(calendar, PDF, daily e-mail, QR code). Data comes from the **Rota** sheet of the shared Excel workbook.

## Files
| File | Purpose |
|---|---|
| `app.py` | the Streamlit web app |
| `rota_core.py` | shared logic (reading the workbook, .ics, PDF, QR, e-mail) |
| `send_daily_rota.py` | script that e-mails today's rota (run by GitHub Actions) |
| `.github/workflows/daily_rota_email.yml` | schedules the daily e-mail |
| `requirements.txt`, `.streamlit/config.toml` | dependencies, theme |
| `data/Rota.xlsx` | SAMPLE rota, used only if the live link cannot be read |

## Run locally
```bash
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

## Deploy
Push everything to GitHub (keep the hidden `.streamlit` and `.github` folders), then deploy on
https://share.streamlit.io with main file `app.py`. In the app's **Settings → Secrets** add:
```toml
ROTA_URL  = "your SharePoint share link"
APP_URL   = "https://your-app.streamlit.app"      # used for QR code and the e-mail button
```

## Features
- **Today / Day view**, **Date range** (table, CSV, printable PDF with optional roster matrix page)
- **Fairness** tab: duty days, night shifts, weekend duty and longest streak per engineer, with a 0-100 balance score
  (40% duty days, 40% nights, 20% weekends; flagged when >20% and ≥1 day from team average)
- **Export & share** tab:
  - **Calendar (.ics)** per engineer or whole team; shift times are ASSUMED defaults
    (Morning 06-14, Evening 14-22, Night 22-06, General 08-16) – edit them in the app
  - **E-mail** preview and "send now" button
  - **QR code** PNG and printable poster, plus phone home-screen instructions

## Daily e-mail (automatic, 07:00 Pakistan time)
The GitHub Action runs even when the app is asleep. In your GitHub repo go to
**Settings → Secrets and variables → Actions → New repository secret** and add:

| Secret | Example |
|---|---|
| `ROTA_URL` | your SharePoint share link |
| `SMTP_HOST` | `smtp.gmail.com` |
| `SMTP_PORT` | `587` (use `465` for SSL) |
| `SMTP_USER` | `you@gmail.com` |
| `SMTP_PASSWORD` | Gmail needs an **App Password** (Google Account → Security → 2-Step Verification → App passwords) |
| `MAIL_FROM` | optional, defaults to SMTP_USER |
| `MAIL_TO` | `a@x.com, b@x.com` |
| `APP_URL` | optional, adds an "Open full rota" button |

Test it from the **Actions** tab → *Daily rota email* → **Run workflow**. The job fails (and GitHub emails you)
if the rota has no entry for today, which is your cue to extend the Excel file.
To change the time, edit the `cron` line (it is in UTC; Pakistan = UTC+5).

To also use the in-app **Send** button, add the same `SMTP_*`, `MAIL_FROM`, `MAIL_TO` to the Streamlit app's Secrets,
and set `ADMIN_PIN` so only people with the PIN can send.

## Connecting the SharePoint file
The file is downloaded using the share link with `download=1`, so it must be **"Anyone with the link can view"**.
If that is blocked, upload the .xlsx in the app sidebar, or host the file somewhere with a direct-download link.
The data refreshes every 5 minutes, or press **Refresh data**.

## Sheet format expected
Sheet `Rota`; header row has `Date` in column A and engineer names from column C (optionally a `Coverage` column after).
One row per date, one code per engineer: `M` Morning, `E` Evening, `N` Night, `G` General, `R` Rest, `L` On Leave.
Timezone is Asia/Karachi (set `ROTA_TZ` to change).
