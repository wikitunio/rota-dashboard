# Engineers Shift Rota Dashboard

Lightweight, fast-loading Streamlit web dashboard for plant shift operations.

## Key Features
- **Fast Single-Page Home:** Displays Today's Shift Cards and the 7-Day Overview immediately without heavy chart/PDF libraries slowing down page loads.
- **Light & Dark Mode Adaptive:** Automatically adapts card backgrounds, tables, and borders to Streamlit's Light and Dark themes.
- **Bottom Navigation Tabs:** Date Range & CSV export, Full Roster Matrix, and `.ics` Calendar export sit cleanly below the home screen.
- **More Tools (also below the home screen, so the home page stays fast):**
  - **My Shifts:** pick your name, see your next shift with a countdown, your shifts for any date range, and a tip to use the `.ics` reminder.
  - **Shift Swaps:** request a swap for one day; an admin approves / rejects it, and an approved swap updates the rota everywhere.
  - **Edit Rota (admin only):** change one cell in the app. It is saved as an override — export the updated Excel to make it permanent in SharePoint.
  - **Auto-Generate:** builds a fair rotating rota (M → E → N → G → Rest → Rest, different offset per engineer) for 7 / 14 / 28 / 56 days. Download as Excel / CSV, or preview it in the dashboard.
  - **Weekly PDF:** one-page **A4 landscape** weekly rota for the notice board, with the Agritech logo at the top, a proper table with grid lines, shift timings in the header, and one engineer name per line in each cell. Built with reportlab, imported only when you click Download — the home page never loads it. A printable HTML version is also available.
  - **Coverage:** checks any date range for uncovered Morning / Evening / Night shifts and for 3+ nights in a row. The home page also shows a small alert if any of the next 7 days has a gap.
- **Staying lightweight:** the only new dependency is reportlab, used for the weekly PDF only and imported lazily — it is not loaded on the home page. All the new tools live below the home screen — Today's Shift Cards and the 7-Day Overview still load first, exactly as before.
- **Hidden Admin Panel (`·` button in bottom-right or `?admin=1`):**
  - **Workload Fairness:** Balance score and shift distribution metrics.
  - **Instant Gmail Dispatch:** Enter your Gmail credentials (or store in `.streamlit/secrets.toml`), select an engineer or enter an email, and send schedules in one click.
  - **Email types:** Full Week Team Rota (Mon–Sun), **Custom Date Range Team Rota** (pick any start/end date, up to 31 days), Individual Engineer Schedule (pick any date range), and Full Daily Team Rota.
  - **Professional emails:** Every email now opens *"Dear Shift Engineers, please find below the rota from [start date] to [end date]"* (or *"Dear [Name], please find below your rota from … to …"* for individual schedules), with a highlighted greeting box, an at-a-glance summary strip (days covered / duty assignments / uncovered shifts), coloured shift-timing pills, and a teal "Open Live Shift Dashboard" button. Footer reads *"Sent automatically by Shift Rota System"*.

## Engineer emails

Team rota emails go to all six engineers by default; individual schedules use the matching address:

| Engineer | Email |
| --- | --- |
| Waqar Ahmed | ahmed.waqar@pafl.com.pk |
| Muhammad Aaliyan | muhammad.aaliyan@pafl.com.pk |
| Hammad Ahmad | hammad.ahmad@pafl.com.pk |
| Noor Khan | noor.khan@pafl.com.pk |
| Azaam Azfar | azaam.azfar@pafl.com.pk |
| Ihsaan Iqbal | ihsaan.iqbal@pafl.com.pk |

## Keep the app awake

Streamlit Community Cloud sleeps an app after a period with no visitors. The workflow `.github/workflows/keep_streamlit_awake.yml` pings the live app every 6 hours (4 times a day) so it stays warm.

One-time setup in GitHub:

1. Go to the repo → **Settings → Secrets and variables → Actions → New repository secret**.
2. Name: `APP_URL` — Value: your full Streamlit URL, e.g. `https://engineers-shift-rota.streamlit.app`
3. Go to **Actions → "Keep Streamlit app awake" → Run workflow** to test it once.

Note: the ping keeps the app warm, but Streamlit can still restart the app occasionally (e.g. after a deploy or platform maintenance) — the first load after that may take a few seconds while it wakes.

## Configuration (`.streamlit/secrets.toml`)
```toml
ROTA_URL = "https://..."
ADMIN_PIN = "your_secret_pin"
SMTP_USER = "ahmed.waqar@agritech.com.pk"
SMTP_PASSWORD = "your_16_char_gmail_app_password"
APP_URL = "https://your-app.streamlit.app"
```

<div align="center">Created by <a href="https://www.linkedin.com/in/wikitunio"><strong>Waqar Ahmed Tunio</strong></a> (<a href="mailto:ahmed.waqar@agritech.com.pk">ahmed.waqar@agritech.com.pk</a>)</div>
