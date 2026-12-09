# Engineers Shift Rota Dashboard

Lightweight, fast-loading Streamlit web dashboard for plant shift operations.

## Key Features
- **Fast Single-Page Home:** Displays Today's Shift Cards and the 7-Day Overview immediately without heavy chart/PDF libraries slowing down page loads.
- **Light & Dark Mode Adaptive:** Automatically adapts card backgrounds, tables, and borders to Streamlit's Light and Dark themes.
- **Bottom Navigation Tabs:** Date Range & CSV export, Full Roster Matrix, and `.ics` Calendar export sit cleanly below the home screen.
- **Hidden Admin Panel (`·` button in bottom-right or `?admin=1`):**
  - **Workload Fairness:** Balance score and shift distribution metrics.
  - **Instant Gmail Dispatch:** Enter your Gmail credentials (or store in `.streamlit/secrets.toml`), select an engineer or enter an email, and send schedules in one click.

## Configuration (`.streamlit/secrets.toml`)
```toml
ROTA_URL = "https://..."
ADMIN_PIN = "your_secret_pin"
SMTP_USER = "ahmed.waqar@agritech.com.pk"
SMTP_PASSWORD = "your_16_char_gmail_app_password"
```

Created by **Waqar Ahmed Tunio** (ahmed.waqar@agritech.com.pk)
