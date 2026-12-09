"""
Send today's duty rota by e-mail. Run by the GitHub Action (.github/workflows/daily_rota_email.yml)
or manually:  python send_daily_rota.py [--dry-run]

Environment variables:
  ROTA_URL        share link of the Excel workbook (required)
  SMTP_HOST, SMTP_PORT (587 default; 465 = SSL), SMTP_USER, SMTP_PASSWORD
  MAIL_FROM       optional, defaults to SMTP_USER
  MAIL_TO         comma-separated recipients
  APP_URL         optional, adds an "Open full rota" button
  ROTA_TZ         optional, default Asia/Karachi
"""
import os
import sys
from datetime import datetime

import pandas as pd

from rota_core import TZ, build_email, download_bytes, parse_rota, send_email


def main() -> int:
    dry = "--dry-run" in sys.argv
    url = os.environ.get("ROTA_URL", "").strip()
    if not url:
        print("ERROR: ROTA_URL is not set.")
        return 1
    df, engineers = parse_rota(download_bytes(url))
    today = pd.Timestamp(datetime.now(TZ).date())
    if df[df["date"] == today].empty:
        print(f"ERROR: the rota has no entries for {today:%d %b %Y}. Update the Excel file.")
        return 1
    subject, text, html_body = build_email(df, engineers, today, os.environ.get("APP_URL") or None)
    if dry:
        print(subject, "\n", text)
        return 0
    recipients = [x.strip() for x in os.environ.get("MAIL_TO", "").split(",") if x.strip()]
    cfg = {"host": os.environ.get("SMTP_HOST", ""), "port": os.environ.get("SMTP_PORT", "587"),
           "user": os.environ.get("SMTP_USER", ""), "password": os.environ.get("SMTP_PASSWORD", ""),
           "sender": os.environ.get("MAIL_FROM", "")}
    if not (recipients and cfg["host"] and cfg["user"] and cfg["password"]):
        print("ERROR: set SMTP_HOST, SMTP_USER, SMTP_PASSWORD and MAIL_TO.")
        return 1
    send_email(cfg, recipients, subject, text, html_body)
    print(f"Sent '{subject}' to {len(recipients)} recipient(s).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
