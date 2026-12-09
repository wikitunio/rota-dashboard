"""
Core (non-Streamlit) logic for the Engineers Shift Rota dashboard.

Used by both app.py (the web app) and send_daily_rota.py (the scheduled e-mail job),
so it must not import streamlit.
"""
from __future__ import annotations

import html
import io
import os
import smtplib
import ssl
import time
from datetime import date, datetime, timedelta
from datetime import time as dtime
from datetime import timezone
from email.message import EmailMessage
from urllib.parse import parse_qsl, urlencode, urlparse, urlunparse
from zoneinfo import ZoneInfo

import pandas as pd
import requests
from openpyxl import load_workbook

# --------------------------------------------------------------------------- #
# Configuration
# --------------------------------------------------------------------------- #
APP_TITLE = "Engineers Shift Rota"
SHEET_NAME = "Rota"
TZ = ZoneInfo(os.environ.get("ROTA_TZ", "Asia/Karachi"))

DEFAULT_URL = (
    "https://muet14-my.sharepoint.com/:x:/g/personal/18ch37_students_muet_edu_pk/"
    "IQDsdfS4Fv5NQZO4zbzngmEZAaio-uWQcmtlt3o6twpmkGw?e=LLLhkP"
)

# code -> (label, colour, text colour on that colour, icon)
SHIFTS = {
    "M": ("Morning", "#F2B705", "#1B2430", "🌅"),
    "E": ("Evening", "#F08A4B", "#1B2430", "🌇"),
    "N": ("Night", "#2F5597", "#FFFFFF", "🌙"),
    "G": ("General", "#4FA36A", "#FFFFFF", "🏢"),
    "R": ("Rest", "#8D99A8", "#FFFFFF", "🛌"),
    "L": ("On Leave", "#E5636B", "#FFFFFF", "✈️"),
}
DUTY = ["M", "E", "N", "G"]
OFF = ["R", "L"]
WORD_TO_CODE = {
    "MORNING": "M", "EVENING": "E", "NIGHT": "N", "GENERAL": "G",
    "REST": "R", "LEAVE": "L", "ON LEAVE": "L", "OFF": "R",
}

DEFAULT_SHIFT_TIMES = {
    "M": ("06:00", "14:00"),
    "E": ("14:00", "22:00"),
    "N": ("22:00", "06:00"),
    "G": ("08:00", "16:00"),
}
WEEKEND_DAYS = (5, 6)  # Saturday, Sunday (Monday = 0)

BROWSER_HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"),
    "Accept": ("text/html,application/xhtml+xml,application/xml;q=0.9,"
               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,*/*;q=0.8"),
    "Accept-Language": "en-US,en;q=0.9",
}


# --------------------------------------------------------------------------- #
# Download + parse
# --------------------------------------------------------------------------- #
def direct_download_url(url: str) -> str:
    """Turn a SharePoint / OneDrive share link into a direct-download link."""
    p = urlparse(url)
    host = p.netloc.lower()
    if "sharepoint.com" in host or "onedrive.live.com" in host:
        q = dict(parse_qsl(p.query, keep_blank_values=True))
        q["download"] = "1"
        return urlunparse(p._replace(query=urlencode(q)))
    return url


def download_bytes(url: str) -> bytes:
    """Download the workbook (browser-like headers, session cookies, 3 retries)."""
    last_err = None
    with requests.Session() as sess:
        sess.headers.update(BROWSER_HEADERS)
        for attempt in range(3):
            try:
                r = sess.get(direct_download_url(url), timeout=20, allow_redirects=True)
                if r.status_code in (429, 500, 502, 503, 504):
                    last_err = f"HTTP {r.status_code}"
                    time.sleep(1.0 * (attempt + 1))
                    continue
                r.raise_for_status()
                if r.content[:2] != b"PK":
                    raise ValueError(
                        "The link did not return an Excel file (it probably needs sign-in). "
                        "Set the share link to 'Anyone with the link can view'."
                    )
                return r.content
            except requests.RequestException as e:
                last_err = str(e)
                time.sleep(1.0 * (attempt + 1))
    raise RuntimeError(f"Could not download the workbook ({last_err}).")


def normalise_code(v) -> str | None:
    if v is None:
        return None
    s = str(v).strip().upper()
    if not s:
        return None
    if s in WORD_TO_CODE:
        return WORD_TO_CODE[s]
    return s if s in SHIFTS else None


def parse_rota(data: bytes) -> tuple[pd.DataFrame, list[str]]:
    wb = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    name = next((n for n in wb.sheetnames if n.strip().lower() == SHEET_NAME.lower()), None)
    if name is None:
        raise ValueError(f"Sheet '{SHEET_NAME}' not found. Sheets: {', '.join(wb.sheetnames)}")
    ws = wb[name]

    all_rows = list(ws.iter_rows(values_only=True))
    wb.close()

    hdr_idx = next(
        (idx for idx, row in enumerate(all_rows[:30])
         if row and str(row[0] or "").strip().lower() == "date"),
        None,
    )
    if hdr_idx is None:
        raise ValueError("Could not find the header row (a cell reading 'Date' in column A).")

    hdr_row = all_rows[hdr_idx]
    eng_cols: list[tuple[int, str]] = []
    for c_idx in range(2, len(hdr_row)):
        v = hdr_row[c_idx]
        if v is None or not str(v).strip():
            continue
        if str(v).strip().lower() == "coverage":
            break
        eng_cols.append((c_idx, str(v).strip()))
    if not eng_cols:
        raise ValueError("No engineer names found in the header row.")

    start = None
    if len(all_rows) > 2 and all_rows[2] and len(all_rows[2]) > 1:
        b3 = all_rows[2][1]
        if isinstance(b3, datetime):
            start = b3.date()
        elif isinstance(b3, date):
            start = b3

    rows = []
    for i, row in enumerate(all_rows[hdr_idx + 1:]):
        if not row:
            continue
        d = row[0]
        if isinstance(d, datetime):
            d = d.date()
        elif not isinstance(d, date):
            d = start + timedelta(days=i) if start else None
        if d is None:
            continue
        ts = pd.Timestamp(d)
        for c_idx, eng in eng_cols:
            if c_idx < len(row):
                code = normalise_code(row[c_idx])
                if code:
                    rows.append((ts, eng, code))

    df = pd.DataFrame(rows, columns=["date", "engineer", "code"])
    if df.empty:
        raise ValueError("The Rota sheet has no shift codes entered yet.")
    return df, [e for _, e in eng_cols]


def names_by_code(df: pd.DataFrame, day, order: dict) -> dict[str, list[str]]:
    d = df[df["date"] == pd.Timestamp(day)]
    d = d.assign(o=d["engineer"].map(order)).sort_values("o")
    return {c: d.loc[d["code"] == c, "engineer"].tolist() for c in SHIFTS}


# --------------------------------------------------------------------------- #
# Workload fairness
# --------------------------------------------------------------------------- #
def workload_stats(df: pd.DataFrame, engineers: list[str], start, end) -> pd.DataFrame:
    s, e = pd.Timestamp(start), pd.Timestamp(end)
    r = df[(df["date"] >= s) & (df["date"] <= e)]
    rows = []
    for eng in engineers:
        g = r[r["engineer"] == eng]
        if g.empty:
            continue
        cnt = g["code"].value_counts()
        duty = g[g["code"].isin(DUTY)]
        weekend = duty[duty["date"].dt.weekday.isin(WEEKEND_DAYS)]
        longest = cur = 0
        prev = None
        for d in sorted(duty["date"].unique()):
            d = pd.Timestamp(d)
            cur = cur + 1 if prev is not None and (d - prev).days == 1 else 1
            longest = max(longest, cur)
            prev = d
        rows.append({
            "Engineer": eng,
            "Duty days": int(len(duty)),
            "Morning": int(cnt.get("M", 0)),
            "Evening": int(cnt.get("E", 0)),
            "Night": int(cnt.get("N", 0)),
            "General": int(cnt.get("G", 0)),
            "Weekend duty": int(len(weekend)),
            "Longest streak": int(longest),
            "Rest": int(cnt.get("R", 0)),
            "On leave": int(cnt.get("L", 0)),
        })
    return pd.DataFrame(rows)


def balance_flags(series: pd.Series) -> list[str]:
    m = float(series.mean())
    thr = max(1.0, 0.2 * m)
    return ["high" if x > m + thr else "low" if x < m - thr else "ok" for x in series]


def balance_score(stats: pd.DataFrame) -> float | None:
    if len(stats) < 2:
        return None

    def cv(s: pd.Series) -> float:
        m = float(s.mean())
        return 0.0 if m == 0 else float(s.std(ddof=0)) / m

    spread = 0.4 * cv(stats["Duty days"]) + 0.4 * cv(stats["Night"]) + 0.2 * cv(stats["Weekend duty"])
    return max(0.0, min(100.0, 100.0 * (1.0 - spread)))


# --------------------------------------------------------------------------- #
# Calendar export (.ics)
# --------------------------------------------------------------------------- #
def _ics_escape(s: str) -> str:
    return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def _fold(line: str) -> str:
    parts, cur, curlen = [], "", 0
    for ch in line:
        n = len(ch.encode())
        if curlen + n > 75:
            parts.append(cur)
            cur, curlen = " " + ch, 1 + n
        else:
            cur += ch
            curlen += n
    parts.append(cur)
    return "\r\n".join(parts)


def _hm(s: str) -> dtime:
    h, m = s.split(":")
    return dtime(int(h), int(m))


def build_ics(df: pd.DataFrame, engineers: list[str], start, end, times: dict,
              include_off: bool = False, reminder_min: int = 0) -> bytes:
    s, e = pd.Timestamp(start), pd.Timestamp(end)
    sel = df[(df["date"] >= s) & (df["date"] <= e) & (df["engineer"].isin(engineers))]
    sel = sel.sort_values(["date", "engineer"])
    single = len(engineers) == 1
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    name = engineers[0] if single else "Team"
    out = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Engineers Shift Rota//EN", "CALSCALE:GREGORIAN",
           "METHOD:PUBLISH", f"X-WR-CALNAME:{_ics_escape(name + ' - shifts')}"]
    for r in sel.itertuples():
        label = SHIFTS[r.code][0]
        d = r.date.date()
        uid = f"{r.engineer.replace(' ', '').lower()}-{d:%Y%m%d}-{r.code}@engineers-rota"
        title = f"{label} shift" if single else f"{r.engineer}: {label}"
        if r.code in DUTY and r.code in times:
            t0, t1 = times[r.code]
            a = datetime.combine(d, _hm(t0), tzinfo=TZ)
            b = datetime.combine(d, _hm(t1), tzinfo=TZ)
            if b <= a:
                b += timedelta(days=1)
            ev = ["BEGIN:VEVENT", f"UID:{uid}", f"DTSTAMP:{stamp}",
                  f"DTSTART:{a.astimezone(timezone.utc):%Y%m%dT%H%M%SZ}",
                  f"DTEND:{b.astimezone(timezone.utc):%Y%m%dT%H%M%SZ}",
                  f"SUMMARY:{_ics_escape(title)}",
                  f"DESCRIPTION:{_ics_escape(f'{label} shift {t0}-{t1} ({TZ.key}) - {r.engineer}')}"]
            if reminder_min > 0:
                ev += ["BEGIN:VALARM", f"TRIGGER:-PT{int(reminder_min)}M", "ACTION:DISPLAY",
                       f"DESCRIPTION:{_ics_escape(title)}", "END:VALARM"]
            ev.append("END:VEVENT")
            out += ev
        elif include_off and r.code in OFF:
            nxt = d + timedelta(days=1)
            title = "Rest day" if r.code == "R" else "On leave"
            if not single:
                title = f"{r.engineer}: {title}"
            out += ["BEGIN:VEVENT", f"UID:{uid}", f"DTSTAMP:{stamp}",
                    f"DTSTART;VALUE=DATE:{d:%Y%m%d}", f"DTEND;VALUE=DATE:{nxt:%Y%m%d}",
                    f"SUMMARY:{_ics_escape(title)}", "TRANSP:TRANSPARENT", "END:VEVENT"]
    out.append("END:VCALENDAR")
    return ("\r\n".join(_fold(x) for x in out) + "\r\n").encode("utf-8")


# --------------------------------------------------------------------------- #
# E-mail builders (Daily Team Rota & Personal Engineer Schedule)
# --------------------------------------------------------------------------- #
def build_email(df: pd.DataFrame, engineers: list[str], day, app_url: str | None = None):
    """Return (subject, plain_text, html) for the daily team duty rota."""
    order = {e: i for i, e in enumerate(engineers)}
    day = pd.Timestamp(day)
    today_n = names_by_code(df, day, order)
    tomorrow = day + pd.Timedelta(days=1)
    tom_n = names_by_code(df, tomorrow, order)
    has_tom = any(tom_n[c] for c in SHIFTS)
    nice = f"{day:%A, %d %B %Y}"
    subject = f"Duty Rota - {day:%a %d %b %Y}"
    gaps = [SHIFTS[c][0] for c in ("M", "E", "N") if not today_n[c]]

    lines = [f"{APP_TITLE} - {nice}", ""]
    for c in SHIFTS:
        lines.append(f"{SHIFTS[c][0]:<9}: " + (", ".join(today_n[c]) or ("NOT ASSIGNED" if c in "MEN" else "-")))
    if gaps:
        lines += ["", "WARNING - no one assigned: " + ", ".join(gaps)]
    if has_tom:
        lines += ["", f"Tomorrow ({tomorrow:%a %d %b}):"]
        lines += [f"  {SHIFTS[c][0]}: " + (", ".join(tom_n[c]) or "-") for c in DUTY]
    if app_url:
        lines += ["", f"Full rota: {app_url}"]
    text = "\n".join(lines)

    rows = ""
    for c in SHIFTS:
        lab, col, fg, _ = SHIFTS[c]
        n = today_n[c]
        if n:
            cell = "<br>".join(f'<span style="font-weight:600">{html.escape(x)}</span>' for x in n)
        elif c in "MEN":
            cell = '<span style="color:#B3261E;font-weight:700">Not assigned</span>'
        else:
            cell = '<span style="color:#8a94a0">-</span>'
        rows += (f'<tr><td style="background:{col};color:{fg};font-weight:700;padding:10px 14px;width:110px;'
                 f'border-bottom:2px solid #fff">{lab}</td>'
                 f'<td style="padding:10px 14px;border-bottom:1px solid #e8ecf2;font-size:14px;color:#1B2430">{cell}</td></tr>')
    warn = ""
    if gaps:
        warn = ('<div style="background:#FDECEA;color:#B3261E;padding:10px 14px;border-radius:8px;margin:12px 0;'
                f'font-weight:600">No one assigned: {", ".join(gaps)}</div>')
    tom_html = ""
    if has_tom:
        items = "".join(f'<div style="margin:2px 0"><b>{SHIFTS[c][0]}:</b> {html.escape(", ".join(tom_n[c]) or "-")}</div>'
                        for c in DUTY)
        tom_html = (f'<div style="margin-top:16px;padding:12px 14px;background:#F4F6FA;border-radius:8px;'
                    f'font-size:13px;color:#33404d"><div style="font-weight:700;margin-bottom:4px">'
                    f'Tomorrow ({tomorrow:%a %d %b})</div>{items}</div>')
    link = (f'<p style="margin:16px 0 0"><a href="{html.escape(app_url)}" style="background:#1F3864;color:#fff;'
            f'padding:10px 18px;border-radius:8px;text-decoration:none;font-weight:600">Open full rota</a></p>'
            if app_url else "")
    body = (f'<div style="font-family:Arial,Helvetica,sans-serif;max-width:560px;margin:auto;background:#fff;'
            f'border:1px solid #e1e6ee;border-radius:12px;overflow:hidden">'
            f'<div style="background:#1F3864;color:#fff;padding:16px 20px"><div style="font-size:18px;font-weight:700">'
            f'{APP_TITLE}</div><div style="opacity:.85;font-size:13px;margin-top:2px">{nice}</div></div>'
            f'<div style="padding:16px 20px">{warn}<table cellspacing="0" cellpadding="0" style="width:100%;'
            f'border-collapse:collapse">{rows}</table>{tom_html}{link}</div></div>')
    return subject, text, body


def build_personal_email(df: pd.DataFrame, engineer: str, start_day, days: int = 7, app_url: str | None = None):
    """Return (subject, plain_text, html) for a specific engineer's upcoming schedule."""
    s = pd.Timestamp(start_day)
    e = s + pd.Timedelta(days=days - 1)
    sub_df = df[(df["engineer"] == engineer) & (df["date"] >= s) & (df["date"] <= e)].sort_values("date")

    subject = f"Your Shift Schedule ({s:%d %b} - {e:%d %b %Y}) - {engineer}"
    lines = [f"Hi {engineer},", "", f"Here is your shift rota from {s:%d %b %Y} to {e:%d %b %Y}:", ""]
    rows_html = ""
    for r in sub_df.itertuples():
        lab, col, fg, _ = SHIFTS[r.code]
        t_str = f" ({DEFAULT_SHIFT_TIMES[r.code][0]} - {DEFAULT_SHIFT_TIMES[r.code][1]})" if r.code in DEFAULT_SHIFT_TIMES else ""
        lines.append(f"  {r.date:%a %d %b %Y}: {lab}{t_str}")
        rows_html += (
            f'<tr><td style="padding:9px 12px;border-bottom:1px solid #e8ecf2;font-weight:600;color:#1B2430">{r.date:%a, %d %b %Y}</td>'
            f'<td style="padding:9px 12px;border-bottom:1px solid #e8ecf2">'
            f'<span style="background:{col};color:{fg};padding:4px 10px;border-radius:6px;font-weight:700;font-size:12px">{lab}</span>'
            f'<span style="color:#5b6775;font-size:12px;margin-left:8px">{t_str.strip()}</span></td></tr>'
        )
    if sub_df.empty:
        lines.append("  No shifts scheduled in this window.")
        rows_html = '<tr><td colspan="2" style="padding:12px;color:#5b6775">No shifts scheduled in this window.</td></tr>'

    if app_url:
        lines += ["", f"View live dashboard: {app_url}"]
    link = (f'<p style="margin:16px 0 0"><a href="{html.escape(app_url)}" style="background:#1F3864;color:#fff;'
            f'padding:10px 18px;border-radius:8px;text-decoration:none;font-weight:600">Open Live Rota</a></p>'
            if app_url else "")
    body = (f'<div style="font-family:Arial,Helvetica,sans-serif;max-width:540px;margin:auto;background:#fff;'
            f'border:1px solid #e1e6ee;border-radius:12px;overflow:hidden">'
            f'<div style="background:#1F3864;color:#fff;padding:16px 20px"><div style="font-size:18px;font-weight:700">'
            f'Shift Schedule · {html.escape(engineer)}</div><div style="opacity:.85;font-size:13px;margin-top:2px">'
            f'{s:%d %b %Y} – {e:%d %b %Y}</div></div>'
            f'<div style="padding:16px 20px"><table cellspacing="0" cellpadding="0" style="width:100%;'
            f'border-collapse:collapse">{rows_html}</table>{link}</div></div>')
    return subject, "\n".join(lines), body


def send_email(cfg: dict, recipients: list[str], subject: str, text: str, html_body: str) -> None:
    """Send email via SMTP (supports Gmail App Password on smtp.gmail.com:587/465)."""
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = cfg.get("sender") or cfg["user"]
    msg["To"] = ", ".join(recipients)
    msg.set_content(text)
    msg.add_alternative(html_body, subtype="html")
    host = cfg.get("host") or "smtp.gmail.com"
    port = int(cfg.get("port") or 587)
    ctx = ssl.create_default_context()
    if port == 465:
        with smtplib.SMTP_SSL(host, port, context=ctx, timeout=25) as s:
            s.login(cfg["user"], cfg["password"])
            s.send_message(msg)
    else:
        with smtplib.SMTP(host, port, timeout=25) as s:
            s.starttls(context=ctx)
            s.login(cfg["user"], cfg["password"])
            s.send_message(msg)
