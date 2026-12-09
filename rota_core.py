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
from email.utils import formataddr
from urllib.parse import parse_qsl, urlencode, urlparse, urlunparse
from zoneinfo import ZoneInfo

import pandas as pd
import requests
from openpyxl import load_workbook

# --------------------------------------------------------------------------- #
# Configuration
# --------------------------------------------------------------------------- #
APP_TITLE = "Engineers Shift Rota"
EMAIL_SENDER_NAME = "Shift Engineer Rota"
CREATOR_NAME = "Waqar Ahmed Tunio"
CREATOR_EMAIL = "ahmed.waqar@agritech.com.pk"
LINKEDIN_URL = "https://www.linkedin.com/in/wikitunio"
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
# Outlook-Safe, Modern HTML Email Templates
# --------------------------------------------------------------------------- #
def _greeting_html(addressee: str, intro: str) -> str:
    """Professional opening: 'Dear ..., please find below ...' in a highlighted box."""
    return (
        f'<p style="margin:0 0 10px 0;font-size:15px;color:#0F172A;line-height:1.6;">'
        f'Dear <strong>{html.escape(addressee)}</strong>,</p>'
        '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="margin:0 0 16px 0;">'
        '<tr><td style="background-color:#EFF6FA;border-left:4px solid #1B7F8C;'
        'border-radius:0 6px 6px 0;padding:13px 16px;'
        f'font-size:14px;color:#1E293B;line-height:1.6;">{intro}</td></tr></table>'
    )


def _stat_strip(items: list[tuple[str, str]]) -> str:
    """A row of small summary cards — the 'at a glance' strip under the greeting.

    Table-based so it renders in Outlook as well as Gmail.
    Each item is (big value, small label).
    """
    cells = "".join(
        '<td align="center" width="33%" style="background-color:#F8FAFC;'
        'border:1px solid #E2E8F0;border-radius:8px;padding:12px 8px;">'
        f'<div style="font-size:22px;font-weight:800;color:#1F3864;line-height:1.1;">{html.escape(value)}</div>'
        f'<div style="font-size:11px;font-weight:700;letter-spacing:0.6px;text-transform:uppercase;'
        f'color:#64748B;margin-top:4px;">{html.escape(label)}</div></td>'
        f'<td width="8" style="font-size:0;">&nbsp;</td>' if i < len(items) - 1 else
        '<td align="center" width="33%" style="background-color:#F8FAFC;'
        'border:1px solid #E2E8F0;border-radius:8px;padding:12px 8px;">'
        f'<div style="font-size:22px;font-weight:800;color:#1F3864;line-height:1.1;">{html.escape(value)}</div>'
        f'<div style="font-size:11px;font-weight:700;letter-spacing:0.6px;text-transform:uppercase;'
        f'color:#64748B;margin-top:4px;">{html.escape(label)}</div></td>'
        for i, (value, label) in enumerate(items)
    )
    return (
        '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" '
        f'style="margin:0 0 16px 0;"><tr>{cells}</tr></table>'
    )


def _closing_html() -> str:
    return (
        '<p style="margin:18px 0 0 0;font-size:14px;color:#1E293B;line-height:1.6;">'
        'Kindly plan your duties accordingly. In case of any change or swap, '
        'please inform the shift in-charge in advance.</p>'
        '<p style="margin:14px 0 0 0;font-size:14px;color:#1E293B;line-height:1.6;">'
        'Best regards,</p>'
    )


def _email_shell(title: str, subtitle: str, inner_html: str, app_url: str | None = None) -> str:
    """Wrap email content in a clean, Outlook/Gmail-compatible table layout."""
    cta_block = ""
    if app_url:
        safe_url = html.escape(app_url)
        cta_block = (
            '<tr><td style="padding:20px 28px 6px 28px;text-align:center;">'
            '<table role="presentation" cellspacing="0" cellpadding="0" border="0" align="center">'
            '<tr><td style="border-radius:6px;background-color:#1B7F8C;">'
            f'<a href="{safe_url}" target="_blank" style="display:inline-block;padding:12px 26px;'
            'font-family:Segoe UI,Arial,Helvetica,sans-serif;font-size:14px;font-weight:700;'
            'color:#ffffff;text-decoration:none;border-radius:6px;">Open Live Shift Dashboard &rarr;</a>'
            '</td></tr></table></td></tr>'
        )

    return (
        '<!DOCTYPE html><html><head><meta charset="utf-8"></head>'
        '<body style="margin:0;padding:0;background-color:#EEF2F7;font-family:Segoe UI,Arial,Helvetica,sans-serif;">'
        '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="background-color:#EEF2F7;padding:24px 12px;">'
        '<tr><td align="center">'
        '<table role="presentation" width="640" cellspacing="0" cellpadding="0" border="0" '
        'style="max-width:640px;width:100%;background-color:#ffffff;border:1px solid #D5DEE9;border-radius:10px;overflow:hidden;">'
        # Header Banner (Table-based for full Outlook desktop support)
        '<tr><td style="background-color:#1F3864;padding:22px 28px;border-bottom:4px solid #1B7F8C;">'
        '<div style="font-size:11px;font-weight:700;letter-spacing:1.2px;text-transform:uppercase;color:#8ED1DC;margin-bottom:4px;">'
        'Plant Operations &bull; Urea Unit</div>'
        f'<div style="font-size:21px;font-weight:700;color:#ffffff;line-height:1.25;">{html.escape(title)}</div>'
        f'<div style="font-size:13px;color:#D8E2F0;margin-top:5px;">{html.escape(subtitle)}</div>'
        '</td></tr>'
        # Main Body
        f'<tr><td style="padding:22px 28px 10px 28px;">{inner_html}</td></tr>'
        # Optional CTA Button
        f'{cta_block}'
        # Footer — centred, creator name hyperlinked to LinkedIn
        '<tr><td align="center" style="padding:18px 28px 22px 28px;">'
        '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="border-top:1px solid #E2E8F0;padding-top:14px;">'
        '<tr><td align="center" style="font-size:12px;color:#64748B;line-height:1.5;text-align:center;">'
        'Sent automatically by <strong style="color:#1F3864;">Shift Rota System</strong><br>'
        'Created by <a href="https://www.linkedin.com/in/wikitunio" target="_blank" '
        'style="color:#1F3864;font-weight:700;text-decoration:none;">Waqar Ahmed Tunio</a> '
        '(<a href="mailto:ahmed.waqar@agritech.com.pk" style="color:#64748B;text-decoration:none;">ahmed.waqar@agritech.com.pk</a>)'
        '</td></tr></table></td></tr>'
        '</table></td></tr></table></body></html>'
    )


def build_email(df: pd.DataFrame, engineers: list[str], day, app_url: str | None = None):
    """Return (subject, plain_text, html) for the daily team duty rota."""
    order = {e: i for i, e in enumerate(engineers)}
    day = pd.Timestamp(day)
    today_n = names_by_code(df, day, order)
    tomorrow = day + pd.Timedelta(days=1)
    tom_n = names_by_code(df, tomorrow, order)
    has_tom = any(tom_n[c] for c in SHIFTS)
    nice = f"{day:%A, %d %B %Y}"
    subject = f"Daily Duty Rota - {day:%a %d %b %Y}"
    gaps = [SHIFTS[c][0] for c in ("M", "E", "N") if not today_n[c]]

    # Plain text fallback
    lines = [
        f"Dear Shift Engineers,",
        "",
        f"Please find below the rota for {nice}.",
        "",
    ]
    for c in SHIFTS:
        lines.append(f"{SHIFTS[c][0]:<9}: " + (", ".join(today_n[c]) or ("NOT ASSIGNED" if c in "MEN" else "-")))
    if gaps:
        lines += ["", "WARNING - No one assigned: " + ", ".join(gaps)]
    if has_tom:
        lines += ["", f"Tomorrow ({tomorrow:%a %d %b}):"]
        lines += [f"  {SHIFTS[c][0]}: " + (", ".join(tom_n[c]) or "-") for c in DUTY]
    lines += [
        "",
        "Kindly plan your duties accordingly. In case of any change or swap, please inform the shift in-charge in advance.",
        "",
        "Best regards,",
    ]
    if app_url:
        lines += ["", f"Live Dashboard: {app_url}"]
    text = "\n".join(lines)

    # HTML Body
    warn_html = ""
    if gaps:
        warn_html = (
            '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="margin-bottom:16px;">'
            '<tr><td style="background-color:#FEF2F2;border-left:4px solid #DC2626;padding:11px 14px;'
            'font-size:13px;font-weight:700;color:#991B1B;border-radius:4px;">'
            f'Coverage Alert &mdash; No engineer assigned for: {html.escape(", ".join(gaps))}'
            '</td></tr></table>'
        )

    rows_html = ""
    for c in SHIFTS:
        lab, col, fg, _ = SHIFTS[c]
        t_hint = f"{DEFAULT_SHIFT_TIMES[c][0]}&ndash;{DEFAULT_SHIFT_TIMES[c][1]}" if c in DEFAULT_SHIFT_TIMES else "Off Duty"
        n = today_n[c]
        if n:
            pills = " ".join(
                f'<span style="display:inline-block;background-color:#F1F5F9;border:1px solid #CBD5E1;'
                f'color:#0F172A;font-weight:600;font-size:13px;padding:4px 10px;border-radius:5px;margin:2px 4px 2px 0;">'
                f'{html.escape(x)}</span>'
                for x in n
            )
            cell = pills
        elif c in "MEN":
            cell = '<span style="color:#DC2626;font-weight:700;font-size:13px;">Not Assigned</span>'
        else:
            cell = '<span style="color:#94A3B8;font-size:13px;">&mdash;</span>'

        rows_html += (
            '<tr>'
            f'<td width="150" style="padding:11px 14px;border-bottom:1px solid #E2E8F0;vertical-align:middle;">'
            f'<span style="display:inline-block;background-color:{col};color:{fg};font-weight:700;font-size:12px;'
            f'padding:4px 10px;border-radius:5px;min-width:74px;text-align:center;">{lab}</span>'
            f'<div style="font-size:11px;color:#64748B;margin-top:3px;">{t_hint}</div>'
            '</td>'
            f'<td style="padding:11px 14px;border-bottom:1px solid #E2E8F0;vertical-align:middle;">{cell}</td>'
            '</tr>'
        )

    table_html = (
        '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" '
        'style="border:1px solid #E2E8F0;border-radius:8px;border-collapse:collapse;">'
        '<thead><tr>'
        '<th align="left" style="background-color:#F8FAFC;color:#334155;font-size:11px;text-transform:uppercase;'
        'letter-spacing:0.6px;padding:10px 14px;border-bottom:2px solid #CBD5E1;">Shift</th>'
        '<th align="left" style="background-color:#F8FAFC;color:#334155;font-size:11px;text-transform:uppercase;'
        'letter-spacing:0.6px;padding:10px 14px;border-bottom:2px solid #CBD5E1;">Assigned Engineers</th>'
        '</tr></thead>'
        f'<tbody>{rows_html}</tbody></table>'
    )

    tom_html = ""
    if has_tom:
        tom_rows = ""
        for c in DUTY:
            names_str = html.escape(", ".join(tom_n[c])) if tom_n[c] else '<span style="color:#DC2626;">Not assigned</span>'
            tom_rows += (
                f'<tr><td style="padding:4px 0;font-size:13px;color:#475569;width:110px;"><strong>{SHIFTS[c][0]}:</strong></td>'
                f'<td style="padding:4px 0;font-size:13px;color:#0F172A;">{names_str}</td></tr>'
            )
        tom_html = (
            '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" '
            'style="margin-top:18px;background-color:#F8FAFC;border:1px solid #E2E8F0;border-radius:8px;padding:14px 16px;">'
            f'<tr><td colspan="2" style="font-size:13px;font-weight:700;color:#1F3864;padding-bottom:6px;">'
            f'Tomorrow Preview &mdash; {tomorrow:%A, %d %b %Y}</td></tr>'
            f'{tom_rows}</table>'
        )

    on_duty = sum(len(today_n[c]) for c in DUTY)
    stats_html = _stat_strip([
        (str(on_duty), "Engineers on duty"),
        (str(len(gaps)), "Uncovered shifts"),
        (str(len(engineers)), "Engineers in rota"),
    ])
    greeting = _greeting_html(
        "Shift Engineers",
        f"Please find below the rota for <strong>{html.escape(nice)}</strong>.",
    )
    body = _email_shell(
        "Daily Shift Duty Rota", nice,
        greeting + stats_html + warn_html + table_html + tom_html + _closing_html(), app_url,
    )
    return subject, text, body


def build_range_email(df: pd.DataFrame, engineers: list[str], start, end, app_url: str | None = None):
    """Return (subject, plain_text, html) for the team rota over any date range."""
    order = {e: i for i, e in enumerate(engineers)}
    monday = pd.Timestamp(start)
    sunday = pd.Timestamp(end)
    if sunday < monday:
        monday, sunday = sunday, monday
    n_days = (sunday - monday).days + 1
    if n_days > 31:
        raise ValueError("Date range is too long — please select 31 days or fewer.")
    days_list = [monday + pd.Timedelta(days=i) for i in range(n_days)]

    subject = f"Shift Rota ({monday:%d %b} - {sunday:%d %b %Y})"
    subtitle = f"{monday:%A, %d %B %Y} to {sunday:%A, %d %B %Y}"

    # Plain text fallback
    lines = [
        "Dear Shift Engineers,",
        "",
        f"Please find below the rota from {monday:%A, %d %B %Y} to {sunday:%A, %d %B %Y}.",
        "",
    ]
    for d in days_list:
        by_c = names_by_code(df, d, order)
        parts = [f"{SHIFTS[c][0]}: {', '.join(by_c[c]) or '-'}" for c in DUTY]
        lines.append(f"{d:%a %d %b}: " + " | ".join(parts))
    lines += [
        "",
        "Kindly plan your duties accordingly. In case of any change or swap, please inform the shift in-charge in advance.",
        "",
        "Best regards,",
    ]
    if app_url:
        lines += ["", f"Live Dashboard: {app_url}"]
    text = "\n".join(lines)

    # HTML Matrix Table (Days as rows, Shift categories as columns)
    header_cells = (
        '<th align="left" style="background-color:#1F3864;color:#ffffff;font-size:11px;text-transform:uppercase;'
        'letter-spacing:0.5px;padding:10px 10px;border:1px solid #1F3864;">Day / Date</th>'
    )
    for c in SHIFTS:
        lab, col, fg, _ = SHIFTS[c]
        header_cells += (
            f'<th align="center" style="background-color:{col};color:{fg};font-size:11px;text-transform:uppercase;'
            f'letter-spacing:0.4px;padding:10px 8px;border:1px solid #CBD5E1;">{lab}</th>'
        )

    body_rows = ""
    for idx, d in enumerate(days_list):
        by_c = names_by_code(df, d, order)
        row_bg = "#F8FAFC" if idx % 2 == 1 else "#FFFFFF"
        is_weekend = d.weekday() in WEEKEND_DAYS
        date_color = "#1F3864" if is_weekend else "#0F172A"

        tds = (
            f'<td style="padding:9px 10px;border:1px solid #E2E8F0;background-color:{row_bg};white-space:nowrap;">'
            f'<div style="font-weight:700;font-size:12px;color:{date_color};">{d:%a}</div>'
            f'<div style="font-size:11px;color:#64748B;">{d:%d %b}</div>'
            '</td>'
        )
        for c in SHIFTS:
            names = by_c[c]
            if names:
                cell_txt = "<br>".join(f'<span style="font-weight:600;color:#0F172A;">{html.escape(n)}</span>' for n in names)
                cell_bg = row_bg
            elif c in ("M", "E", "N"):
                cell_txt = '<span style="color:#DC2626;font-weight:700;font-size:11px;">Unassigned</span>'
                cell_bg = "#FEF2F2"
            else:
                cell_txt = '<span style="color:#94A3B8;">&mdash;</span>'
                cell_bg = row_bg
            tds += (
                f'<td align="center" style="padding:8px 7px;border:1px solid #E2E8F0;'
                f'background-color:{cell_bg};font-size:12px;line-height:1.35;">{cell_txt}</td>'
            )
        body_rows += f"<tr>{tds}</tr>"

    legend_html = (
        '<div style="margin:0 0 14px 0;font-size:12px;color:#475569;line-height:2;">'
        '<strong style="color:#1F3864;">Shift Timings:</strong> '
        '<span style="display:inline-block;background-color:#FEF3C7;border:1px solid #FDE68A;border-radius:20px;'
        'padding:2px 10px;margin:0 2px;font-weight:600;color:#92400E;">&#9728; Morning 06:00&ndash;14:00</span> '
        '<span style="display:inline-block;background-color:#FFEDD5;border:1px solid #FED7AA;border-radius:20px;'
        'padding:2px 10px;margin:0 2px;font-weight:600;color:#9A3412;">&#127747; Evening 14:00&ndash;22:00</span> '
        '<span style="display:inline-block;background-color:#DBEAFE;border:1px solid #BFDBFE;border-radius:20px;'
        'padding:2px 10px;margin:0 2px;font-weight:600;color:#1E40AF;">&#9790; Night 22:00&ndash;06:00</span> '
        '<span style="display:inline-block;background-color:#DCFCE7;border:1px solid #BBF7D0;border-radius:20px;'
        'padding:2px 10px;margin:0 2px;font-weight:600;color:#166534;">&#127970; General 08:00&ndash;16:00</span>'
        '</div>'
    )
    _rng = df[(df["date"] >= monday) & (df["date"] <= sunday)]
    _duty_count = int(_rng["code"].isin(DUTY).sum())
    _uncovered = sum(
        1 for d in days_list
        if any(names_by_code(df, d, order)[c] == [] for c in ("M", "E", "N"))
    )
    stats_html = _stat_strip([
        (str(n_days), "Days covered"),
        (str(_duty_count), "Duty assignments"),
        (str(_uncovered), "Uncovered shifts"),
    ])
    table_html = (
        '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" '
        'style="border-collapse:collapse;border:1px solid #CBD5E1;">'
        f'<thead><tr>{header_cells}</tr></thead>'
        f'<tbody>{body_rows}</tbody></table>'
    )

    greeting = _greeting_html(
        "Shift Engineers",
        f"Please find below the rota from <strong>{monday:%A, %d %B %Y}</strong> "
        f"to <strong>{sunday:%A, %d %B %Y}</strong>.",
    )
    title = "Weekly Engineers Shift Rota" if n_days == 7 else "Engineers Shift Rota"
    body = _email_shell(
        title, subtitle,
        greeting + stats_html + legend_html + table_html + _closing_html(), app_url,
    )
    return subject, text, body


def build_weekly_email(df: pd.DataFrame, engineers: list[str], week_start, app_url: str | None = None):
    """Return (subject, plain_text, html) for the full week rota (Monday to Sunday)."""
    s = pd.Timestamp(week_start)
    monday = s - pd.Timedelta(days=s.weekday())
    sunday = monday + pd.Timedelta(days=6)
    return build_range_email(df, engineers, monday, sunday, app_url)


def build_personal_email(df: pd.DataFrame, engineer: str, start_day, days: int = 7, app_url: str | None = None):
    """Return (subject, plain_text, html) for a specific engineer's schedule (default Mon-Sun week)."""
    s = pd.Timestamp(start_day)
    e = s + pd.Timedelta(days=days - 1)
    sub_df = df[(df["engineer"] == engineer) & (df["date"] >= s) & (df["date"] <= e)].sort_values("date")

    subject = f"Your Shift Schedule ({s:%d %b} - {e:%d %b %Y}) - {engineer}"
    subtitle = f"Assigned Rota for {engineer} ({s:%d %b %Y} to {e:%d %b %Y})"

    lines = [
        f"Dear {engineer},",
        "",
        f"Please find below your rota from {s:%A, %d %B %Y} to {e:%A, %d %B %Y}.",
        "",
    ]
    rows_html = ""
    for idx, r in enumerate(sub_df.itertuples()):
        lab, col, fg, _ = SHIFTS[r.code]
        t_str = f"{DEFAULT_SHIFT_TIMES[r.code][0]} - {DEFAULT_SHIFT_TIMES[r.code][1]}" if r.code in DEFAULT_SHIFT_TIMES else "Off Duty"
        lines.append(f"  {r.date:%a %d %b %Y}: {lab} ({t_str})")
        row_bg = "#F8FAFC" if idx % 2 == 1 else "#FFFFFF"
        rows_html += (
            f'<tr>'
            f'<td style="padding:10px 14px;border-bottom:1px solid #E2E8F0;background-color:{row_bg};font-weight:600;font-size:13px;color:#0F172A;">'
            f'{r.date:%A, %d %b %Y}</td>'
            f'<td style="padding:10px 14px;border-bottom:1px solid #E2E8F0;background-color:{row_bg};">'
            f'<span style="display:inline-block;background-color:{col};color:{fg};padding:4px 10px;border-radius:5px;font-weight:700;font-size:12px;">{lab}</span>'
            '</td>'
            f'<td style="padding:10px 14px;border-bottom:1px solid #E2E8F0;background-color:{row_bg};font-size:13px;color:#475569;">'
            f'{t_str}</td>'
            f'</tr>'
        )
    if sub_df.empty:
        lines.append("  No shifts scheduled in this window.")
        rows_html = '<tr><td colspan="3" style="padding:14px;color:#64748B;font-size:13px;">No shifts scheduled in this date window.</td></tr>'

    lines += [
        "",
        "Kindly plan your duties accordingly. In case of any change or swap, please inform the shift in-charge in advance.",
        "",
        "Best regards,",
    ]
    if app_url:
        lines += ["", f"View live dashboard: {app_url}"]

    intro_html = _greeting_html(
        engineer,
        f"Please find below your rota from <strong>{s:%A, %d %B %Y}</strong> "
        f"to <strong>{e:%A, %d %B %Y}</strong>.",
    )
    table_html = (
        '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" '
        'style="border:1px solid #E2E8F0;border-collapse:collapse;">'
        '<thead><tr>'
        '<th align="left" style="background-color:#F8FAFC;color:#334155;font-size:11px;text-transform:uppercase;padding:10px 14px;border-bottom:2px solid #CBD5E1;">Date</th>'
        '<th align="left" style="background-color:#F8FAFC;color:#334155;font-size:11px;text-transform:uppercase;padding:10px 14px;border-bottom:2px solid #CBD5E1;">Shift</th>'
        '<th align="left" style="background-color:#F8FAFC;color:#334155;font-size:11px;text-transform:uppercase;padding:10px 14px;border-bottom:2px solid #CBD5E1;">Timings</th>'
        '</tr></thead>'
        f'<tbody>{rows_html}</tbody></table>'
    )

    _duty = int(sub_df["code"].isin(DUTY).sum())
    _nights = int((sub_df["code"] == "N").sum())
    _off = int(sub_df["code"].isin(OFF).sum())
    stats_html = _stat_strip([
        (str(_duty), "Duty days"),
        (str(_nights), "Night shifts"),
        (str(_off), "Rest / leave"),
    ])
    body = _email_shell(
        f"Shift Schedule: {engineer}", subtitle,
        intro_html + stats_html + table_html + _closing_html(), app_url,
    )
    return subject, "\n".join(lines), body


def send_email(cfg: dict, recipients: list[str], subject: str, text: str, html_body: str) -> None:
    """Send email via SMTP with display name 'Shift Engineer Rota'."""
    msg = EmailMessage()
    msg["Subject"] = subject
    sender_email = (cfg.get("sender") or cfg["user"]).strip()
    sender_name = (cfg.get("sender_name") or EMAIL_SENDER_NAME).strip()
    msg["From"] = formataddr((sender_name, sender_email))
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
