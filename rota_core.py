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

# ASSUMPTION: typical shift hours. Used only for calendar export - editable in the app.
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
                r = sess.get(direct_download_url(url), timeout=30, allow_redirects=True)
                if r.status_code in (429, 500, 502, 503, 504):
                    last_err = f"HTTP {r.status_code}"
                    time.sleep(1.5 * (attempt + 1))
                    continue
                r.raise_for_status()
                if r.content[:2] != b"PK":  # xlsx files are zip archives
                    raise ValueError(
                        "The link did not return an Excel file (it probably needs sign-in). "
                        "Set the share link to 'Anyone with the link can view'.")
                return r.content
            except requests.RequestException as e:
                last_err = str(e)
                time.sleep(1.5 * (attempt + 1))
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
    wb = load_workbook(io.BytesIO(data), data_only=True)
    name = next((n for n in wb.sheetnames if n.strip().lower() == SHEET_NAME.lower()), None)
    if name is None:
        raise ValueError(f"Sheet '{SHEET_NAME}' not found. Sheets: {', '.join(wb.sheetnames)}")
    ws = wb[name]

    hdr = next((r for r in range(1, 31)
                if str(ws.cell(r, 1).value or "").strip().lower() == "date"), None)
    if hdr is None:
        raise ValueError("Could not find the header row (a cell reading 'Date' in column A).")

    eng_cols: list[tuple[int, str]] = []
    for c in range(3, ws.max_column + 1):
        v = ws.cell(hdr, c).value
        if v is None or not str(v).strip():
            continue
        if str(v).strip().lower() == "coverage":
            break
        eng_cols.append((c, str(v).strip()))
    if not eng_cols:
        raise ValueError("No engineer names found in the header row.")

    start = ws["B3"].value if isinstance(ws["B3"].value, (datetime, date)) else None
    if isinstance(start, datetime):
        start = start.date()

    rows = []
    for i, r in enumerate(range(hdr + 1, ws.max_row + 1)):
        d = ws.cell(r, 1).value
        if isinstance(d, datetime):
            d = d.date()
        elif not isinstance(d, date):
            d = start + timedelta(days=i) if start else None  # fallback if no cached dates
        if d is None:
            continue
        for c, eng in eng_cols:
            code = normalise_code(ws.cell(r, c).value)
            if code:
                rows.append((pd.Timestamp(d), eng, code))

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
    """'high' / 'low' / 'ok' vs the team average (beyond 20% and at least 1 day)."""
    m = float(series.mean())
    thr = max(1.0, 0.2 * m)
    return ["high" if x > m + thr else "low" if x < m - thr else "ok" for x in series]


def balance_score(stats: pd.DataFrame) -> float | None:
    """0-100. 100 = perfectly even duty, night and weekend load across engineers."""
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
    """Calendar file with one event per shift. Times are converted to UTC."""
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
# Daily e-mail
# --------------------------------------------------------------------------- #
def build_email(df: pd.DataFrame, engineers: list[str], day, app_url: str | None = None):
    """Return (subject, plain_text, html) for the duty rota of `day`."""
    order = {e: i for i, e in enumerate(engineers)}
    day = pd.Timestamp(day)
    today_n = names_by_code(df, day, order)
    tomorrow = day + pd.Timedelta(days=1)
    tom_n = names_by_code(df, tomorrow, order)
    has_tom = any(tom_n[c] for c in SHIFTS)
    nice = f"{day:%A, %d %B %Y}"
    subject = f"Duty rota - {day:%a %d %b %Y}"
    gaps = [SHIFTS[c][0] for c in ("M", "E", "N") if not today_n[c]]

    # plain text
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

    # html (inline styles for mail clients)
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
        rows += (f'<tr><td style="background:{col};color:{fg};font-weight:700;padding:12px 14px;width:110px;'
                 f'border-bottom:2px solid #fff">{lab}</td>'
                 f'<td style="padding:12px 14px;border-bottom:1px solid #e8ecf2;font-size:15px">{cell}</td></tr>')
    warn = ""
    if gaps:
        warn = ('<div style="background:#FDECEA;color:#B3261E;padding:10px 14px;border-radius:8px;margin:12px 0;'
                f'font-weight:600">No one assigned: {", ".join(gaps)}</div>')
    tom_html = ""
    if has_tom:
        items = "".join(f'<div style="margin:2px 0"><b>{SHIFTS[c][0]}:</b> {html.escape(", ".join(tom_n[c]) or "-")}</div>'
                        for c in DUTY)
        tom_html = (f'<div style="margin-top:18px;padding:12px 14px;background:#F4F6FA;border-radius:8px;'
                    f'font-size:13px;color:#33404d"><div style="font-weight:700;margin-bottom:4px">'
                    f'Tomorrow ({tomorrow:%a %d %b})</div>{items}</div>')
    link = (f'<p style="margin:18px 0 0"><a href="{html.escape(app_url)}" style="background:#1F3864;color:#fff;'
            f'padding:10px 18px;border-radius:8px;text-decoration:none;font-weight:600">Open full rota</a></p>'
            if app_url else "")
    body = (f'<div style="font-family:Arial,Helvetica,sans-serif;max-width:560px;margin:auto;background:#fff;'
            f'border:1px solid #e1e6ee;border-radius:12px;overflow:hidden">'
            f'<div style="background:#1F3864;color:#fff;padding:18px 20px"><div style="font-size:18px;font-weight:700">'
            f'{APP_TITLE}</div><div style="opacity:.85;font-size:14px;margin-top:2px">{nice}</div></div>'
            f'<div style="padding:16px 20px">{warn}<table cellspacing="0" cellpadding="0" style="width:100%;'
            f'border-collapse:collapse">{rows}</table>{tom_html}{link}</div></div>')
    return subject, text, body


def send_email(cfg: dict, recipients: list[str], subject: str, text: str, html_body: str) -> None:
    """cfg keys: host, port, user, password, sender."""
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = cfg.get("sender") or cfg["user"]
    msg["To"] = ", ".join(recipients)
    msg.set_content(text)
    msg.add_alternative(html_body, subtype="html")
    host, port = cfg["host"], int(cfg.get("port") or 587)
    ctx = ssl.create_default_context()
    if port == 465:
        with smtplib.SMTP_SSL(host, port, context=ctx, timeout=30) as s:
            s.login(cfg["user"], cfg["password"])
            s.send_message(msg)
    else:
        with smtplib.SMTP(host, port, timeout=30) as s:
            s.starttls(context=ctx)
            s.login(cfg["user"], cfg["password"])
            s.send_message(msg)


# --------------------------------------------------------------------------- #
# Printable PDF
# --------------------------------------------------------------------------- #
def build_rota_pdf(df: pd.DataFrame, engineers: list[str], dates: list, subtitle: str,
                   include_matrix: bool = True) -> bytes:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    order = {e: i for i, e in enumerate(engineers)}
    hexc = colors.HexColor
    navy = hexc("#1F3864")
    page = landscape(A4)
    margin = 12 * mm
    width = page[0] - 2 * margin

    cell = ParagraphStyle("cell", fontName="Helvetica", fontSize=8, leading=10, alignment=1)
    cell_b = ParagraphStyle("cellb", parent=cell, fontName="Helvetica-Bold")
    head = ParagraphStyle("head", parent=cell, fontName="Helvetica-Bold", fontSize=8.5)
    title = ParagraphStyle("title", fontName="Helvetica-Bold", fontSize=17, textColor=navy, leading=21)
    sub = ParagraphStyle("sub", fontName="Helvetica", fontSize=10, textColor=hexc("#5b6775"), leading=14)
    sect = ParagraphStyle("sect", fontName="Helvetica-Bold", fontSize=12, textColor=navy, leading=16)

    def stamp(canvas, doc):
        canvas.saveState()
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(hexc("#7a8794"))
        canvas.drawString(margin, 7 * mm, f"{APP_TITLE} - generated {datetime.now(TZ):%d %b %Y %H:%M}")
        canvas.drawRightString(page[0] - margin, 7 * mm, f"Page {doc.page}")
        canvas.restoreState()

    d = df.assign(o=df["engineer"].map(order)).sort_values(["date", "o"])
    by = {k: g["engineer"].tolist() for k, g in d.groupby(["date", "code"])}

    # --- main table
    codes = list(SHIFTS)
    hdr = [Paragraph("Date", ParagraphStyle("h0", parent=head, textColor=colors.white)),
           Paragraph("Day", ParagraphStyle("h1", parent=head, textColor=colors.white))]
    for c in codes:
        hdr.append(Paragraph(SHIFTS[c][0], ParagraphStyle("hx", parent=head, textColor=hexc(SHIFTS[c][2]))))
    data = [hdr]
    style = [("GRID", (0, 0), (-1, -1), 0.4, hexc("#C9D1DC")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
             ("BACKGROUND", (0, 0), (1, 0), navy),
             ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]
    for i, c in enumerate(codes):
        style.append(("BACKGROUND", (2 + i, 0), (2 + i, 0), hexc(SHIFTS[c][1])))
    for ri, dt in enumerate(dates, start=1):
        dt = pd.Timestamp(dt)
        row = [Paragraph(f"{dt:%d %b %Y}", cell_b), Paragraph(f"{dt:%a}", cell_b)]
        if ri % 2 == 0:
            style.append(("BACKGROUND", (0, ri), (-1, ri), hexc("#F7F9FC")))
        for ci, c in enumerate(codes):
            n = by.get((dt, c), [])
            if n:
                row.append(Paragraph("<br/>".join(html.escape(x) for x in n), cell))
            elif c in ("M", "E", "N"):
                row.append(Paragraph('<font color="#B3261E"><b>Not assigned</b></font>', cell))
                style.append(("BACKGROUND", (2 + ci, ri), (2 + ci, ri), hexc("#FDECEA")))
            else:
                row.append(Paragraph("-", cell))
        data.append(row)
    cw = [24 * mm, 14 * mm] + [(width - 38 * mm) / 6] * 6
    t = Table(data, colWidths=cw, repeatRows=1)
    t.setStyle(TableStyle(style))

    story = [Paragraph(APP_TITLE, title), Paragraph(html.escape(subtitle), sub), Spacer(1, 6 * mm), t]

    # --- matrix
    if include_matrix and dates:
        story += [PageBreak(), Paragraph("Roster matrix", sect), Spacer(1, 3 * mm)]
        lookup = {(r.date, r.engineer): r.code for r in df.itertuples()}
        mh = ParagraphStyle("mh", parent=head, textColor=colors.white, fontSize=7.5, leading=9)
        mdata = [[Paragraph("Date", mh), Paragraph("Day", mh)] + [Paragraph(html.escape(e), mh) for e in engineers]]
        mstyle = [("GRID", (0, 0), (-1, -1), 0.4, hexc("#C9D1DC")), ("BACKGROUND", (0, 0), (-1, 0), navy),
                  ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                  ("FONTSIZE", (0, 1), (-1, -1), 8), ("TOPPADDING", (0, 0), (-1, -1), 2),
                  ("BOTTOMPADDING", (0, 0), (-1, -1), 2)]
        for ri, dt in enumerate(dates, start=1):
            dt = pd.Timestamp(dt)
            row = [f"{dt:%d %b %Y}", f"{dt:%a}"]
            for ci, e in enumerate(engineers):
                c = lookup.get((dt, e))
                row.append(c or "")
                if c:
                    mstyle += [("BACKGROUND", (2 + ci, ri), (2 + ci, ri), hexc(SHIFTS[c][1])),
                               ("TEXTCOLOR", (2 + ci, ri), (2 + ci, ri), hexc(SHIFTS[c][2])),
                               ("FONTNAME", (2 + ci, ri), (2 + ci, ri), "Helvetica-Bold")]
            mdata.append(row)
        mcw = [24 * mm, 14 * mm] + [(width - 38 * mm) / max(1, len(engineers))] * len(engineers)
        mt = Table(mdata, colWidths=mcw, repeatRows=1)
        mt.setStyle(TableStyle(mstyle))
        story += [mt, Spacer(1, 4 * mm),
                  Paragraph("M = Morning, E = Evening, N = Night, G = General, R = Rest, L = On Leave", sub)]

    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=page, leftMargin=margin, rightMargin=margin, topMargin=margin,
                      bottomMargin=14 * mm, title=f"{APP_TITLE} {subtitle}").build(
        story, onFirstPage=stamp, onLaterPages=stamp)
    return buf.getvalue()


# --------------------------------------------------------------------------- #
# QR code + poster
# --------------------------------------------------------------------------- #
def build_qr_png(url: str) -> bytes:
    import qrcode
    img = qrcode.make(url, box_size=10, border=2)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def build_qr_poster_pdf(url: str, heading: str = "Today's Duty Rota") -> bytes:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas

    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    w, h = A4
    c.setFillColor(colors.HexColor("#1F3864"))
    c.rect(0, h - 70 * mm, w, 70 * mm, stroke=0, fill=1)
    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 30)
    c.drawCentredString(w / 2, h - 35 * mm, APP_TITLE)
    c.setFont("Helvetica", 16)
    c.drawCentredString(w / 2, h - 50 * mm, heading)
    size = 105 * mm
    c.drawImage(ImageReader(io.BytesIO(build_qr_png(url))), (w - size) / 2, h - 70 * mm - size - 18 * mm,
                width=size, height=size)
    c.setFillColor(colors.HexColor("#1B2430"))
    c.setFont("Helvetica-Bold", 20)
    c.drawCentredString(w / 2, 88 * mm, "Scan to see who is on duty")
    c.setFont("Helvetica", 11)
    c.setFillColor(colors.HexColor("#5b6775"))
    c.drawCentredString(w / 2, 78 * mm, url)
    c.setFont("Helvetica", 12)
    c.setFillColor(colors.HexColor("#1B2430"))
    for i, t in enumerate(["Open the camera on your phone and point it at the code.",
                           "Tip: use 'Add to Home Screen' in your browser menu for one-tap access."]):
        c.drawCentredString(w / 2, 62 * mm - i * 7 * mm, t)
    c.showPage()
    c.save()
    return buf.getvalue()
