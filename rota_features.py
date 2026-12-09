"""
Lightweight extra features for the Engineers Shift Rota dashboard.

Deliberately dependency-free (pandas + stdlib only):
- no new libraries, so the home page loads exactly as fast as before;
— the weekly PDF is built with reportlab, imported only inside the
  PDF function (so the home page never loads it). A pure-Python
  fallback is kept for environments without reportlab.

Persistence note (kept honest in the UI): swaps and in-app edits are
stored as small JSON override files next to the app (data/overrides.json
and data/swaps.json) and applied on top of the SharePoint Excel rota.
They survive while the Streamlit app stays awake, and the admin can
export an updated Excel at any time to make them permanent in SharePoint.
The Excel file itself is never rewritten by the app.
"""
from __future__ import annotations

import io
import json
import math
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd

from rota_core import DEFAULT_SHIFT_TIMES, DUTY, SHIFTS, WEEKEND_DAYS

BASE = Path(__file__).parent
OVERRIDES_PATH = BASE / "data" / "overrides.json"
SWAPS_PATH = BASE / "data" / "swaps.json"

# Rotation used by auto-generate: a 6-day cycle, one step per day.
# Each engineer starts at a different offset, so every day has one
# engineer on each shift and nobody is stuck on nights.
CYCLE = ["M", "E", "N", "G", "R", "R"]


# --------------------------------------------------------------------------- #
# JSON persistence (tiny files, no database)
# --------------------------------------------------------------------------- #
def _load_json(path: Path, default):
    try:
        if path.exists():
            return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        pass
    return default


def _save_json(path: Path, data) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, indent=2), encoding="utf-8")


def load_overrides(path: Path = OVERRIDES_PATH) -> list[dict]:
    """Each override: {date: 'YYYY-MM-DD', engineer: str, code: 'M'|'E'|...}"""
    return _load_json(path, [])


def save_overrides(overrides: list[dict], path: Path = OVERRIDES_PATH) -> None:
    _save_json(path, overrides)


def load_swaps(path: Path = SWAPS_PATH) -> list[dict]:
    """Each swap: {id, date, from_engineer, to_engineer, status, created}."""
    return _load_json(path, [])


def save_swaps(swaps: list[dict], path: Path = SWAPS_PATH) -> None:
    _save_json(path, swaps)


def apply_overrides(df: pd.DataFrame, overrides: list[dict]) -> pd.DataFrame:
    """Apply in-app edits / approved swaps on top of the Excel rota."""
    if not overrides:
        return df
    out = df.copy()
    for ov in overrides:
        try:
            day = pd.Timestamp(ov["date"])
            eng, code = ov["engineer"], ov["code"]
        except Exception:
            continue
        if code not in SHIFTS:
            continue
        mask = (out["date"] == day) & (out["engineer"] == eng)
        if mask.any():
            out.loc[mask, "code"] = code
        else:
            out = pd.concat(
                [out, pd.DataFrame([{"date": day, "engineer": eng, "code": code}])],
                ignore_index=True,
            )
    return out.sort_values(["date", "engineer"]).reset_index(drop=True)


def set_override(df: pd.DataFrame, overrides: list[dict], day, engineer: str, code: str):
    """Set one cell; returns the new overrides list."""
    key = pd.Timestamp(day).strftime("%Y-%m-%d")
    rest = [o for o in overrides if not (o.get("date") == key and o.get("engineer") == engineer)]
    if code:
        rest.append({"date": key, "engineer": engineer, "code": code})
    return rest


# --------------------------------------------------------------------------- #
# Coverage alerts
# --------------------------------------------------------------------------- #
def coverage_alerts(df: pd.DataFrame, start, end) -> list[dict]:
    """Uncovered duty shifts + long night / duty streaks in a date range."""
    s, e = pd.Timestamp(start), pd.Timestamp(end)
    alerts: list[dict] = []
    days = pd.date_range(s, e, freq="D")
    for d in days:
        day_df = df[df["date"] == d]
        for code in ("M", "E", "N"):
            if day_df[day_df["code"] == code].empty:
                alerts.append({
                    "date": d, "kind": "Uncovered",
                    "text": f"{d:%a %d %b}: no one on {SHIFTS[code][0]} shift",
                })
    # Night streaks: 3+ nights in a row for one engineer
    for eng, g in df.groupby("engineer"):
        nights = sorted(g[g["code"] == "N"]["date"].unique())
        run = 1
        for i in range(1, len(nights) + 1):
            if i < len(nights) and (pd.Timestamp(nights[i]) - pd.Timestamp(nights[i - 1])).days == 1:
                run += 1
            else:
                if run >= 3 and pd.Timestamp(nights[i - 1]) >= s and pd.Timestamp(nights[i - 1]) <= e:
                    alerts.append({
                        "date": pd.Timestamp(nights[i - 1]), "kind": "Night streak",
                        "text": f"{eng}: {run} nights in a row ending {pd.Timestamp(nights[i - 1]):%d %b}",
                    })
                run = 1
    alerts.sort(key=lambda a: (a["date"], a["kind"]))
    return alerts


# --------------------------------------------------------------------------- #
# Shift swaps
# --------------------------------------------------------------------------- #
def create_swap(swaps: list[dict], day, from_engineer: str, to_engineer: str) -> dict:
    swap = {
        "id": (max([s.get("id", 0) for s in swaps], default=0) + 1),
        "date": pd.Timestamp(day).strftime("%Y-%m-%d"),
        "from_engineer": from_engineer,
        "to_engineer": to_engineer,
        "status": "pending",
        "created": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }
    return swap


def approve_swap(df: pd.DataFrame, swaps: list[dict], overrides: list[dict], swap_id: int):
    """Approve a swap: the two engineers exchange codes for that day.

    Returns (new_overrides, new_swaps, message)."""
    swap = next((s for s in swaps if s.get("id") == swap_id), None)
    if not swap:
        return overrides, swaps, "Swap not found."
    day = pd.Timestamp(swap["date"])
    a, b = swap["from_engineer"], swap["to_engineer"]
    row_a = df[(df["date"] == day) & (df["engineer"] == a)]
    row_b = df[(df["date"] == day) & (df["engineer"] == b)]
    if row_a.empty or row_b.empty:
        return overrides, swaps, "One of the engineers has no shift that day — cannot swap."
    code_a, code_b = row_a.iloc[0]["code"], row_b.iloc[0]["code"]
    if code_a == code_b:
        return overrides, swaps, "Both engineers are on the same shift — nothing to swap."
    overrides = set_override(df, overrides, day, a, code_b)
    overrides = set_override(df, overrides, day, b, code_a)
    for s in swaps:
        if s.get("id") == swap_id:
            s["status"] = "approved"
    return overrides, swaps, f"Approved: {a} ({code_a} → {code_b}) and {b} ({code_b} → {code_a}) on {day:%d %b %Y}."


def reject_swap(swaps: list[dict], swap_id: int):
    for s in swaps:
        if s.get("id") == swap_id:
            s["status"] = "rejected"
    return swaps


# --------------------------------------------------------------------------- #
# Auto-generate a rota
# --------------------------------------------------------------------------- #
def generate_rota(engineers: list[str], start, days: int = 28) -> pd.DataFrame:
    """Build a fair rotating rota: each engineer steps through the
    M → E → N → G → R → R cycle, starting at a different offset, so
    every day is covered and nights / rest are shared evenly."""
    s = pd.Timestamp(start)
    rows = []
    for i in range(days):
        day = s + pd.Timedelta(days=i)
        for j, eng in enumerate(engineers):
            code = CYCLE[(i + j) % len(CYCLE)]
            rows.append({"date": day, "engineer": eng, "code": code})
    return pd.DataFrame(rows, columns=["date", "engineer", "code"])


def rota_to_excel_bytes(df: pd.DataFrame, engineers: list[str]) -> bytes:
    """Write a rota DataFrame back out as a Rota.xlsx-style workbook."""
    pivot = df.pivot_table(index="date", columns="engineer", values="code", aggfunc="first")
    pivot = pivot.reindex(columns=[e for e in engineers if e in pivot.columns])
    pivot.index = pd.to_datetime(pivot.index)
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        sheet = pivot.reset_index().rename(columns={"date": "Date"})
        sheet.insert(1, "Day", pd.to_datetime(sheet["Date"]).dt.strftime("%a"))
        sheet.to_excel(writer, sheet_name="Rota", index=False)
    return out.getvalue()


# --------------------------------------------------------------------------- #
# Weekly PDF — tiny pure-Python PDF writer (no new dependency)
# --------------------------------------------------------------------------- #
def _pdf_escape(s: str) -> str:
    return s.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")



def build_weekly_pdf(df: pd.DataFrame, engineers: list[str], week_start) -> bytes:
    """Professional one-page weekly rota PDF for the notice board.

    A4 landscape, Agritech logo at the top, a proper table with grid
    lines, one engineer name per line inside each cell (so nothing
    overwrites the next column), and shift timings in the header.
    Built with reportlab — imported here, inside the function, so the
    home page never loads it. Falls back to the pure-Python writer
    if reportlab is not installed.
    """
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.lib.units import mm
        from reportlab.platypus import Image as RLImage, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    except ImportError:
        return _build_weekly_pdf_pure(df, engineers, week_start)

    monday = pd.Timestamp(week_start)
    monday = monday - pd.Timedelta(days=monday.weekday())
    sunday = monday + pd.Timedelta(days=6)
    order = {e: i for i, e in enumerate(engineers)}

    navy = colors.HexColor("#1F3864")
    teal = colors.HexColor("#1B7F8C")
    light_blue = colors.HexColor("#EFF6FA")
    grey = colors.HexColor("#637381")
    dark = colors.HexColor("#101828")
    grid = colors.HexColor("#B0BEC5")

    title_style = ParagraphStyle("Title", fontName="Helvetica-Bold", fontSize=20, leading=24, textColor=navy)
    sub_style = ParagraphStyle("Sub", fontName="Helvetica-Bold", fontSize=11, leading=14, textColor=teal)
    week_style = ParagraphStyle("Week", fontName="Helvetica", fontSize=10, leading=13, textColor=grey)
    head_style = ParagraphStyle("Head", fontName="Helvetica-Bold", fontSize=9.5, leading=12, textColor=colors.white, alignment=1)
    cell_style = ParagraphStyle("Cell", fontName="Helvetica", fontSize=9, leading=12, textColor=dark, alignment=1)
    cell_grey = ParagraphStyle("CellGrey", fontName="Helvetica-Oblique", fontSize=9, leading=12, textColor=grey, alignment=1)
    day_style = ParagraphStyle("Day", fontName="Helvetica-Bold", fontSize=10, leading=13, textColor=dark, alignment=0)
    date_style = ParagraphStyle("Date", fontName="Helvetica", fontSize=8, leading=10, textColor=grey, alignment=0)
    foot_style = ParagraphStyle("Foot", fontName="Helvetica", fontSize=8.5, leading=11, textColor=grey, alignment=1)

    def names_for(day, code):
        d = df[df["date"] == day].assign(o=df["engineer"].map(order)).sort_values("o")
        return d.loc[d["code"] == code, "engineer"].tolist()

    # --- Header: logo + title ---
    logo_path = BASE / "assets" / "agritech_logo.jpg"
    if not logo_path.exists():
        logo_path = BASE / "assets" / "agritech_logo.png"
    if logo_path.exists():
        logo = RLImage(str(logo_path), width=150, height=90)
        logo.hAlign = "LEFT"
    else:
        logo = Paragraph("<b>AGRITECH</b>", ParagraphStyle("Logo", fontName="Helvetica-Bold", fontSize=18, leading=20, textColor=teal))
    title_block = [
        Paragraph("Engineers Shift Rota", title_style),
        Paragraph("Plant Operations \u2022 Urea Unit", sub_style),
        Paragraph(f"Week: Monday, {monday:%d %B %Y} to Sunday, {sunday:%d %B %Y}", week_style),
    ]
    header_table = Table([[logo, title_block]], colWidths=[165, 605])
    header_table.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))

    # --- Rota table ---
    header = [Paragraph("Day / Date", head_style)]
    for c in SHIFTS:
        label, _, _, _ = SHIFTS[c]
        timing = DEFAULT_SHIFT_TIMES.get(c)
        head_text = f"{label}<br/><font size=7>{timing[0]}-{timing[1]}</font>" if timing else label
        header.append(Paragraph(head_text, head_style))
    data = [header]
    for i in range(7):
        day = monday + pd.Timedelta(days=i)
        day_cell = [Paragraph(f"{day:%a}", day_style), Paragraph(f"{day:%d %b %Y}", date_style)]
        row = [day_cell]
        for c in SHIFTS:
            names = names_for(day, c)
            if names:
                row.append(Paragraph("<br/>".join(names), cell_style))
            elif c in DUTY[:3]:
                row.append(Paragraph("Not assigned", cell_grey))
            else:
                row.append(Paragraph("-", cell_grey))
        data.append(row)

    col_widths = [95, 112, 112, 112, 112, 112, 115]
    rota_table = Table(data, colWidths=col_widths, repeatRows=1)
    style_cmds = [
        ("BACKGROUND", (0, 0), (-1, 0), navy),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.5, grid),
        ("LINEBELOW", (0, 0), (-1, 0), 1.5, navy),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, light_blue]),
    ]
    # Highlight weekend days with a subtle left bar colour in the day cell
    for i in range(7):
        day = monday + pd.Timedelta(days=i)
        if day.weekday() in WEEKEND_DAYS:
            style_cmds.append(("BACKGROUND", (0, i + 1), (0, i + 1), colors.HexColor("#FFF4E5")))
    rota_table.setStyle(TableStyle(style_cmds))

    story = [
        header_table,
        Spacer(1, 6),
        rota_table,
        Spacer(1, 10),
        Paragraph("Shift timings: &nbsp; Morning 06:00-14:00 &nbsp;|&nbsp; Evening 14:00-22:00 &nbsp;|&nbsp; Night 22:00-06:00 &nbsp;|&nbsp; General 08:00-16:00", foot_style),
        Spacer(1, 4),
        Paragraph("Created by <b>Waqar Ahmed Tunio</b> &nbsp;\u2022&nbsp; https://www.linkedin.com/in/wikitunio &nbsp;\u2022&nbsp; Sent automatically by Shift Rota System", foot_style),
    ]
    out = io.BytesIO()
    doc = SimpleDocTemplate(
        out, pagesize=landscape(A4),
        leftMargin=36, rightMargin=36, topMargin=30, bottomMargin=30,
        title="Engineers Shift Rota",
        author="Waqar Ahmed Tunio",
    )
    doc.build(story)
    return out.getvalue()


def _build_weekly_pdf_pure(df: pd.DataFrame, engineers: list[str], week_start) -> bytes:
    """Fallback weekly rota PDF (pure Python, no dependency). Used only
    if reportlab is not installed."""
    monday = pd.Timestamp(week_start)
    monday = monday - pd.Timedelta(days=monday.weekday())
    days = [monday + pd.Timedelta(days=i) for i in range(7)]
    order = {e: i for i, e in enumerate(engineers)}

    # --- Build the text lines to draw, page by page ---
    # Page: A4 landscape (842 x 595 pt), margins 36 pt.
    W, H, MARGIN = 842.0, 595.0, 36.0
    col_w = (W - 2 * MARGIN - 92) / len(SHIFTS)
    rows_per_page = 7  # one week fits on one page

    def shift_names(day):
        d = df[df["date"] == day].assign(o=df["engineer"].map(order)).sort_values("o")
        return {c: ", ".join(d.loc[d["code"] == c, "engineer"].tolist()) for c in SHIFTS}

    # Content stream for one page.
    # NOTE: each text cell is its own BT/ET with an absolute Tm matrix.
    # (Td moves *relative* to the previous text position, so reusing Td
    # inside one BT block drifts every later column off the page.)
    def T(x, y, font, size, rgb, s):
        return (
            f"BT /{font} {size} Tf {rgb} rg "
            f"1 0 0 1 {x:.1f} {y:.1f} Tm ({_pdf_escape(s)}) Tj ET"
        )

    content = []
    content.append(T(36, 545, "F1", 20, "0.06 0.09 0.16", "Engineers Shift Rota"))
    content.append(T(36, 524, "F2", 11, "0.06 0.09 0.16", "Plant Operations - Urea Unit"))
    content.append(T(36, 508, "F2", 11, "0.06 0.09 0.16",
                     f"Week: Monday, {monday:%d %B %Y} to Sunday, {monday + pd.Timedelta(days=6):%d %B %Y}"))
    # Header row
    y = 478.0
    content.append(f"0.12 0.22 0.39 rg {MARGIN:.1f} {y - 18:.1f} {W - 2 * MARGIN:.1f} 22 re f")
    content.append(T(MARGIN + 6, y - 11, "F1", 10, "1 1 1", "Day / Date"))
    for ci, c in enumerate(SHIFTS):
        col_x = MARGIN + 92 + ci * col_w
        content.append(T(col_x + 6, y - 11, "F1", 10, "1 1 1", SHIFTS[c][0]))
    # Data rows
    y -= 22
    for idx, day in enumerate(days):
        bg = "0.97 0.98 0.99" if idx % 2 else "1 1 1"
        content.append(f"{bg} rg {MARGIN:.1f} {y - 20:.1f} {W - 2 * MARGIN:.1f} 24 re f")
        if day.weekday() in WEEKEND_DAYS:
            content.append(f"0.12 0.22 0.39 rg {MARGIN:.1f} {y - 20:.1f} 3 24 re f")
        names = shift_names(day)
        content.append(T(MARGIN + 6, y - 7, "F1", 9, "0.06 0.09 0.16", f"{day:%a}"))
        content.append(T(MARGIN + 6, y - 16, "F2", 8, "0.39 0.45 0.55", f"{day:%d %b %Y}"))
        for ci, c in enumerate(SHIFTS):
            col_x = MARGIN + 92 + ci * col_w
            txt = names[c] or ("Not assigned" if c in DUTY[:3] else "-")
            # keep names short enough to fit the column
            while len(txt) > 34 and "," in txt:
                txt = txt.rsplit(",", 1)[0]
            content.append(T(col_x + 6, y - 7, "F2", 8.5, "0.06 0.09 0.16", txt))
        # row divider
        content.append(f"0.85 0.89 0.93 RG 0.5 w {MARGIN:.1f} {y - 20:.1f} m {W - MARGIN:.1f} {y - 20:.1f} l S")
        y -= 24
    # Timings + footer
    content.append(T(36, 300, "F2", 9, "0.28 0.33 0.41",
                     "Shift timings:  Morning 06:00-14:00  |  Evening 14:00-22:00  |  Night 22:00-06:00  |  General 08:00-16:00"))
    content.append(T(36, 40, "F2", 9, "0.39 0.45 0.55",
                     "Created by Waqar Ahmed Tunio  -  https://www.linkedin.com/in/wikitunio"))

    stream = "\n".join(content).encode("latin-1", "replace")
    objects = []
    objects.append(b"<< /Type /Catalog /Pages 2 0 R >>")
    objects.append(b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>")
    objects.append(
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 842 595] "
        b"/Resources << /Font << /F1 5 0 R /F2 6 0 R >> >> /Contents 4 0 R >>"
    )
    objects.append(f"<< /Length {len(stream)} >>\nstream\n".encode() + stream + b"\nendstream")
    objects.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>")
    objects.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")

    out = io.BytesIO()
    out.write(b"%PDF-1.4\n")
    offsets = []
    for i, obj in enumerate(objects, start=1):
        offsets.append(out.tell())
        out.write(f"{i} 0 obj\n".encode())
        out.write(obj)
        out.write(b"\nendobj\n")
    xref = out.tell()
    out.write(f"xref\n0 {len(objects) + 1}\n".encode())
    out.write(b"0000000000 65535 f \n")
    for off in offsets:
        out.write(f"{off:010d} 00000 n \n".encode())
    out.write(
        f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF".encode()
    )
    return out.getvalue()


def build_weekly_print_html(df: pd.DataFrame, engineers: list[str], week_start) -> str:
    """Printable HTML fallback for the weekly rota (Print → Save as PDF)."""
    monday = pd.Timestamp(week_start)
    monday = monday - pd.Timedelta(days=monday.weekday())
    order = {e: i for i, e in enumerate(engineers)}
    rows = ""
    for i in range(7):
        day = monday + pd.Timedelta(days=i)
        d = df[df["date"] == day].assign(o=df["engineer"].map(order)).sort_values("o")
        by = {c: ", ".join(d.loc[d["code"] == c, "engineer"].tolist()) for c in SHIFTS}
        cells = "".join(f"<td>{by[c] or '-'}</td>" for c in SHIFTS)
        rows += f"<tr><td><b>{day:%a}</b><br>{day:%d %b %Y}</td>{cells}</tr>"
    head = "".join(f"<th>{SHIFTS[c][0]}</th>" for c in SHIFTS)
    return (
        "<!DOCTYPE html><html><head><meta charset='utf-8'><title>Weekly Shift Rota</title>"
        "<style>body{font-family:Arial,sans-serif;margin:24px} table{border-collapse:collapse;width:100%}"
        "th,td{border:1px solid #999;padding:8px;text-align:left;font-size:13px}"
        "th{background:#1F3864;color:#fff}</style></head><body>"
        f"<h1>Engineers Shift Rota</h1><p>Plant Operations — Urea Unit<br>"
        f"Week: Monday, {monday:%d %B %Y} to Sunday, {monday + pd.Timedelta(days=6):%d %B %Y}</p>"
        f"<table><tr><th>Day / Date</th>{head}</tr>{rows}</table>"
        "<p>Shift timings: Morning 06:00–14:00 | Evening 14:00–22:00 | Night 22:00–06:00 | General 08:00–16:00</p>"
        "<p>Created by Waqar Ahmed Tunio — https://www.linkedin.com/in/wikitunio</p>"
        "</body></html>"
    )


def next_shift(df: pd.DataFrame, engineer: str, now: datetime):
    """Next duty shift for one engineer from now. Returns (date, code, hours_away) or None."""
    from rota_core import DEFAULT_SHIFT_TIMES

    sub = df[(df["engineer"] == engineer) & (df["code"].isin(DUTY))].sort_values("date")
    for r in sub.itertuples():
        start_h, start_m = map(int, DEFAULT_SHIFT_TIMES[r.code][0].split(":"))
        start_dt = datetime.combine(r.date.date(), datetime.min.time().replace(hour=start_h, minute=start_m))
        if start_dt >= now - timedelta(hours=12):
            hours = (start_dt - now).total_seconds() / 3600.0
            if hours >= -12:
                return r.date, r.code, hours
    return None
