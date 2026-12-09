"""
Engineers Shift Rota Dashboard  (Streamlit)

Reads the "Rota" sheet of the shared Excel workbook and shows
  * who is on duty today (Morning / Evening / Night / General, plus Rest & On Leave)
  * the rota for any selected date range
  * a roster matrix and workload chart

Expected "Rota" sheet layout (same as the rota workbook template):
  header row has "Date" in column A, engineer names from column C onward,
  optional "Coverage" column after the last engineer; one row per date below it;
  each engineer cell holds a code:  M, E, N, G, R, L
"""
from __future__ import annotations

import html
import io
import os
import time
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.parse import parse_qsl, urlencode, urlparse, urlunparse
from zoneinfo import ZoneInfo

import altair as alt
import pandas as pd
import requests
import streamlit as st
from openpyxl import load_workbook

# --------------------------------------------------------------------------- #
# Configuration
# --------------------------------------------------------------------------- #
APP_TITLE = "Engineers Shift Rota"
SHEET_NAME = "Rota"
TZ = ZoneInfo("Asia/Karachi")
CACHE_SECONDS = 300  # re-download the workbook at most every 5 minutes

# Default workbook link. Override with Streamlit secret / env var ROTA_URL.
DEFAULT_URL = (
    "https://muet14-my.sharepoint.com/:x:/g/personal/18ch37_students_muet_edu_pk/"
    "IQDsdfS4Fv5NQZO4zbzngmEZAaio-uWQcmtlt3o6twpmkGw?e=LLLhkP"
)
LOCAL_FALLBACK = Path(__file__).parent / "data" / "Rota.xlsx"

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

st.set_page_config(page_title=APP_TITLE, page_icon="🗓️", layout="wide")

CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
html, body, [class*="css"], .stMarkdown, .stTabs, button { font-family: 'Inter', sans-serif !important; }
.block-container { padding-top: 1.4rem; padding-bottom: 3rem; max-width: 1280px; }
#MainMenu, footer { visibility: hidden; }
.hero { background: linear-gradient(120deg,#12284c 0%,#1F3864 45%,#1b7f8c 100%); color:#fff; padding: 26px 30px; border-radius: 18px; box-shadow: 0 10px 30px rgba(18,40,76,.25); display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:16px; margin-bottom: 18px; }
.hero h1 { margin:0; font-size: 1.7rem; font-weight:800; letter-spacing:-.3px; color:#fff; padding:0; }
.hero .sub { opacity:.85; font-size:.95rem; margin-top:4px; }
.pill { background: rgba(255,255,255,.16); border:1px solid rgba(255,255,255,.3); padding:8px 16px; border-radius: 999px; font-weight:600; font-size:.9rem; white-space:nowrap; }
.grid4 { display:grid; grid-template-columns: repeat(4, minmax(0,1fr)); gap:16px; margin: 6px 0 16px 0; }
.grid2 { display:grid; grid-template-columns: repeat(2, minmax(0,1fr)); gap:16px; margin: 0 0 8px 0; }
@media (max-width: 900px) { .grid4 { grid-template-columns: repeat(2, minmax(0,1fr)); } }
@media (max-width: 560px) { .grid4, .grid2 { grid-template-columns: 1fr; } }
.card { background:#fff; border-radius:16px; padding:18px 18px 16px; box-shadow: 0 4px 18px rgba(31,56,100,.08); border-top: 6px solid var(--accent); min-height: 150px; }
.card-head { display:flex; align-items:center; gap:10px; margin-bottom:12px; }
.card .ic { font-size:1.4rem; }
.card .ttl { font-weight:700; font-size:1.05rem; color:#1B2430; flex:1; }
.card .cnt { background: var(--accent); color: var(--fg); font-weight:700; border-radius:999px; min-width:28px; height:28px; display:inline-flex; align-items:center; justify-content:center; font-size:.85rem; padding:0 8px; }
.chips { display:flex; flex-direction:column; gap:8px; }
.chip { display:flex; align-items:center; gap:10px; background:#F4F6FA; border-radius:12px; padding:8px 12px; font-weight:600; color:#1B2430; font-size:.95rem; }
.av { background: var(--accent); color: var(--fg); width:32px; height:32px; border-radius:50%; display:inline-flex; align-items:center; justify-content:center; font-size:.75rem; font-weight:700; flex-shrink:0; }
.empty { color:#B3261E; background:#FDECEA; border-radius:12px; padding:10px 12px; font-weight:600; font-size:.9rem; }
.muted { color:#7a8794; }
.section { font-weight:700; font-size:1.05rem; color:#1F3864; margin: 18px 0 8px; }
.tbl-wrap { overflow-x:auto; background:#fff; border-radius:16px; box-shadow: 0 4px 18px rgba(31,56,100,.08); }
table.rota { border-collapse: collapse; width:100%; font-size:.9rem; }
table.rota th { padding:12px 10px; text-align:center; font-weight:700; background:#1F3864; color:#fff; position:sticky; top:0; white-space:nowrap; }
table.rota td { padding:9px 10px; border-bottom:1px solid #EDF0F5; text-align:center; vertical-align:middle; }
table.rota td.d { font-weight:700; white-space:nowrap; background:#FAFBFD; }
table.rota tr.today td { background:#E7F1FF; }
table.rota td.gap { background:#FDECEA; color:#B3261E; font-weight:700; }
.mini { display:inline-block; background:#F4F6FA; border-radius:8px; padding:3px 9px; margin:2px; font-weight:500; white-space:nowrap; }
.badge { display:inline-block; min-width:28px; padding:4px 0; border-radius:8px; font-weight:700; font-size:.82rem; }
.legend { display:flex; flex-wrap:wrap; gap:14px; margin: 4px 0 12px; font-size:.85rem; }
.legend span.b { display:inline-block; width:12px; height:12px; border-radius:4px; margin-right:6px; vertical-align:-1px; }
.kpi { background:#fff; border-radius:16px; padding:16px 18px; box-shadow: 0 4px 18px rgba(31,56,100,.08); }
.kpi .v { font-size:1.9rem; font-weight:800; color:#1F3864; line-height:1.1; }
.kpi .l { color:#7a8794; font-weight:600; font-size:.82rem; text-transform:uppercase; letter-spacing:.4px; }
.kpis { display:grid; grid-template-columns: repeat(4, minmax(0,1fr)); gap:16px; margin: 8px 0 14px; }
@media (max-width: 700px) { .kpis { grid-template-columns: repeat(2, minmax(0,1fr)); } }
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


# --------------------------------------------------------------------------- #
# Data loading
# --------------------------------------------------------------------------- #
def get_url() -> str:
    try:
        if "ROTA_URL" in st.secrets:
            return str(st.secrets["ROTA_URL"])
    except Exception:
        pass
    return os.environ.get("ROTA_URL", DEFAULT_URL)


def direct_download_url(url: str) -> str:
    """Turn a SharePoint / OneDrive share link into a direct-download link."""
    p = urlparse(url)
    host = p.netloc.lower()
    if "sharepoint.com" in host or "onedrive.live.com" in host:
        q = dict(parse_qsl(p.query, keep_blank_values=True))
        q["download"] = "1"
        return urlunparse(p._replace(query=urlencode(q)))
    return url


# Look like a real browser – SharePoint can answer 503 to unknown clients.
BROWSER_HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"),
    "Accept": ("text/html,application/xhtml+xml,application/xml;q=0.9,"
               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,*/*;q=0.8"),
    "Accept-Language": "en-US,en;q=0.9",
}


@st.cache_data(ttl=CACHE_SECONDS, show_spinner=False)
def fetch_remote(url: str) -> tuple[bytes, str]:
    last_err = None
    with requests.Session() as sess:  # session keeps cookies across SharePoint redirects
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
                        "Set the share link to 'Anyone with the link can view'."
                    )
                return r.content, datetime.now(TZ).strftime("%d %b %Y, %H:%M")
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


@st.cache_data(show_spinner=False)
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
    engineers = [e for _, e in eng_cols]
    if df.empty:
        raise ValueError("The Rota sheet has no shift codes entered yet.")
    return df, engineers


def load_data():
    """Return (bytes, source label, loaded-at text, error text)."""
    up = st.sidebar.file_uploader("Or upload the Excel file", type=["xlsx"],
                                  help="Use this if the SharePoint link is not publicly readable.")
    if up is not None:
        return up.getvalue(), "Uploaded file", datetime.now(TZ).strftime("%d %b %Y, %H:%M"), None
    err = None
    try:
        data, at = fetch_remote(get_url())
        return data, "SharePoint (live)", at, None
    except Exception as e:  # noqa: BLE001
        err = str(e)
    if LOCAL_FALLBACK.exists():
        return LOCAL_FALLBACK.read_bytes(), "Sample data (local fallback)", "—", err
    return None, "No data", "—", err


# --------------------------------------------------------------------------- #
# HTML helpers
# --------------------------------------------------------------------------- #
def esc(x) -> str:
    return html.escape(str(x))


def initials(name: str) -> str:
    p = name.split()
    return (p[0][0] + p[-1][0]).upper() if len(p) > 1 else name[:2].upper()


def card(code: str, names: list[str]) -> str:
    label, color, fg, icon = SHIFTS[code]
    if names:
        body = "".join(f'<div class="chip"><span class="av">{esc(initials(n))}</span>{esc(n)}</div>' for n in names)
    else:
        body = '<div class="empty">No one assigned</div>' if code in DUTY else '<div class="muted">—</div>'
    return (f'<div class="card" style="--accent:{color};--fg:{fg}"><div class="card-head">'
            f'<span class="ic">{icon}</span><span class="ttl">{label}</span><span class="cnt">{len(names)}</span></div>'
            f'<div class="chips">{body}</div></div>')


def legend() -> str:
    items = "".join(f'<span><span class="b" style="background:{c}"></span>{lab}</span>'
                    for lab, c, _, _ in SHIFTS.values())
    return f'<div class="legend">{items}</div>'


def day_table(df: pd.DataFrame, dates: list[pd.Timestamp], order: dict, today: pd.Timestamp) -> tuple[str, pd.DataFrame]:
    d = df.assign(o=df["engineer"].map(order)).sort_values(["date", "o"])
    by = {k: g["engineer"].tolist() for k, g in d.groupby(["date", "code"])}
    head = "<th>Date</th><th>Day</th>" + "".join(
        f'<th style="background:{SHIFTS[c][1]};color:{SHIFTS[c][2]}">{SHIFTS[c][0]}</th>' for c in SHIFTS)
    rows, export = [], []
    for dt in dates:
        cls = ' class="today"' if dt == today else ""
        tds = f'<td class="d">{dt:%d %b %Y}</td><td class="d">{dt:%a}</td>'
        rec = {"Date": dt.date(), "Day": f"{dt:%a}"}
        for c in SHIFTS:
            names = by.get((dt, c), [])
            rec[SHIFTS[c][0]] = ", ".join(names)
            if names:
                tds += "<td>" + "".join(f'<span class="mini">{esc(n)}</span>' for n in names) + "</td>"
            elif c in DUTY[:3]:
                tds += '<td class="gap">Not assigned</td>'
            else:
                tds += "<td>—</td>"
        rows.append(f"<tr{cls}>{tds}</tr>")
        export.append(rec)
    html_tbl = f'<div class="tbl-wrap"><table class="rota"><thead><tr>{head}</tr></thead><tbody>{"".join(rows)}</tbody></table></div>'
    return html_tbl, pd.DataFrame(export)


def matrix_table(df: pd.DataFrame, dates, engineers, today) -> str:
    lookup = {(r.date, r.engineer): r.code for r in df.itertuples()}
    head = "<th>Date</th><th>Day</th>" + "".join(f"<th>{esc(e)}</th>" for e in engineers)
    rows = []
    for dt in dates:
        cls = ' class="today"' if dt == today else ""
        tds = f'<td class="d">{dt:%d %b %Y}</td><td class="d">{dt:%a}</td>'
        for e in engineers:
            c = lookup.get((dt, e))
            if c:
                _, col, fg, _ = SHIFTS[c]
                tds += f'<td><span class="badge" style="background:{col};color:{fg}">{c}</span></td>'
            else:
                tds += '<td class="muted">·</td>'
        rows.append(f"<tr{cls}>{tds}</tr>")
    return f'<div class="tbl-wrap"><table class="rota"><thead><tr>{head}</tr></thead><tbody>{"".join(rows)}</tbody></table></div>'


# --------------------------------------------------------------------------- #
# App
# --------------------------------------------------------------------------- #
st.sidebar.markdown("### 🗓️ Rota Dashboard")
data, source, loaded_at, err = load_data()

if st.sidebar.button("🔄 Refresh data"):
    st.cache_data.clear()
    st.rerun()
st.sidebar.caption(f"**Source:** {source}  \n**Loaded:** {loaded_at}")
if err:
    with st.sidebar.expander("Why isn't the live link working?"):
        st.write(err)
        st.caption("Set the SharePoint file to 'Anyone with the link can view', or upload the file above.")

if data is None:
    st.error("No rota data available. Upload the Excel file in the sidebar or fix the share link.")
    st.stop()

try:
    df, engineers = parse_rota(data)
except Exception as e:  # noqa: BLE001
    st.error(f"Could not read the Rota sheet: {e}")
    st.stop()

order = {e: i for i, e in enumerate(engineers)}
now = datetime.now(TZ)
today = pd.Timestamp(now.date())
all_dates = sorted(df["date"].unique())
dmin, dmax = pd.Timestamp(all_dates[0]).date(), pd.Timestamp(all_dates[-1]).date()

hero_day = now.strftime("%A, %d %B %Y")
st.markdown(
    f'<div class="hero"><div><h1>{APP_TITLE}</h1><div class="sub">Plant operations · who is on duty, when</div></div>'
    f'<div class="pill">📅 {hero_day}</div></div>', unsafe_allow_html=True)
if source.startswith("Sample"):
    st.warning("Showing **sample data** – the live SharePoint link could not be read. See the sidebar for details.")

tab_today, tab_range, tab_matrix = st.tabs(["📍 Today / Day view", "📆 Date range", "👥 Roster & workload"])

# ---- Today / single day ----------------------------------------------------
with tab_today:
    default_day = min(max(now.date(), dmin), dmax)
    c1, c2 = st.columns([1, 3])
    with c1:
        pick = st.date_input("Showing day", value=default_day, min_value=dmin, max_value=dmax, format="DD/MM/YYYY")
    pick_ts = pd.Timestamp(pick)
    day = df[df["date"] == pick_ts].assign(o=lambda x: x["engineer"].map(order)).sort_values("o")
    names = {c: day.loc[day["code"] == c, "engineer"].tolist() for c in SHIFTS}
    on_duty = sum(len(names[c]) for c in DUTY)
    with c2:
        label = "Today" if pick == now.date() else pick_ts.strftime("%A, %d %B %Y")
        st.markdown(f'<div class="section" style="margin-top:28px">{label} · <span class="muted">{on_duty} engineer(s) on duty</span></div>',
                    unsafe_allow_html=True)
    if now.date() < dmin or now.date() > dmax:
        st.info(f"Today ({now:%d %b %Y}) is outside the dates in the rota sheet ({dmin:%d %b %Y} – {dmax:%d %b %Y}).")
    if day.empty:
        st.info("No rota entered for this day.")
    else:
        st.markdown('<div class="grid4">' + "".join(card(c, names[c]) for c in DUTY) + "</div>", unsafe_allow_html=True)
        st.markdown('<div class="grid2">' + "".join(card(c, names[c]) for c in OFF) + "</div>", unsafe_allow_html=True)

    st.markdown('<div class="section">Next 7 days at a glance</div>', unsafe_allow_html=True)
    nxt = [pd.Timestamp(d) for d in all_dates if pick_ts <= pd.Timestamp(d) <= pick_ts + pd.Timedelta(days=6)]
    if nxt:
        tbl, _ = day_table(df, nxt, order, today)
        st.markdown(tbl, unsafe_allow_html=True)

# ---- Date range ------------------------------------------------------------
with tab_range:
    monday = now.date() - timedelta(days=now.weekday())
    d0 = min(max(monday, dmin), dmax)
    d1 = min(d0 + timedelta(days=6), dmax)
    sel = st.date_input("Select a date range", value=(d0, d1), min_value=dmin, max_value=dmax, format="DD/MM/YYYY")
    if isinstance(sel, (tuple, list)):
        a, b = (sel[0], sel[1]) if len(sel) == 2 else (sel[0], sel[0])
    else:
        a = b = sel
    ra, rb = pd.Timestamp(a), pd.Timestamp(b)
    rng = df[(df["date"] >= ra) & (df["date"] <= rb)]
    dates = [pd.Timestamp(d) for d in all_dates if ra <= pd.Timestamp(d) <= rb]

    if not dates:
        st.info("No rota entries in the selected range.")
    else:
        gaps = sum(1 for d in dates if any(
            rng[(rng["date"] == d) & (rng["code"] == c)].empty for c in ("M", "E", "N")))
        leave_days = int((rng["code"] == "L").sum())
        st.markdown(
            '<div class="kpis">'
            f'<div class="kpi"><div class="v">{len(dates)}</div><div class="l">Days</div></div>'
            f'<div class="kpi"><div class="v">{len(engineers)}</div><div class="l">Engineers</div></div>'
            f'<div class="kpi"><div class="v">{gaps}</div><div class="l">Days with uncovered shift</div></div>'
            f'<div class="kpi"><div class="v">{leave_days}</div><div class="l">Leave days taken</div></div>'
            "</div>", unsafe_allow_html=True)
        st.markdown(legend(), unsafe_allow_html=True)
        tbl, export = day_table(rng, dates, order, today)
        st.markdown(tbl, unsafe_allow_html=True)
        st.download_button("⬇️ Download this range (CSV)", export.to_csv(index=False).encode(),
                           file_name=f"rota_{a:%Y%m%d}_{b:%Y%m%d}.csv", mime="text/csv")

# ---- Roster & workload -----------------------------------------------------
with tab_matrix:
    if not dates:
        st.info("Pick a date range in the previous tab first.")
    else:
        chosen = st.multiselect("Engineers", engineers, default=engineers)
        engs = [e for e in engineers if e in chosen]
        st.markdown(legend(), unsafe_allow_html=True)
        st.markdown('<div class="section">Roster matrix</div>', unsafe_allow_html=True)
        st.markdown(matrix_table(rng[rng["engineer"].isin(engs)], dates, engs, today), unsafe_allow_html=True)

        st.markdown('<div class="section">Workload in selected range</div>', unsafe_allow_html=True)
        cnt = (rng[rng["engineer"].isin(engs)].assign(Shift=lambda x: x["code"].map(lambda c: SHIFTS[c][0]))
               .groupby(["engineer", "Shift"]).size().reset_index(name="Days"))
        if cnt.empty:
            st.info("Nothing to chart.")
        else:
            chart = (alt.Chart(cnt).mark_bar(cornerRadiusTopRight=4, cornerRadiusBottomRight=4)
                     .encode(y=alt.Y("engineer:N", sort=engs, title=None),
                             x=alt.X("Days:Q", stack="zero", title="Days"),
                             color=alt.Color("Shift:N", legend=alt.Legend(orient="bottom", title=None),
                                             scale=alt.Scale(domain=[v[0] for v in SHIFTS.values()],
                                                             range=[v[1] for v in SHIFTS.values()])),
                             tooltip=["engineer", "Shift", "Days"])
                     .properties(width="container", height=max(180, 44 * len(engs))))
            st.altair_chart(chart)
            summary = cnt.pivot_table(index="engineer", columns="Shift", values="Days", fill_value=0)
            summary = summary.reindex(engs).reindex(columns=[v[0] for v in SHIFTS.values()], fill_value=0).fillna(0).astype(int)
            summary["Total"] = summary.sum(axis=1)
            st.dataframe(summary)

st.caption("Data is read from the “Rota” sheet and refreshes every 5 minutes (or press Refresh).")
