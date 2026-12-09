"""
Engineers Shift Rota Dashboard (Lightweight & Dark-Mode Compatible)

Layout:
- Clean single-page Home view showing Today's Shift Cards + 7-Day Glance
- Secondary views (Date Range, Full Matrix, Calendar Export, Admin Panel) neatly tucked at the bottom
- Hidden Admin Login (accessible via subtle bottom trigger or ?admin=1) unlocking:
    1) Workload Fairness analytics
    2) One-click Gmail auto-dispatch (Individual Schedule, Full Week Mon–Sun Rota, or Daily Team Rota)
- Author attribution footer: Created by "Waqar Ahmed Tunio (ahmed.waqar@agritech.com.pk)"
"""
from __future__ import annotations

import html
import os
from datetime import datetime, time as dtime, timedelta
from pathlib import Path

import pandas as pd
import streamlit as st

from rota_core import (
    APP_TITLE, DEFAULT_SHIFT_TIMES, DEFAULT_URL, DUTY, EMAIL_SENDER_NAME, OFF, SHIFTS, TZ,
    balance_flags, balance_score, build_email, build_ics, build_personal_email, build_range_email,
    build_weekly_email,
    download_bytes, names_by_code, parse_rota, send_email, workload_stats,
)
# Lightweight extras (rota_features.py): swaps, edits, coverage, auto-generate,
# weekly PDF. Pure pandas + stdlib — imported here, but the PDF is only built
# when the user clicks Download, so the home page stays fast.
from rota_features import (
    apply_overrides, approve_swap, build_weekly_pdf, build_weekly_print_html,
    coverage_alerts, create_swap, generate_rota, load_overrides, load_swaps,
    next_shift, reject_swap, rota_to_excel_bytes, save_overrides, save_swaps,
    set_override,
)

CACHE_SECONDS = 300
LOCAL_FALLBACK = Path(__file__).parent / "data" / "Rota.xlsx"

st.set_page_config(
    page_title=APP_TITLE,
    page_icon="🗓️",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# --------------------------------------------------------------------------- #
# Dark & Light Theme Adaptive CSS (Uses Streamlit native CSS variables)
# --------------------------------------------------------------------------- #
CSS = """
<style>
.block-container {
    padding-top: 1.2rem;
    padding-bottom: 2.5rem;
    max-width: 1220px;
}
#MainMenu, footer { visibility: hidden; }

/* Adaptive surfaces using Streamlit theme variables */
.hero {
    background: linear-gradient(125deg, #0f2342 0%, #1F3864 55%, #176b78 100%);
    color: #ffffff;
    padding: 20px 26px;
    border-radius: 14px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 12px;
    margin-bottom: 16px;
    border: 1px solid rgba(255,255,255,0.12);
}
.hero h1 {
    margin: 0;
    font-size: 1.55rem;
    font-weight: 700;
    color: #ffffff;
    padding: 0;
}
.hero .sub {
    opacity: 0.85;
    font-size: 0.9rem;
    margin-top: 3px;
    color: #e2e8f0;
}
.pill {
    background: rgba(255,255,255,0.15);
    border: 1px solid rgba(255,255,255,0.28);
    padding: 6px 14px;
    border-radius: 999px;
    font-weight: 600;
    font-size: 0.86rem;
    color: #ffffff;
}

.grid4 { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 14px; margin: 8px 0 14px 0; }
.grid2 { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 14px; margin: 0 0 10px 0; }
@media (max-width: 900px) { .grid4 { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
@media (max-width: 560px) { .grid4, .grid2 { grid-template-columns: 1fr; } }

.card {
    background: var(--secondary-background-color);
    color: var(--text-color);
    border-radius: 12px;
    padding: 15px 16px;
    border: 1px solid rgba(128, 128, 128, 0.22);
    border-top: 5px solid var(--accent);
    min-height: 132px;
}
.card-head { display: flex; align-items: center; gap: 8px; margin-bottom: 10px; }
.card .ic { font-size: 1.25rem; }
.card .ttl { font-weight: 700; font-size: 1rem; color: var(--text-color); flex: 1; }
.card .cnt {
    background: var(--accent);
    color: var(--fg);
    font-weight: 700;
    border-radius: 999px;
    min-width: 26px;
    height: 26px;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    font-size: 0.82rem;
    padding: 0 8px;
}
.chips { display: flex; flex-direction: column; gap: 7px; }
.chip {
    display: flex;
    align-items: center;
    gap: 9px;
    background: var(--background-color);
    border: 1px solid rgba(128, 128, 128, 0.18);
    border-radius: 9px;
    padding: 7px 11px;
    font-weight: 600;
    color: var(--text-color);
    font-size: 0.9rem;
}
.av {
    background: var(--accent);
    color: var(--fg);
    width: 28px;
    height: 28px;
    border-radius: 50%;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    font-size: 0.72rem;
    font-weight: 700;
    flex-shrink: 0;
}
.empty {
    color: #ef4444;
    background: rgba(239, 68, 68, 0.12);
    border: 1px solid rgba(239, 68, 68, 0.3);
    border-radius: 9px;
    padding: 8px 11px;
    font-weight: 600;
    font-size: 0.86rem;
}
.muted { opacity: 0.68; }
.section {
    font-weight: 700;
    font-size: 1.02rem;
    color: var(--text-color);
    margin: 16px 0 8px;
}

/* Adaptive Tables */
.tbl-wrap {
    overflow-x: auto;
    background: var(--secondary-background-color);
    border-radius: 12px;
    border: 1px solid rgba(128, 128, 128, 0.22);
}
table.rota {
    border-collapse: collapse;
    width: 100%;
    font-size: 0.88rem;
    color: var(--text-color);
}
table.rota th {
    padding: 10px 9px;
    text-align: center;
    font-weight: 700;
    background: #1F3864;
    color: #ffffff;
    white-space: nowrap;
}
table.rota td {
    padding: 8px 9px;
    border-bottom: 1px solid rgba(128, 128, 128, 0.16);
    text-align: center;
    vertical-align: middle;
    color: var(--text-color);
}
table.rota td.d {
    font-weight: 700;
    white-space: nowrap;
    background: rgba(128, 128, 128, 0.06);
}
table.rota tr.today td {
    background: rgba(59, 130, 246, 0.14);
}
table.rota td.gap {
    background: rgba(239, 68, 68, 0.14);
    color: #ef4444;
    font-weight: 700;
}
table.rota td.hi {
    background: rgba(245, 158, 11, 0.18);
    color: #d97706;
    font-weight: 700;
}
table.rota td.lo {
    background: rgba(59, 130, 246, 0.18);
    color: #3b82f6;
    font-weight: 700;
}
.mini {
    display: inline-block;
    background: var(--background-color);
    border: 1px solid rgba(128, 128, 128, 0.22);
    color: var(--text-color);
    border-radius: 6px;
    padding: 2px 8px;
    margin: 2px;
    font-weight: 500;
    white-space: nowrap;
}
.badge {
    display: inline-block;
    min-width: 26px;
    padding: 3px 0;
    border-radius: 6px;
    font-weight: 700;
    font-size: 0.8rem;
}
.legend { display: flex; flex-wrap: wrap; gap: 12px; margin: 4px 0 10px; font-size: 0.84rem; color: var(--text-color); }
.legend span.b { display: inline-block; width: 11px; height: 11px; border-radius: 3px; margin-right: 5px; vertical-align: -1px; }

.kpis { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 12px; margin: 8px 0 12px; }
@media (max-width: 700px) { .kpis { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
.kpi {
    background: var(--secondary-background-color);
    border: 1px solid rgba(128, 128, 128, 0.22);
    border-radius: 12px;
    padding: 13px 16px;
}
.kpi .v { font-size: 1.65rem; font-weight: 800; color: var(--text-color); line-height: 1.1; }
.kpi .l { opacity: 0.72; font-weight: 600; font-size: 0.78rem; text-transform: uppercase; letter-spacing: 0.4px; margin-top: 3px; }

.fair {
    display: flex;
    align-items: center;
    gap: 18px;
    background: var(--secondary-background-color);
    border: 1px solid rgba(128, 128, 128, 0.22);
    border-radius: 12px;
    padding: 15px 18px;
    margin: 8px 0 12px;
    flex-wrap: wrap;
}
.fair .score { font-size: 2.2rem; font-weight: 800; line-height: 1; }
.fair .desc { opacity: 0.85; font-size: 0.88rem; max-width: 640px; }

.app-footer {
    margin-top: 28px;
    padding-top: 14px;
    border-top: 1px solid rgba(128, 128, 128, 0.22);
    display: flex;
    flex-direction: column;
    justify-content: center;
    align-items: center;
    text-align: center;
    gap: 4px;
    font-size: 0.84rem;
    opacity: 0.85;
}
.app-footer a { color: var(--text-color); font-weight: 700; }
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


# --------------------------------------------------------------------------- #
# Helpers & Cached Loaders
# --------------------------------------------------------------------------- #
def secret(name: str, default: str = "") -> str:
    try:
        if name in st.secrets:
            return str(st.secrets[name])
    except Exception:
        pass
    return os.environ.get(name, default)


@st.cache_data(ttl=CACHE_SECONDS, show_spinner=False)
def fetch_remote(url: str) -> tuple[bytes, str]:
    return download_bytes(url), datetime.now(TZ).strftime("%d %b %Y, %H:%M")


@st.cache_data(show_spinner=False)
def parse_cached(data: bytes):
    return parse_rota(data)


def load_data():
    up = st.sidebar.file_uploader("Upload Excel file (.xlsx)", type=["xlsx"])
    if up is not None:
        return up.getvalue(), "Uploaded file", datetime.now(TZ).strftime("%d %b %Y, %H:%M"), None
    err = None
    try:
        data, at = fetch_remote(secret("ROTA_URL", DEFAULT_URL))
        return data, "SharePoint (live)", at, None
    except Exception as e:
        err = str(e)
    if LOCAL_FALLBACK.exists():
        return LOCAL_FALLBACK.read_bytes(), "Local fallback (data/Rota.xlsx)", "—", err
    return None, "No data", "—", err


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
    return (
        f'<div class="card" style="--accent:{color};--fg:{fg}"><div class="card-head">'
        f'<span class="ic">{icon}</span><span class="ttl">{label}</span><span class="cnt">{len(names)}</span></div>'
        f'<div class="chips">{body}</div></div>'
    )


def legend() -> str:
    items = "".join(
        f'<span><span class="b" style="background:{c}"></span>{lab}</span>'
        for lab, c, _, _ in SHIFTS.values()
    )
    return f'<div class="legend">{items}</div>'


def day_table(df: pd.DataFrame, dates: list, order: dict, today: pd.Timestamp):
    d = df.assign(o=df["engineer"].map(order)).sort_values(["date", "o"])
    by = {k: g["engineer"].tolist() for k, g in d.groupby(["date", "code"])}
    head = "<th>Date</th><th>Day</th>" + "".join(
        f'<th style="background:{SHIFTS[c][1]};color:{SHIFTS[c][2]}">{SHIFTS[c][0]}</th>' for c in SHIFTS
    )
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
    tbl = f'<div class="tbl-wrap"><table class="rota"><thead><tr>{head}</tr></thead><tbody>{"".join(rows)}</tbody></table></div>'
    return tbl, pd.DataFrame(export)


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


def fairness_table(stats: pd.DataFrame) -> str:
    flags = {m: balance_flags(stats[m]) for m in ("Duty days", "Night", "Weekend duty")}
    cols = ["Duty days", "Morning", "Evening", "Night", "General", "Weekend duty", "Longest streak", "Rest", "On leave"]
    head = "<th style='text-align:left'>Engineer</th>" + "".join(f"<th>{c}</th>" for c in cols)
    rows = ""
    for i, r in stats.reset_index(drop=True).iterrows():
        tds = f'<td class="d" style="text-align:left">{esc(r["Engineer"])}</td>'
        for c in cols:
            f = flags.get(c, ["ok"] * len(stats))[i]
            cls = {"high": ' class="hi"', "low": ' class="lo"'}.get(f, "")
            tds += f"<td{cls}>{int(r[c])}</td>"
        rows += f"<tr>{tds}</tr>"
    return f'<div class="tbl-wrap"><table class="rota"><thead><tr>{head}</tr></thead><tbody>{rows}</tbody></table></div>'


# --------------------------------------------------------------------------- #
# Session state for Admin authentication & Gmail credentials
# --------------------------------------------------------------------------- #
if "is_admin" not in st.session_state:
    st.session_state["is_admin"] = False
if "show_admin_login" not in st.session_state:
    st.session_state["show_admin_login"] = st.query_params.get("admin") == "1"

# Engineer email directory — used for individual schedules and as the
# default recipient list for team rota emails.
DEFAULT_EMAIL_MAP = {
    "Waqar Ahmed": "ahmed.waqar@pafl.com.pk",
    "Muhammad Aaliyan": "muhammad.aaliyan@pafl.com.pk",
    "Hammad Ahmad": "hammad.ahmad@pafl.com.pk",
    "Noor Khan": "noor.khan@pafl.com.pk",
    "Azaam Azfar": "azaam.azfar@pafl.com.pk",
    "Ihsaan Iqbal": "ihsaan.iqbal@pafl.com.pk",
}
# All engineers, in rota order — the default "To" for team rota emails.
TEAM_EMAILS = ", ".join(DEFAULT_EMAIL_MAP.values())

# --------------------------------------------------------------------------- #
# Sidebar (Minimal data source controls)
# --------------------------------------------------------------------------- #
st.sidebar.markdown("### 🗓️ Rota Settings")
data, source, loaded_at, err = load_data()
if st.sidebar.button("🔄 Refresh rota"):
    st.cache_data.clear()
    st.rerun()
st.sidebar.caption(f"**Source:** {source}  \n**Loaded:** {loaded_at}")
if err:
    with st.sidebar.expander("Connection details"):
        st.write(err)

if data is None:
    st.error("No rota data available. Upload the Excel file in the sidebar or verify the share link.")
    st.stop()

try:
    df, engineers = parse_cached(data)
except Exception as e:
    st.error(f"Could not read the Rota sheet: {e}")
    st.stop()

# Lightweight overrides: in-app edits + approved swaps, stored as small JSON
# files and applied on top of the Excel rota. Export an updated Excel from
# the Edit tab to make them permanent in SharePoint.
_overrides = load_overrides()
_swaps = load_swaps()
if _overrides:
    df = apply_overrides(df, _overrides)
if st.session_state.get("generated_df") is not None:
    df, engineers = st.session_state["generated_df"], engineers

order = {e: i for i, e in enumerate(engineers)}
now = datetime.now(TZ)
today = pd.Timestamp(now.date())
all_dates = sorted(df["date"].unique())
dmin, dmax = pd.Timestamp(all_dates[0]).date(), pd.Timestamp(all_dates[-1]).date()

# =========================================================================== #
# 1. CLEAN SINGLE-PAGE HOME VIEW (No top tabs cluttering the initial load)
# =========================================================================== #
st.markdown(
    f'<div class="hero"><div><h1>{APP_TITLE}</h1>'
    f'<div class="sub">Plant Operations · Live Shift Schedule</div></div>'
    f'<div class="pill">📅 {now:%A, %d %B %Y}</div></div>',
    unsafe_allow_html=True,
)

c1, c2 = st.columns([1, 3])
with c1:
    default_day = min(max(now.date(), dmin), dmax)
    pick = st.date_input("Select Date", value=default_day, min_value=dmin, max_value=dmax, format="DD/MM/YYYY")

pick_ts = pd.Timestamp(pick)
names = names_by_code(df, pick_ts, order)
day_has_data = any(names[c] for c in SHIFTS)
on_duty = sum(len(names[c]) for c in DUTY)

with c2:
    label = "Today" if pick == now.date() else pick_ts.strftime("%A, %d %B %Y")
    st.markdown(
        f'<div class="section" style="margin-top:28px">{label} · <span class="muted">{on_duty} engineer(s) on duty</span></div>',
        unsafe_allow_html=True,
    )

if not day_has_data:
    st.info("No rota entries found for this date.")
else:
    st.markdown('<div class="grid4">' + "".join(card(c, names[c]) for c in DUTY) + "</div>", unsafe_allow_html=True)
    st.markdown('<div class="grid2">' + "".join(card(c, names[c]) for c in OFF) + "</div>", unsafe_allow_html=True)

st.markdown('<div class="section">Next 7 Days Overview</div>', unsafe_allow_html=True)
nxt = [pd.Timestamp(d) for d in all_dates if pick_ts <= pd.Timestamp(d) <= pick_ts + pd.Timedelta(days=6)]
if nxt:
    tbl, _ = day_table(df, nxt, order, today)
    st.markdown(tbl, unsafe_allow_html=True)

# Coverage alerts for the next 7 days — cheap check, shown only if there is a gap
_week_alerts = coverage_alerts(df, pick_ts, pick_ts + pd.Timedelta(days=6))
if _week_alerts:
    st.warning("⚠️ Coverage alert — " + " · ".join(a["text"] for a in _week_alerts[:3]))
else:
    st.success("✓ All Morning / Evening / Night shifts covered for the next 7 days.")

# =========================================================================== #
# 2. BOTTOM TABS (Secondary views shifted cleanly below the main home screen)
# =========================================================================== #
st.markdown("---")
bottom_tab_labels = ["📆 Date Range & CSV", "👥 Full Roster Matrix", "📅 Calendar Export (.ics)", "🛠️ More Tools"]
if st.session_state["is_admin"]:
    bottom_tab_labels.append("🔐 Admin: Fairness & Auto-Email")

bottom_tabs = st.tabs(bottom_tab_labels)

# ---- Bottom Tab 1: Date Range ---------------------------------------------
with bottom_tabs[0]:
    monday = now.date() - timedelta(days=now.weekday())
    d0 = min(max(monday, dmin), dmax)
    d1 = min(d0 + timedelta(days=6), dmax)
    sel = st.date_input("Select date range", value=(d0, d1), min_value=dmin, max_value=dmax, format="DD/MM/YYYY", key="rng_in")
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
        gaps = sum(1 for d in dates if any(rng[(rng["date"] == d) & (rng["code"] == c)].empty for c in ("M", "E", "N")))
        leave_days = int((rng["code"] == "L").sum())
        st.markdown(
            '<div class="kpis">'
            f'<div class="kpi"><div class="v">{len(dates)}</div><div class="l">Days</div></div>'
            f'<div class="kpi"><div class="v">{len(engineers)}</div><div class="l">Engineers</div></div>'
            f'<div class="kpi"><div class="v">{gaps}</div><div class="l">Uncovered Shifts</div></div>'
            f'<div class="kpi"><div class="v">{leave_days}</div><div class="l">Leave Days</div></div>'
            "</div>",
            unsafe_allow_html=True,
        )
        st.markdown(legend(), unsafe_allow_html=True)
        tbl, export = day_table(rng, dates, order, today)
        st.markdown(tbl, unsafe_allow_html=True)
        st.download_button(
            "⬇️ Download CSV",
            export.to_csv(index=False).encode(),
            file_name=f"rota_{a:%Y%m%d}_{b:%Y%m%d}.csv",
            mime="text/csv",
        )

# ---- Bottom Tab 2: Full Roster Matrix -------------------------------------
with bottom_tabs[1]:
    if not dates:
        st.info("Select a valid date range in the Date Range tab.")
    else:
        chosen = st.multiselect("Filter engineers", engineers, default=engineers)
        engs = [e for e in engineers if e in chosen]
        st.markdown(legend(), unsafe_allow_html=True)
        st.markdown(matrix_table(rng[rng["engineer"].isin(engs)], dates, engs, today), unsafe_allow_html=True)

# ---- Bottom Tab 3: Calendar Export (.ics) ---------------------------------
with bottom_tabs[2]:
    cc1, cc2 = st.columns(2)
    with cc1:
        who = st.selectbox("Engineer", ["All engineers"] + engineers)
    with cc2:
        cs = st.date_input(
            "Export dates",
            value=(min(max(now.date(), dmin), dmax), dmax),
            min_value=dmin,
            max_value=dmax,
            format="DD/MM/YYYY",
            key="ics_range",
        )
    if isinstance(cs, (tuple, list)):
        ca, cb = (cs[0], cs[1]) if len(cs) == 2 else (cs[0], cs[0])
    else:
        ca = cb = cs

    oc1, oc2 = st.columns(2)
    with oc1:
        inc_off = st.checkbox("Include Rest & Leave days", value=False)
    with oc2:
        remind = st.selectbox(
            "Reminder before shift",
            [0, 15, 30, 60, 120],
            index=3,
            format_func=lambda m: "None" if m == 0 else f"{m} minutes",
        )

    times: dict = {}
    with st.expander("Shift timings"):
        for code in DUTY:
            t0, t1 = DEFAULT_SHIFT_TIMES[code]
            x1, x2 = st.columns(2)
            h0, m0 = map(int, t0.split(":"))
            h1, m1 = map(int, t1.split(":"))
            s0 = x1.time_input(f"{SHIFTS[code][0]} start", value=dtime(h0, m0), step=900, key=f"t0_{code}")
            s1 = x2.time_input(f"{SHIFTS[code][0]} end", value=dtime(h1, m1), step=900, key=f"t1_{code}")
            times[code] = (s0.strftime("%H:%M"), s1.strftime("%H:%M"))

    ics_engs = engineers if who == "All engineers" else [who]
    ics = build_ics(df, ics_engs, ca, cb, times, include_off=inc_off, reminder_min=remind)
    n_events = ics.decode().count("BEGIN:VEVENT")
    fname = ("team" if who == "All engineers" else who.replace(" ", "_").lower()) + f"_shifts_{ca:%Y%m%d}_{cb:%Y%m%d}.ics"
    st.download_button(
        f"📥 Download Calendar ({n_events} events)",
        ics,
        file_name=fname,
        mime="text/calendar",
        disabled=n_events == 0,
    )

# ---- Bottom Tab 4: More Tools (My Shifts, Swaps, Edit, Auto-Generate, PDF, Coverage) ----
with bottom_tabs[3]:
    tool_subs = st.tabs(["👤 My Shifts", "🔁 Shift Swaps", "✏️ Edit Rota", "🤖 Auto-Generate", "📄 Weekly PDF", "⚠️ Coverage"])

    # --- My Shifts: personal view + countdown + reminders ---
    with tool_subs[0]:
        me = st.selectbox("Select your name", engineers, key="my_eng")
        ns = next_shift(df, me, datetime.now(TZ).replace(tzinfo=None))
        if ns:
            nd, ncode, hrs = ns
            label, _, _, _ = SHIFTS[ncode]
            if hrs >= 0:
                st.info(f"⏰ Next shift: **{label}** on **{nd:%A, %d %B %Y}** — in **{hrs:.0f} hours**.")
            else:
                st.info(f"⏰ On duty now / today: **{label}** on **{nd:%A, %d %B %Y}**.")
        else:
            st.info("No upcoming duty shift found for this engineer.")
        my_df = df[(df["engineer"] == me)].sort_values("date")
        my_range = st.date_input("Show my shifts", value=(min(max(now.date(), dmin), dmax), min(max(now.date(), dmin) + timedelta(days=13), dmax)), min_value=dmin, max_value=dmax, format="DD/MM/YYYY", key="my_range")
        if isinstance(my_range, (tuple, list)):
            ma, mb = (my_range[0], my_range[1]) if len(my_range) == 2 else (my_range[0], my_range[0])
        else:
            ma = mb = my_range
        my_show = my_df[(my_df["date"] >= pd.Timestamp(ma)) & (my_df["date"] <= pd.Timestamp(mb))]
        if not my_show.empty:
            st.markdown(day_table(df[df["engineer"] == me], [pd.Timestamp(d) for d in my_show["date"].unique()], order, today)[0], unsafe_allow_html=True)
            st.caption("Tip: use the Calendar Export tab to download your shifts as .ics — set a reminder there (e.g. 60 minutes before) so your phone reminds you.")
        else:
            st.info("No shifts in the selected range.")

    # --- Shift Swaps ---
    with tool_subs[1]:
        st.caption("Request a swap for one day. An admin approves it in the Admin tab — approved swaps update the rota everywhere (dashboard, emails, .ics).")
        s_col1, s_col2, s_col3 = st.columns(3)
        with s_col1:
            swap_from = st.selectbox("You are", engineers, key="swap_from")
        with s_col2:
            swap_to = st.selectbox("Swap with", [e for e in engineers if e != swap_from], key="swap_to")
        with s_col3:
            swap_day = st.date_input("Swap date", value=min(max(now.date(), dmin), dmax), min_value=dmin, max_value=dmax, format="DD/MM/YYYY", key="swap_day")
        if st.button("🔁 Request swap", key="swap_req_btn"):
            _sw = load_swaps()
            _sw.append(create_swap(_sw, swap_day, swap_from, swap_to))
            save_swaps(_sw)
            st.success(f"Swap requested: {swap_from} ↔ {swap_to} on {swap_day:%d %b %Y}. Waiting for admin approval.")
            st.rerun()
        st.markdown("**Requests**")
        _all_swaps = load_swaps()
        if not _all_swaps:
            st.caption("No swap requests yet.")
        for s in reversed(_all_swaps):
            c1, c2, c3 = st.columns([3, 1, 2])
            with c1:
                st.write(f"{s['date']} — {s['from_engineer']} ↔ {s['to_engineer']} · **{s['status']}**")
            with c2:
                if s["status"] == "pending" and st.session_state["is_admin"]:
                    if st.button("Approve", key=f"swap_ok_{s['id']}"):
                        _ov = load_overrides()
                        _ov, _sw2, _msg = approve_swap(df, load_swaps(), _ov, s["id"])
                        save_overrides(_ov); save_swaps(_sw2)
                        st.success(_msg); st.rerun()
            with c3:
                if s["status"] == "pending" and st.session_state["is_admin"]:
                    if st.button("Reject", key=f"swap_no_{s['id']}"):
                        save_swaps(reject_swap(load_swaps(), s["id"]))
                        st.rerun()
        if not st.session_state["is_admin"]:
            st.caption("Admin approval: unlock Admin (· button below) to approve / reject.")

    # --- Edit Rota (admin only) ---
    with tool_subs[2]:
        if not st.session_state["is_admin"]:
            st.info("🔐 In-app editing is admin-only. Unlock Admin with the · button at the bottom-right first.")
        else:
            st.caption("Change one cell. It is saved as an override on top of the Excel rota — export the updated Excel below to make it permanent in SharePoint.")
            e_col1, e_col2, e_col3, e_col4 = st.columns(4)
            with e_col1:
                edit_day = st.date_input("Date", value=min(max(now.date(), dmin), dmax), min_value=dmin, max_value=dmax, format="DD/MM/YYYY", key="edit_day")
            with e_col2:
                edit_eng = st.selectbox("Engineer", engineers, key="edit_eng")
            with e_col3:
                cur = df[(df["date"] == pd.Timestamp(edit_day)) & (df["engineer"] == edit_eng)]
                cur_code = cur.iloc[0]["code"] if not cur.empty else "M"
                edit_code = st.selectbox("New shift", list(SHIFTS.keys()), index=list(SHIFTS.keys()).index(cur_code), format_func=lambda c: SHIFTS[c][0], key="edit_code")
            with e_col4:
                st.write("")
                if st.button("💾 Save change", key="edit_save_btn"):
                    _ov = set_override(df, load_overrides(), edit_day, edit_eng, edit_code)
                    save_overrides(_ov)
                    st.success(f"Saved: {edit_eng} on {edit_day:%d %b %Y} → {SHIFTS[edit_code][0]}.")
                    st.rerun()
            _ov_list = load_overrides()
            if _ov_list:
                st.markdown("**Saved edits / approved swaps**")
                for o in _ov_list:
                    st.write(f"{o['date']} — {o['engineer']}: {SHIFTS[o['code']][0]}")
                if st.button("↩️ Clear all edits", key="edit_clear_btn"):
                    save_overrides([])
                    st.rerun()
            st.download_button("⬇️ Export updated Excel (rota with edits)", rota_to_excel_bytes(df, engineers), file_name="Rota_updated.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    # --- Auto-Generate ---
    with tool_subs[3]:
        st.caption("Builds a fair rotating rota — each engineer steps M → E → N → G → Rest → Rest, starting at a different offset, so every day is covered and nights are shared evenly. Download it as Excel and upload it to SharePoint as the new source, or preview it here.")
        g_col1, g_col2 = st.columns(2)
        with g_col1:
            gen_start = st.date_input("Start date", value=min(max(now.date() + timedelta(days=1), dmin), dmax) if dmax > now.date() else dmin, min_value=dmin, max_value=dmax, format="DD/MM/YYYY", key="gen_start")
        with g_col2:
            gen_days = st.selectbox("How many days?", [7, 14, 28, 56], index=2, key="gen_days")
        gen_df = generate_rota(engineers, pd.Timestamp(gen_start), days=int(gen_days))
        st.markdown(day_table(gen_df, [pd.Timestamp(d) for d in sorted(gen_df["date"].unique())[:7]], order, today)[0], unsafe_allow_html=True)
        st.caption("Showing the first 7 days above — the download has the full period.")
        g1, g2, g3 = st.columns(3)
        with g1:
            st.download_button("⬇️ Download Excel", rota_to_excel_bytes(gen_df, engineers), file_name=f"Rota_generated_{gen_start:%Y%m%d}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="gen_xlsx")
        with g2:
            _exp = gen_df.copy(); _exp["date"] = _exp["date"].dt.date
            st.download_button("⬇️ Download CSV", _exp.to_csv(index=False).encode(), file_name=f"Rota_generated_{gen_start:%Y%m%d}.csv", mime="text/csv", key="gen_csv")
        with g3:
            if st.button("👀 Preview in dashboard", key="gen_preview_btn"):
                st.session_state["generated_df"] = gen_df
                st.rerun()
        if st.session_state.get("generated_df") is not None:
            if st.button("✕ Clear preview — back to Excel rota", key="gen_clear_btn"):
                st.session_state["generated_df"] = None
                st.rerun()

    # --- Weekly PDF ---
    with tool_subs[4]:
        st.caption("One-page weekly rota for the notice board. Built only when you click Download — no heavy library is loaded on the home page.")
        pdf_monday = st.date_input("Week starting (Monday)", value=min(max(now.date() - timedelta(days=now.weekday()), dmin), dmax), min_value=dmin, max_value=dmax, format="DD/MM/YYYY", key="pdf_monday")
        pdf_mon = pd.Timestamp(pdf_monday) - pd.Timedelta(days=pd.Timestamp(pdf_monday).weekday())
        st.caption(f"Week: **Monday, {pdf_mon:%d %b %Y}** to **Sunday, {pdf_mon + timedelta(days=6):%d %b %Y}**")
        try:
            pdf_bytes = build_weekly_pdf(df, engineers, pdf_mon)
            st.download_button("📄 Download Weekly PDF", pdf_bytes, file_name=f"Weekly_Rota_{pdf_mon:%Y%m%d}.pdf", mime="application/pdf")
        except Exception as e:
            st.error(f"PDF could not be built: {e}")
        st.download_button("🖨️ Download printable HTML (Print → Save as PDF)", build_weekly_print_html(df, engineers, pdf_mon).encode(), file_name=f"Weekly_Rota_{pdf_mon:%Y%m%d}.html", mime="text/html")

    # --- Coverage ---
    with tool_subs[5]:
        cov_range = st.date_input("Check coverage", value=(min(max(now.date(), dmin), dmax), min(max(now.date() + timedelta(days=6), dmin), dmax)), min_value=dmin, max_value=dmax, format="DD/MM/YYYY", key="cov_range")
        if isinstance(cov_range, (tuple, list)):
            ca, cb = (cov_range[0], cov_range[1]) if len(cov_range) == 2 else (cov_range[0], cov_range[0])
        else:
            ca = cb = cov_range
        cov = coverage_alerts(df, pd.Timestamp(ca), pd.Timestamp(cb))
        if not cov:
            st.success("✓ No coverage problems in this range — every Morning / Evening / Night shift is assigned, and no one has 3+ nights in a row.")
        else:
            for a in cov:
                st.warning(f"⚠️ {a['text']}")


# ---- Bottom Tab 5 (ADMIN ONLY): Workload Fairness & Instant Gmail Sender ---
if st.session_state["is_admin"]:
    with bottom_tabs[4]:
        admin_sub1, admin_sub2 = st.tabs(["⚖️ Workload Fairness", "✉️ Instant Gmail Dispatch"])

        # --- Subtab A: Workload Fairness
        with admin_sub1:
            fsel = st.date_input(
                "Analysis period",
                value=(dmin, dmax),
                min_value=dmin,
                max_value=dmax,
                format="DD/MM/YYYY",
                key="fair_range",
            )
            if isinstance(fsel, (tuple, list)):
                fa, fb = (fsel[0], fsel[1]) if len(fsel) == 2 else (fsel[0], fsel[0])
            else:
                fa = fb = fsel
            stats = workload_stats(df, engineers, fa, fb)
            if stats.empty:
                st.info("No rota entries in this period.")
            else:
                score = balance_score(stats)
                if score is not None:
                    tone, word = (
                        ("#2E8B57", "Well balanced") if score >= 85
                        else ("#D98E04", "Fairly balanced") if score >= 70
                        else ("#C0392B", "Uneven")
                    )
                    st.markdown(
                        f'<div class="fair"><div><div class="score" style="color:{tone}">{score:.0f}<span style="font-size:1rem"> / 100</span></div>'
                        f'<div style="font-weight:700;color:{tone}">{word}</div></div>'
                        '<div class="desc"><b>Balance score</b> compares duty days (40%), night shifts (40%), and '
                        'weekend duty (20%) across engineers. Highlighted cells indicate >20% deviation from team average.</div></div>',
                        unsafe_allow_html=True,
                    )
                st.markdown(fairness_table(stats), unsafe_allow_html=True)

                metric = st.selectbox("Compare metric", ["Duty days", "Night", "Weekend duty", "Longest streak"], index=0)
                st.bar_chart(stats.set_index("Engineer")[metric], height=260)

        # --- Subtab B: One-Click Gmail Dispatch
        with admin_sub2:
            st.markdown("#### Quick Auto-Email via Gmail")
            st.caption(
                f"Emails are sent with display name **{EMAIL_SENDER_NAME}**. "
                "Enter your Gmail address & Google App Password below (or store in `.streamlit/secrets.toml` as `SMTP_USER` and `SMTP_PASSWORD`)."
            )

            g1, g2 = st.columns(2)
            with g1:
                gmail_user = st.text_input(
                    "Sender Gmail Address",
                    value=st.session_state.get("gmail_user", secret("SMTP_USER", "")),
                    placeholder="e.g. urea.leave@gmail.com",
                    key="gmail_user_in",
                )
            with g2:
                gmail_pass = st.text_input(
                    "Gmail App Password (16 chars)",
                    value=st.session_state.get("gmail_pass", secret("SMTP_PASSWORD", "")),
                    type="password",
                    help="Generate an App Password in Google Account → Security → 2-Step Verification → App passwords.",
                    key="gmail_pass_in",
                )
            st.session_state["gmail_user"] = gmail_user.strip()
            st.session_state["gmail_pass"] = gmail_pass.strip()

            st.markdown("---")
            mode = st.radio(
                "Email Type",
                [
                    "Full Week Team Rota (Monday to Sunday)",
                    "Custom Date Range Team Rota",
                    "Individual Engineer Schedule",
                    "Full Daily Team Rota",
                ],
                horizontal=True,
            )

            default_monday = min(max(now.date() - timedelta(days=now.weekday()), dmin), dmax)
            app_url = secret("APP_URL")

            if mode.startswith("Individual"):
                e_col1, e_col2 = st.columns([1.3, 1.5])
                with e_col1:
                    selected_eng = st.selectbox("Select Engineer", ["— Custom / Manual Email —"] + engineers)
                with e_col2:
                    default_to = DEFAULT_EMAIL_MAP.get(selected_eng, "") if selected_eng != "— Custom / Manual Email —" else ""
                    recipient_input = st.text_input(
                        "Engineer Name or Email Address",
                        value=default_to,
                        placeholder="e.g. engineer@agritech.com.pk",
                    )
                ind_range = st.date_input(
                    "Select dates",
                    value=(default_monday, min(default_monday + timedelta(days=6), dmax)),
                    min_value=dmin,
                    max_value=dmax,
                    format="DD/MM/YYYY",
                    key="admin_ind_range",
                )
                if isinstance(ind_range, (tuple, list)):
                    ind_a, ind_b = (ind_range[0], ind_range[1]) if len(ind_range) == 2 else (ind_range[0], ind_range[0])
                else:
                    ind_a = ind_b = ind_range
                ind_days = (ind_b - ind_a).days + 1
                st.caption(f"Selected: **{ind_a:%A, %d %b %Y}** to **{ind_b:%A, %d %b %Y}** ({ind_days} day{'s' if ind_days != 1 else ''})")

                target_name = selected_eng if selected_eng != "— Custom / Manual Email —" else (recipient_input.strip() or "Engineer")
                subj, txt_body, html_body = build_personal_email(df, target_name, pd.Timestamp(ind_a), days=ind_days, app_url=app_url or None)

            elif mode.startswith("Custom Date Range"):
                r_col1, r_col2 = st.columns([1.8, 1])
                with r_col1:
                    recipient_input = st.text_input(
                        "Recipient Email Address(es) (comma-separated)",
                        value=secret("MAIL_TO", TEAM_EMAILS),
                        placeholder="e.g. team@agritech.com.pk, engineer@agritech.com.pk",
                        key="admin_range_to",
                    )
                with r_col2:
                    st.caption("Pick any start and end date below (up to 31 days).")
                range_sel = st.date_input(
                    "Select dates",
                    value=(default_monday, min(default_monday + timedelta(days=6), dmax)),
                    min_value=dmin,
                    max_value=dmax,
                    format="DD/MM/YYYY",
                    key="admin_range_date",
                )
                if isinstance(range_sel, (tuple, list)):
                    range_a, range_b = (range_sel[0], range_sel[1]) if len(range_sel) == 2 else (range_sel[0], range_sel[0])
                else:
                    range_a = range_b = range_sel
                range_days = (range_b - range_a).days + 1
                if range_days > 31:
                    st.warning("That range is over 31 days, so the email will cover only the first 31 days.")
                    range_b = range_a + timedelta(days=30)
                    range_days = 31
                st.caption(f"Selected: **{range_a:%A, %d %b %Y}** to **{range_b:%A, %d %b %Y}** ({range_days} day{'s' if range_days != 1 else ''})")

                subj, txt_body, html_body = build_range_email(df, engineers, pd.Timestamp(range_a), pd.Timestamp(range_b), app_url or None)

            elif mode.startswith("Full Week"):
                w_col1, w_col2 = st.columns([1.8, 1])
                with w_col1:
                    recipient_input = st.text_input(
                        "Recipient Email Address(es) (comma-separated)",
                        value=secret("MAIL_TO", TEAM_EMAILS),
                        placeholder="e.g. team@agritech.com.pk, engineer@agritech.com.pk",
                    )
                with w_col2:
                    send_date = st.date_input(
                        "Week Starting (Monday)",
                        value=default_monday,
                        min_value=dmin,
                        max_value=dmax,
                        format="DD/MM/YYYY",
                        key="admin_wk_date",
                    )
                wk_monday = send_date - timedelta(days=send_date.weekday())
                if send_date != wk_monday:
                    st.caption(f"Aligned to week: **Monday, {wk_monday:%d %b %Y}** to **Sunday, {wk_monday + timedelta(days=6):%d %b %Y}**")

                subj, txt_body, html_body = build_weekly_email(df, engineers, pd.Timestamp(wk_monday), app_url or None)

            else:
                d_col1, d_col2 = st.columns([1.8, 1])
                with d_col1:
                    recipient_input = st.text_input(
                        "Recipient Email Address(es) (comma-separated)",
                        value=secret("MAIL_TO", TEAM_EMAILS),
                        placeholder="e.g. team@agritech.com.pk, engineer@agritech.com.pk",
                    )
                with d_col2:
                    send_date = st.date_input(
                        "Rota Date",
                        value=min(max(now.date(), dmin), dmax),
                        min_value=dmin,
                        max_value=dmax,
                        format="DD/MM/YYYY",
                        key="admin_day_date",
                    )
                subj, txt_body, html_body = build_email(df, engineers, pd.Timestamp(send_date), app_url or None)

            # Resolve recipient email if user typed a known name
            resolved_email = recipient_input.strip()
            if resolved_email and "@" not in resolved_email:
                matched = next((v for k, v in DEFAULT_EMAIL_MAP.items() if k.lower() == resolved_email.lower()), "")
                if matched:
                    resolved_email = matched

            with st.expander("Preview Email Design", expanded=True):
                st.caption(f"**From:** {EMAIL_SENDER_NAME} <{st.session_state['gmail_user'] or 'sender@gmail.com'}>  |  **To:** {resolved_email or '(enter email above)'}  |  **Subject:** {subj}")
                st.markdown(html_body, unsafe_allow_html=True)

            if st.button("📨 Send Email Now", type="primary"):
                if not st.session_state["gmail_user"] or not st.session_state["gmail_pass"]:
                    st.error("Please enter your Gmail address and Gmail App Password above.")
                elif not resolved_email or "@" not in resolved_email:
                    st.error("Please enter a valid recipient email address.")
                else:
                    recipients = [x.strip() for x in resolved_email.split(",") if x.strip()]
                    smtp_cfg = {
                        "host": "smtp.gmail.com",
                        "port": 587,
                        "user": st.session_state["gmail_user"],
                        "password": st.session_state["gmail_pass"],
                        "sender": st.session_state["gmail_user"],
                        "sender_name": EMAIL_SENDER_NAME,
                    }
                    try:
                        with st.spinner("Sending via Gmail..."):
                            send_email(smtp_cfg, recipients, subj, txt_body, html_body)
                        st.success(f"Email successfully sent as '{EMAIL_SENDER_NAME}' to {', '.join(recipients)}!")
                    except Exception as e:
                        st.error(f"Gmail send failed: {e}")

# =========================================================================== #
# 3. FOOTER WITH AUTHOR ATTRIBUTION & DISCREET ADMIN TRIGGER
# =========================================================================== #
st.markdown(
    '<div class="app-footer">'
    '<div>Created by <a href="https://www.linkedin.com/in/wikitunio" target="_blank">Waqar Ahmed Tunio</a> '
    '(<a href="mailto:ahmed.waqar@agritech.com.pk">ahmed.waqar@agritech.com.pk</a>)</div>'
    '<div>Auto-refreshes every 5 min</div>'
    '</div>',
    unsafe_allow_html=True,
)

# Discreet subtle admin toggle in the bottom-right corner
_, _, _, admin_col = st.columns([4, 4, 3, 1])
with admin_col:
    if not st.session_state["is_admin"]:
        if st.button("·", key="hidden_admin_btn", help="Admin Access"):
            st.session_state["show_admin_login"] = not st.session_state["show_admin_login"]
    else:
        if st.button("Logout", key="admin_logout_btn"):
            st.session_state["is_admin"] = False
            st.session_state["show_admin_login"] = False
            st.rerun()

if st.session_state["show_admin_login"] and not st.session_state["is_admin"]:
    with st.container():
        lc1, lc2, lc3 = st.columns([2, 1.5, 1])
        with lc1:
            admin_pwd = st.text_input(
                "Admin Password / PIN",
                type="password",
                placeholder="Enter admin password",
                label_visibility="collapsed",
                key="admin_pwd_input",
            )
        with lc2:
            if st.button("Unlock Admin", key="admin_unlock_btn"):
                expected_pin = secret("ADMIN_PIN", "admin123")
                if admin_pwd == expected_pin:
                    st.session_state["is_admin"] = True
                    st.session_state["show_admin_login"] = False
                    st.rerun()
                else:
                    st.error("Invalid credentials")
