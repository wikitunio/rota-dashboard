"""
Engineers Shift Rota Dashboard  (Streamlit)

Tabs
  Today / Day view   who is on duty (Morning / Evening / Night / General, Rest, On Leave)
  Date range         table for any range + CSV and printable PDF
  Roster & workload  colour matrix and workload chart
  Fairness           duty / night / weekend balance between engineers
  Export & share     calendar (.ics) export, daily e-mail, QR code + phone shortcut

Core logic lives in rota_core.py (shared with send_daily_rota.py).
"""
from __future__ import annotations

import html
import os
from datetime import date, datetime, time as dtime, timedelta
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

from rota_core import (
    APP_TITLE, DEFAULT_SHIFT_TIMES, DEFAULT_URL, DUTY, OFF, SHIFTS, TZ, WEEKEND_DAYS,
    balance_flags, balance_score, build_email, build_ics, build_qr_png, build_qr_poster_pdf,
    build_rota_pdf, download_bytes, names_by_code, parse_rota, send_email, workload_stats,
)

CACHE_SECONDS = 300  # re-download the workbook at most every 5 minutes
LOCAL_FALLBACK = Path(__file__).parent / "data" / "Rota.xlsx"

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
.fair { display:flex; align-items:center; gap:22px; background:#fff; border-radius:16px; padding:18px 22px; box-shadow: 0 4px 18px rgba(31,56,100,.08); margin: 8px 0 14px; flex-wrap:wrap; }
.fair .score { font-size:2.6rem; font-weight:800; line-height:1; }
.fair .desc { color:#5b6775; font-size:.9rem; max-width:620px; }
table.rota td.hi { background:#FFF1E0; color:#9A4B00; font-weight:700; }
table.rota td.lo { background:#E6F0FF; color:#1F4E9A; font-weight:700; }
.steps { background:#fff; border-radius:16px; padding:14px 20px; box-shadow: 0 4px 18px rgba(31,56,100,.08); font-size:.92rem; }
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


# --------------------------------------------------------------------------- #
# Settings / data loading
# --------------------------------------------------------------------------- #
def secret(name: str, default: str = "") -> str:
    """Streamlit secret first, then environment variable."""
    try:
        if name in st.secrets:
            return str(st.secrets[name])
    except Exception:  # noqa: BLE001
        pass
    return os.environ.get(name, default)


@st.cache_data(ttl=CACHE_SECONDS, show_spinner=False)
def fetch_remote(url: str) -> tuple[bytes, str]:
    return download_bytes(url), datetime.now(TZ).strftime("%d %b %Y, %H:%M")


@st.cache_data(show_spinner=False)
def parse_cached(data: bytes):
    return parse_rota(data)


@st.cache_data(show_spinner=False)
def make_pdf(rng_df: pd.DataFrame, engineers: tuple, dates: tuple, subtitle: str, include_matrix: bool) -> bytes:
    return build_rota_pdf(rng_df, list(engineers), list(dates), subtitle, include_matrix)


def load_data():
    """Return (bytes, source label, loaded-at text, error text)."""
    up = st.sidebar.file_uploader("Or upload the Excel file", type=["xlsx"],
                                  help="Use this if the SharePoint link is not publicly readable.")
    if up is not None:
        return up.getvalue(), "Uploaded file", datetime.now(TZ).strftime("%d %b %Y, %H:%M"), None
    err = None
    try:
        data, at = fetch_remote(secret("ROTA_URL", DEFAULT_URL))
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


def day_table(df: pd.DataFrame, dates: list, order: dict, today: pd.Timestamp):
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
    df, engineers = parse_cached(data)
except Exception as e:  # noqa: BLE001
    st.error(f"Could not read the Rota sheet: {e}")
    st.stop()

order = {e: i for i, e in enumerate(engineers)}
now = datetime.now(TZ)
today = pd.Timestamp(now.date())
all_dates = sorted(df["date"].unique())
dmin, dmax = pd.Timestamp(all_dates[0]).date(), pd.Timestamp(all_dates[-1]).date()

st.markdown(
    f'<div class="hero"><div><h1>{APP_TITLE}</h1><div class="sub">Plant operations · who is on duty, when</div></div>'
    f'<div class="pill">📅 {now:%A, %d %B %Y}</div></div>', unsafe_allow_html=True)
if source.startswith("Sample"):
    st.warning("Showing **sample data** – the live SharePoint link could not be read. See the sidebar for details.")

tab_today, tab_range, tab_matrix, tab_fair, tab_share = st.tabs(
    ["📍 Today / Day view", "📆 Date range", "👥 Roster & workload", "⚖️ Fairness", "📤 Export & share"])

# ---- Today / single day ----------------------------------------------------
with tab_today:
    default_day = min(max(now.date(), dmin), dmax)
    c1, c2 = st.columns([1, 3])
    with c1:
        pick = st.date_input("Showing day", value=default_day, min_value=dmin, max_value=dmax, format="DD/MM/YYYY")
    pick_ts = pd.Timestamp(pick)
    names = names_by_code(df, pick_ts, order)
    day_has_data = any(names[c] for c in SHIFTS)
    on_duty = sum(len(names[c]) for c in DUTY)
    with c2:
        label = "Today" if pick == now.date() else pick_ts.strftime("%A, %d %B %Y")
        st.markdown(f'<div class="section" style="margin-top:28px">{label} · <span class="muted">{on_duty} engineer(s) on duty</span></div>',
                    unsafe_allow_html=True)
    if now.date() < dmin or now.date() > dmax:
        st.info(f"Today ({now:%d %b %Y}) is outside the dates in the rota sheet ({dmin:%d %b %Y} – {dmax:%d %b %Y}).")
    if not day_has_data:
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
        gaps = sum(1 for d in dates if any(rng[(rng["date"] == d) & (rng["code"] == c)].empty for c in ("M", "E", "N")))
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

        st.markdown('<div class="section">Download</div>', unsafe_allow_html=True)
        inc_matrix = st.checkbox("Include roster matrix page in the PDF", value=True)
        subtitle = f"{a:%d %b %Y} - {b:%d %b %Y}"
        bc1, bc2, _ = st.columns([1, 1, 2])
        with bc1:
            try:
                pdf = make_pdf(rng, tuple(engineers), tuple(dates), subtitle, inc_matrix)
                st.download_button("🖨️ Printable PDF", pdf, file_name=f"rota_{a:%Y%m%d}_{b:%Y%m%d}.pdf",
                                   mime="application/pdf")
            except Exception as e:  # noqa: BLE001
                st.error(f"Could not create the PDF: {e}")
        with bc2:
            st.download_button("⬇️ CSV", export.to_csv(index=False).encode(),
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

# ---- Fairness --------------------------------------------------------------
with tab_fair:
    st.markdown('<div class="section" style="margin-top:0">Workload fairness</div>', unsafe_allow_html=True)
    fsel = st.date_input("Period to analyse", value=(dmin, dmax), min_value=dmin, max_value=dmax,
                         format="DD/MM/YYYY", key="fair_range")
    if isinstance(fsel, (tuple, list)):
        fa, fb = (fsel[0], fsel[1]) if len(fsel) == 2 else (fsel[0], fsel[0])
    else:
        fa = fb = fsel
    stats = workload_stats(df, engineers, fa, fb)
    if stats.empty:
        st.info("No rota entries in this period.")
    else:
        score = balance_score(stats)
        if score is None:
            st.info("At least two engineers with entries are needed to compare workloads.")
        else:
            tone, word = (("#2E8B57", "Well balanced") if score >= 85 else
                          ("#D98E04", "Fairly balanced") if score >= 70 else ("#C0392B", "Uneven"))
            st.markdown(
                f'<div class="fair"><div><div class="score" style="color:{tone}">{score:.0f}<span style="font-size:1rem"> / 100</span></div>'
                f'<div style="font-weight:700;color:{tone}">{word}</div></div>'
                '<div class="desc"><b>Balance score</b> compares how evenly duty days (40%), night shifts (40%) and '
                'weekend duty (20%) are spread across engineers: 100 means identical loads. It is a simple guide, not a rule. '
                'Leave days are not counted as duty.</div></div>', unsafe_allow_html=True)
        st.markdown('<div class="legend"><span><span class="b" style="background:#FFF1E0;border:1px solid #9A4B00"></span>'
                    'Well above team average</span><span><span class="b" style="background:#E6F0FF;border:1px solid #1F4E9A"></span>'
                    'Well below team average</span><span class="muted">(flagged when more than 20% and at least 1 day from the average; '
                    'weekend = Saturday and Sunday)</span></div>', unsafe_allow_html=True)
        st.markdown(fairness_table(stats), unsafe_allow_html=True)

        metric = st.selectbox("Chart", ["Duty days", "Night", "Weekend duty", "Longest streak"], index=1)
        cdf = stats[["Engineer", metric]].copy()
        flags = balance_flags(stats[metric]) if metric != "Longest streak" else ["ok"] * len(stats)
        cdf["Load"] = [{"high": "Above average", "low": "Below average", "ok": "Around average"}[f] for f in flags]
        mean = float(stats[metric].mean())
        base = alt.Chart(cdf).encode(
            x=alt.X("Engineer:N", sort=list(stats["Engineer"]), title=None, axis=alt.Axis(labelAngle=0)),
            y=alt.Y(f"{metric}:Q", title=metric))
        bars = base.mark_bar(cornerRadiusTopLeft=5, cornerRadiusTopRight=5).encode(
            color=alt.Color("Load:N", legend=alt.Legend(orient="bottom", title=None),
                            scale=alt.Scale(domain=["Above average", "Around average", "Below average"],
                                            range=["#F08A4B", "#4FA36A", "#2F5597"])),
            tooltip=["Engineer", metric, "Load"])
        rule = alt.Chart(pd.DataFrame({"m": [mean]})).mark_rule(strokeDash=[6, 4], color="#1B2430").encode(y="m:Q")
        st.altair_chart((bars + rule).properties(width="container", height=300))
        st.caption(f"Dashed line = team average ({mean:.1f}).")

# ---- Export & share --------------------------------------------------------
with tab_share:
    # ---------- Calendar
    st.markdown('<div class="section" style="margin-top:0">📅 Calendar export (.ics)</div>', unsafe_allow_html=True)
    st.caption("Add your shifts to Google / Apple / Outlook calendar on your phone or computer.")
    cc1, cc2 = st.columns(2)
    with cc1:
        who = st.selectbox("Engineer", ["All engineers"] + engineers)
    with cc2:
        cs = st.date_input("Dates", value=(min(max(now.date(), dmin), dmax), dmax), min_value=dmin, max_value=dmax,
                           format="DD/MM/YYYY", key="ics_range")
    if isinstance(cs, (tuple, list)):
        ca, cb = (cs[0], cs[1]) if len(cs) == 2 else (cs[0], cs[0])
    else:
        ca = cb = cs
    oc1, oc2 = st.columns(2)
    with oc1:
        inc_off = st.checkbox("Also add Rest and Leave as all-day entries", value=False)
    with oc2:
        remind = st.selectbox("Reminder before shift", [0, 15, 30, 60, 120], index=3,
                              format_func=lambda m: "None" if m == 0 else f"{m} minutes")
    times: dict = {}
    with st.expander("Shift times (assumed – edit to match your plant)"):
        st.caption("Defaults are typical hours, not taken from your rota file. Night shift ending earlier than it starts runs into the next day.")
        for code in DUTY:
            t0, t1 = DEFAULT_SHIFT_TIMES[code]
            x1, x2 = st.columns(2)
            h0, m0 = map(int, t0.split(":")); h1, m1 = map(int, t1.split(":"))
            s0 = x1.time_input(f"{SHIFTS[code][0]} start", value=dtime(h0, m0), step=900, key=f"t0_{code}")
            s1 = x2.time_input(f"{SHIFTS[code][0]} end", value=dtime(h1, m1), step=900, key=f"t1_{code}")
            times[code] = (s0.strftime("%H:%M"), s1.strftime("%H:%M"))
    ics_engs = engineers if who == "All engineers" else [who]
    ics = build_ics(df, ics_engs, ca, cb, times, include_off=inc_off, reminder_min=remind)
    n_events = ics.decode().count("BEGIN:VEVENT")
    fname = ("team" if who == "All engineers" else who.replace(" ", "_").lower()) + f"_shifts_{ca:%Y%m%d}_{cb:%Y%m%d}.ics"
    st.download_button(f"📥 Download calendar file ({n_events} events)", ics, file_name=fname, mime="text/calendar",
                       disabled=n_events == 0)
    st.caption("Open the downloaded file and choose “Add to calendar”. If the rota changes later, delete the old shifts "
               "before importing again – some calendar apps create duplicates.")

    # ---------- E-mail
    st.markdown('<div class="section">✉️ Daily rota e-mail</div>', unsafe_allow_html=True)
    ec1, ec2 = st.columns([1, 2])
    with ec1:
        mail_day = st.date_input("Rota day", value=min(max(now.date(), dmin), dmax), min_value=dmin, max_value=dmax,
                                 format="DD/MM/YYYY", key="mail_day")
    with ec2:
        recips = st.text_input("Send to (comma-separated e-mail addresses)", value=secret("MAIL_TO"))
    app_url = secret("APP_URL")
    subject, mtext, mhtml = build_email(df, engineers, pd.Timestamp(mail_day), app_url or None)
    with st.expander("Preview e-mail", expanded=False):
        st.caption(f"Subject: {subject}")
        st.markdown(mhtml, unsafe_allow_html=True)
    smtp = {"host": secret("SMTP_HOST"), "port": secret("SMTP_PORT", "587"), "user": secret("SMTP_USER"),
            "password": secret("SMTP_PASSWORD"), "sender": secret("MAIL_FROM")}
    if smtp["host"] and smtp["user"] and smtp["password"]:
        pin_needed = secret("ADMIN_PIN")
        pin_ok = True
        if pin_needed:
            pin_ok = st.text_input("Admin PIN", type="password") == pin_needed
        if st.button("📨 Send this e-mail now", disabled=not pin_ok):
            to = [x.strip() for x in recips.split(",") if x.strip()]
            if not to:
                st.error("Enter at least one recipient.")
            else:
                try:
                    send_email(smtp, to, subject, mtext, mhtml)
                    st.success(f"Sent to {len(to)} recipient(s).")
                except Exception as e:  # noqa: BLE001
                    st.error(f"Could not send: {e}")
    else:
        st.info("To send e-mails, add SMTP settings in the app's Secrets (SMTP_HOST, SMTP_PORT, SMTP_USER, SMTP_PASSWORD, "
                "MAIL_FROM, MAIL_TO). Optional: ADMIN_PIN to protect the send button.")
    st.markdown('<div class="steps"><b>Automatic every morning:</b> the repo includes a GitHub Action '
                '(<code>.github/workflows/daily_rota_email.yml</code>) that e-mails today’s rota at 07:00 Pakistan time. '
                'Add the same settings as repository secrets (see README) and it runs by itself, even when this app is asleep.</div>',
                unsafe_allow_html=True)

    # ---------- QR + phone shortcut
    st.markdown('<div class="section">📱 QR code & phone shortcut</div>', unsafe_allow_html=True)
    url = st.text_input("Your app's web address", value=secret("APP_URL"),
                        placeholder="https://yourname-rota-dashboard.streamlit.app")
    q1, q2 = st.columns([1, 2])
    if url.strip().lower().startswith(("http://", "https://")):
        with q1:
            png = build_qr_png(url.strip())
            st.image(png, width=220)
        with q2:
            st.download_button("⬇️ QR code (PNG)", png, file_name="rota_qr.png", mime="image/png")
            st.download_button("🖨️ Printable poster for the control room (PDF)", build_qr_poster_pdf(url.strip()),
                               file_name="rota_qr_poster.pdf", mime="application/pdf")
    else:
        q2.info("Paste your app's address above to create a QR code and poster.")
    st.markdown(
        '<div class="steps"><b>Add to phone home screen (one-tap shortcut)</b><br>'
        '<b>iPhone (Safari):</b> open the app → tap the Share button → <i>Add to Home Screen</i> → Add.<br>'
        '<b>Android (Chrome):</b> open the app → tap ⋮ menu → <i>Add to Home screen</i> (or <i>Install app</i>) → Add.<br>'
        '<span class="muted">This creates an icon that opens the dashboard like an app. It is a shortcut to the website, '
        'so it needs an internet connection.</span></div>', unsafe_allow_html=True)

st.caption("Data is read from the “Rota” sheet and refreshes every 5 minutes (or press Refresh).")
