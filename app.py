"""Loss Recovery Tracker - Streamlit front end.

Reads and writes the Excel workbook directly, so the workbook stays the single
source of truth (keep it in OneDrive). Run with ./run.sh.
"""

import datetime as dt
import hmac
import os
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import tracker_core as tc

st.set_page_config(page_title="Loss Recovery Tracker", page_icon="📈", layout="wide")

WORKBOOK = Path(os.environ.get("TRACKER_FILE", tc.DEFAULT_WORKBOOK)).expanduser()
PASSWORD = os.environ.get("TRACKER_PASSWORD", "")
GREEN, RED, BLUE, GREY = "#2E7D32", "#C62828", "#1565C0", "#7A7A7A"


def inr(x) -> str:
    """Format as Indian rupees with lakh/crore grouping, e.g. ₹44,02,194."""
    if x is None or pd.isna(x):
        return "–"
    n = str(int(round(abs(x))))
    if len(n) > 3:
        head, tail = n[:-3], n[-3:]
        groups = []
        while len(head) > 2:
            groups.insert(0, head[-2:])
            head = head[:-2]
        if head:
            groups.insert(0, head)
        n = ",".join(groups) + "," + tail
    return ("-" if x < 0 else "") + "₹" + n


# --------------------------------------------------------------------------- #
# Password gate
# --------------------------------------------------------------------------- #
def require_password() -> None:
    if not PASSWORD:
        st.error("The app has no password set. Start it with TRACKER_PASSWORD=... (see README).")
        st.stop()
    if st.session_state.get("authed"):
        return
    with st.form("login"):
        pw = st.text_input("Password", type="password")
        ok = st.form_submit_button("Open tracker")
    if ok:
        if hmac.compare_digest(pw, PASSWORD):
            st.session_state["authed"] = True
            st.rerun()
        st.error("Wrong password.")
    st.stop()


require_password()


# --------------------------------------------------------------------------- #
# Data loading (re-read whenever the file changes on disk)
# --------------------------------------------------------------------------- #
@st.cache_data(show_spinner="Reading workbook…")
def get_model(path_str: str, mtime: float) -> tc.Model:
    return tc.load_model(Path(path_str))


if not WORKBOOK.exists():
    st.error(f"Workbook not found: {WORKBOOK}\nCheck the OneDrive folder or set TRACKER_FILE.")
    st.stop()

model = get_model(str(WORKBOOK), WORKBOOK.stat().st_mtime)
S = model.summary
daily = pd.DataFrame(model.daily_table)
monthly = pd.DataFrame(model.monthly_table)
daily["Date"] = pd.to_datetime(daily["Date"])
start, end = S["tracking_start"], S["tracking_end"]

# --------------------------------------------------------------------------- #
# Sidebar
# --------------------------------------------------------------------------- #
with st.sidebar:
    st.header("Workbook")
    st.caption(str(WORKBOOK))
    modified = dt.datetime.fromtimestamp(WORKBOOK.stat().st_mtime)
    st.write(f"Last saved: {modified:%d %b %Y, %H:%M}")
    if (WORKBOOK.parent / f"~${WORKBOOK.name}").exists():
        st.warning("The workbook is open in Excel. Close it in Excel before saving here.")
    else:
        st.success("Not open in Excel. Safe to save.")
    if st.button("Reload from file"):
        st.cache_data.clear()
        st.rerun()
    st.divider()
    if st.button("Lock app"):
        st.session_state.pop("authed", None)
        st.rerun()

# --------------------------------------------------------------------------- #
# Header and headline numbers
# --------------------------------------------------------------------------- #
st.title("Trading Loss Recovery Tracker")
st.caption(f"Tracking {start:%d %b %Y} to {end:%d %b %Y}. Net P&L after charges; losses are negative.")

k = st.columns(6)
k[0].metric("Amount to recover", inr(S["amount"]))
k[1].metric("Recovered so far", inr(S["recovered"]))
k[2].metric("Remaining", inr(S["remaining"]))
k[3].metric("% recovered", f"{S['pct_recovered']:.2%}")
k[4].metric("Ahead / (behind) plan", inr(S["ahead_behind"]))
k[5].metric("Days target hit", f"{S['days_hit']} of {S['days_traded']}" if S["days_traded"] else "–")
st.caption(
    f"Plan completion: **{S['completion']:%d %b %Y}**" if S["completion"]
    else "Plan completion: beyond the tracking window"
    f" · Last entry: **{S['last_entry']:%d %b %Y}**" if S["last_entry"]
    else "No P&L entered yet"
)

# --------------------------------------------------------------------------- #
# Month selector (defaults to the current month, kept inside the window)
# --------------------------------------------------------------------------- #
month_options = [m.month for m in model.months]
today = dt.date.today()
default_month = max(start, min(today, end)).replace(day=1)
if today < start:
    st.info(f"Tracking starts {start:%d %b %Y}. Showing {start:%B %Y} until then.")
sel_month = st.selectbox(
    "Month", month_options, index=month_options.index(default_month),
    format_func=lambda d: d.strftime("%B %Y"),
)

month_end = tc._eomonth(sel_month)
mdf = daily[(daily["Date"].dt.date >= sel_month) & (daily["Date"].dt.date <= month_end)].copy()
mrow = monthly[monthly["Month"] == sel_month].iloc[0]
traded = mdf[mdf["Daily P&L"].notna()]
hit = int((traded["Daily P&L"] >= traded["Daily target"]).sum())

m1, m2, m3, m4 = st.columns(4)
m1.metric("Daily target", inr(mrow["Daily target"]))
m2.metric("Month target", inr(mrow["Month target"]), f"{int(mrow['Weekdays'])} trading weekdays")
m3.metric("Month P&L so far", inr(traded["Daily P&L"].sum()), f"{len(traded)} days entered")
m4.metric("Days target hit this month", f"{hit} of {len(traded)}" if len(traded) else "–")

# Chart 1: daily P&L against the daily target
fig = go.Figure()
pnl_vals = traded["Daily P&L"]
colors = [GREEN if v >= t else RED for v, t in zip(traded["Daily P&L"], traded["Daily target"])]
fig.add_bar(x=traded["Date"], y=pnl_vals, marker_color=colors, name="Daily P&L",
            hovertemplate="%{x|%a %d %b}<br>P&L: ₹%{y:,.0f}<extra></extra>")
fig.add_scatter(x=mdf["Date"], y=mdf["Daily target"], mode="lines", name="Daily target",
                line=dict(color=BLUE, width=2, dash="dash", shape="hv"),
                hovertemplate="Target: ₹%{y:,.0f}<extra></extra>")
fig.update_layout(title=f"Daily P&L vs daily target – {sel_month:%B %Y}", template="plotly_white",
                  height=380, margin=dict(l=10, r=10, t=50, b=10), legend=dict(orientation="h", y=1.12),
                  yaxis_title="₹", xaxis_title=None, yaxis_tickformat=",.0f")
fig.add_hline(y=0, line_color=GREY, line_width=1)
st.plotly_chart(fig, width="stretch")

# Chart 2: cumulative month progress against the month target
cum_target = mdf["Daily target"].cumsum()
cum_actual = mdf["Daily P&L"].fillna(0).cumsum().where(mdf["Daily P&L"].notna())
fig2 = go.Figure()
fig2.add_scatter(x=mdf["Date"], y=cum_target, mode="lines", name="Cumulative target",
                 line=dict(color=BLUE, width=2, dash="dash"))
fig2.add_scatter(x=mdf["Date"], y=cum_actual, mode="lines+markers", name="Cumulative P&L",
                 line=dict(color=GREEN, width=3), connectgaps=False)
fig2.update_layout(title=f"Month progress – cumulative P&L vs target, {sel_month:%B %Y}",
                   template="plotly_white", height=340, margin=dict(l=10, r=10, t=50, b=10),
                   legend=dict(orientation="h", y=1.12), yaxis_title="₹", yaxis_tickformat=",.0f")
st.plotly_chart(fig2, width="stretch")

# --------------------------------------------------------------------------- #
# Data entry
# --------------------------------------------------------------------------- #
tab_enter, tab_month, tab_plan, tab_all = st.tabs(
    ["Enter today's P&L", "Edit this month", "Monthly targets", "Full daily table"])


def save_to_workbook(daily_changes=None, target_changes=None) -> None:
    try:
        backup = tc.save_changes(WORKBOOK, daily_pnl=daily_changes, monthly_targets=target_changes)
    except tc.WorkbookLockedError as e:
        st.error(str(e))
        return
    except OSError as e:
        st.error(f"Could not save to the workbook: {e}")
        return
    st.cache_data.clear()
    st.success(f"Saved to the workbook. Backup kept: {backup.name}")
    st.rerun()


def clean(v):
    return None if v is None or pd.isna(v) else float(v)


with tab_enter:
    st.write("Pick a trading day and enter the net P&L for it. The chart and summary update after saving.")
    weekday_rows = {d.date: d.row for d in model.days}
    default_day = max(start, min(today, end))
    while default_day.weekday() >= 5:
        default_day -= dt.timedelta(days=1)
    with st.form("quick_entry", clear_on_submit=False):
        c1, c2 = st.columns([1, 1])
        day = c1.date_input("Trading day", value=default_day, min_value=start, max_value=end, format="DD/MM/YYYY")
        value = c2.number_input("Net P&L (₹)", value=None, step=100.0, format="%.0f",
                                placeholder="e.g. 2500 or -1800")
        submitted = st.form_submit_button("Save entry", type="primary")
    if submitted:
        if day not in weekday_rows:
            st.error(f"{day:%a %d %b %Y} is a weekend. The tracker only has weekdays.")
        elif value is None:
            st.error("Enter a P&L amount. For a holiday or no-trade day, use the table below and leave it blank.")
        else:
            existing = clean(daily.loc[daily["Date"].dt.date == day, "Daily P&L"].iloc[0])
            if existing is not None:
                st.info(f"Replacing the earlier value {inr(existing)} for this day.")
            save_to_workbook(daily_changes={weekday_rows[day]: float(value)})

with tab_month:
    st.write("Edit the Daily P&L column directly. Clear a cell to blank out a holiday. Then press **Save changes**.")
    editor_df = mdf[["row", "Date", "Day", "Daily target", "Daily P&L"]].reset_index(drop=True)
    editor_df["Date"] = editor_df["Date"].dt.date
    with st.form("month_editor"):
        edited = st.data_editor(
            editor_df,
            key=f"editor_{sel_month}",
            hide_index=True,
            width="stretch",
            disabled=["row", "Date", "Day", "Daily target"],
            column_config={
                "row": None,
                "Daily target": st.column_config.NumberColumn("Daily target (₹)", format="₹%d"),
                "Daily P&L": st.column_config.NumberColumn("Daily P&L (₹)", format="%d", step=100),
            },
        )
        save_month = st.form_submit_button("Save changes", type="primary")
    if save_month:
        changes = {}
        for orig, new in zip(editor_df.itertuples(index=False), edited.itertuples(index=False)):
            before, after = clean(orig[4]), clean(new[4])
            if before != after:
                changes[int(orig[0])] = after
        if changes:
            save_to_workbook(daily_changes=changes)
        else:
            st.info("No changes to save.")

with tab_plan:
    st.write("Daily target for each month. Changing a value here changes the plan for that month everywhere.")
    plan_df = monthly[["row", "Month", "Daily target", "Weekdays", "Month target"]].copy()
    with st.form("plan_editor"):
        edited_plan = st.data_editor(
            plan_df, key="plan_editor", hide_index=True, width="stretch", height=600,
            disabled=["row", "Month", "Weekdays", "Month target"],
            column_config={
                "row": None,
                "Month": st.column_config.DateColumn("Month", format="MMM YYYY"),
                "Daily target": st.column_config.NumberColumn("Daily target (₹)", format="₹%d", min_value=0, step=500),
                "Month target": st.column_config.NumberColumn("Month target (₹)", format="₹%d"),
            },
        )
        save_plan = st.form_submit_button("Save targets", type="primary")
    if save_plan:
        changes = {}
        for orig, new in zip(plan_df.itertuples(index=False), edited_plan.itertuples(index=False)):
            if float(orig[2]) != float(new[2]):
                changes[int(orig[0])] = float(new[2])
        if changes:
            save_to_workbook(target_changes=changes)
        else:
            st.info("No changes to save.")

with tab_all:
    show = daily[["Date", "Day", "Daily target", "Daily P&L", "Cumulative P&L", "Remaining",
                  "% recovered", "Plan cumulative", "Ahead / (behind)", "Target met?"]].copy()
    show["% recovered"] = show["% recovered"] * 100  # stored as a fraction in the model
    st.dataframe(
        show, hide_index=True, width="stretch", height=600,
        column_config={
            "Date": st.column_config.DateColumn("Date", format="DD MMM YYYY"),
            "Daily target": st.column_config.NumberColumn(format="₹%d"),
            "Daily P&L": st.column_config.NumberColumn(format="₹%d"),
            "Cumulative P&L": st.column_config.NumberColumn(format="₹%d"),
            "Remaining": st.column_config.NumberColumn(format="₹%d"),
            "% recovered": st.column_config.NumberColumn(format="%.2f%%"),
            "Plan cumulative": st.column_config.NumberColumn(format="₹%d"),
            "Ahead / (behind)": st.column_config.NumberColumn(format="₹%d"),
        },
    )
