"""Core logic for the Loss Recovery Tracker.

The Excel workbook stays the single source of truth. This module:
  * reads the raw inputs (daily P&L, monthly targets, segment P&L, settings),
  * recalculates the summary the same way the workbook's formulas do,
  * writes changed input cells back into the workbook (formulas are kept).

openpyxl cannot evaluate formulas, so the numbers shown in the app are computed
here. Excel recalculates the workbook itself the next time it is opened.
"""

from __future__ import annotations

import datetime as dt
import os
import shutil
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl

APP_DIR = Path(__file__).resolve().parent
DEFAULT_WORKBOOK = Path(os.path.expanduser("~/OneDrive/Trading_Loss_Recovery_Tracker_2027_2032.xlsx"))
BACKUP_DIR = APP_DIR / "backups"
MAX_BACKUPS = 60

# Cell layout (matches the workbook as delivered)
DAILY_FIRST_ROW = 6
DAILY_LAST_ROW = 1571
MONTH_FIRST_ROW = 5
MONTH_LAST_ROW = 76
SEGMENT_ROWS = (6, 7, 8, 9)  # Shares, F&O Equity, F&O Commodity, Other


class WorkbookLockedError(RuntimeError):
    """Raised when Excel appears to have the workbook open."""


@dataclass
class Day:
    row: int
    date: dt.date
    target: float
    pnl: float | None
    plan_cum: float = 0.0  # column H: plan cumulative target, capped at the amount


@dataclass
class Month:
    row: int
    month: dt.date  # first day of month
    target: float


@dataclass
class Model:
    days: list[Day]
    months: list[Month]
    segment_totals: list[float]
    offset_profits: bool
    summary: dict = field(default_factory=dict)
    daily_table: list[dict] = field(default_factory=list)
    monthly_table: list[dict] = field(default_factory=list)


# --------------------------------------------------------------------------- #
# Reading
# --------------------------------------------------------------------------- #
def _num(value) -> float | None:
    if value is None or value == "":
        return None
    return float(value)


def _as_date(value) -> dt.date:
    if isinstance(value, dt.datetime):
        return value.date()
    return value


def load_inputs(path: Path) -> Model:
    wb = openpyxl.load_workbook(path, data_only=False)
    summ = wb["Summary"]
    daily = wb["Daily Tracker"]
    plan = wb["Monthly Plan"]

    segment_totals = []
    for r in SEGMENT_ROWS:
        segment_totals.append((_num(summ.cell(r, 2).value) or 0.0) + (_num(summ.cell(r, 3).value) or 0.0))
    offset = str(summ["B13"].value or "").strip().lower() == "yes"

    months = []
    for r in range(MONTH_FIRST_ROW, MONTH_LAST_ROW + 1):
        months.append(Month(r, _as_date(plan.cell(r, 1).value), _num(plan.cell(r, 2).value) or 0.0))
    month_target = {m.month.replace(day=1): m.target for m in months}

    days = []
    for r in range(DAILY_FIRST_ROW, DAILY_LAST_ROW + 1):
        d = _as_date(daily.cell(r, 1).value)
        if d is None:
            continue
        days.append(Day(r, d, month_target.get(d.replace(day=1), 0.0), _num(daily.cell(r, 4).value)))

    return Model(days=days, months=months, segment_totals=segment_totals, offset_profits=offset)


# --------------------------------------------------------------------------- #
# Calculation (mirrors the workbook formulas)
# --------------------------------------------------------------------------- #
def _eomonth(d: dt.date) -> dt.date:
    nxt = (d.replace(day=28) + dt.timedelta(days=4)).replace(day=1)
    return nxt - dt.timedelta(days=1)


def _weekdays_between(a: dt.date, b: dt.date) -> int:
    """Inclusive count of Mon-Fri days (NETWORKDAYS with no holidays)."""
    n, d = 0, a
    while d <= b:
        if d.weekday() < 5:
            n += 1
        d += dt.timedelta(days=1)
    return n


def calculate(model: Model) -> Model:
    gross_loss = -sum(t for t in model.segment_totals if t < 0)
    net_total = sum(model.segment_totals)
    amount = max(0.0, -net_total) if model.offset_profits else gross_loss

    days = model.days
    start = days[0].date
    cum_target = 0.0
    cum_pnl = 0.0
    last_entry_idx = None
    for i, d in enumerate(days):
        cum_target += d.target
        d.plan_cum = min(amount, cum_target)  # column H
        if d.pnl is not None:
            last_entry_idx = i

    # Completion date: first row where plan cumulative reaches the amount
    completion = next((d.date for d in days if d.plan_cum == amount), None)
    weekdays_in_plan = _weekdays_between(start, completion) if completion else None
    avg_target = (amount / weekdays_in_plan) if weekdays_in_plan else 0.0

    recovered = sum(d.pnl for d in days if d.pnl is not None)
    traded = [d for d in days if d.pnl is not None]
    hit = sum(1 for d in traded if d.pnl >= d.target)

    last_entry_date = days[last_entry_idx].date if last_entry_idx is not None else None
    plan_at_last_entry = days[last_entry_idx].plan_cum if last_entry_idx is not None else 0.0

    # Daily table (column E..J)
    cum_pnl = 0.0
    daily_rows = []
    for d in days:
        if d.pnl is not None:
            cum_pnl += d.pnl
            e = cum_pnl
            f = amount - e
            g = 0.0 if amount == 0 else e / amount
            i_ = e - d.plan_cum
            j = "Yes" if d.pnl >= d.target else "No"
        else:
            e = f = g = i_ = None
            j = None
        daily_rows.append({
            "row": d.row, "Date": d.date, "Day": d.date.strftime("%a"), "Daily target": d.target,
            "Daily P&L": d.pnl, "Cumulative P&L": e, "Remaining": f, "% recovered": g,
            "Plan cumulative": d.plan_cum, "Ahead / (behind)": i_, "Target met?": j,
        })

    # Monthly table (Monthly Plan sheet)
    month_cum_target = 0.0
    month_rows = []
    cum_actual = 0.0
    monthly_plan_cum = []
    for m in model.months:
        month_end = _eomonth(m.month)
        in_month = [d for d in days if m.month <= d.date <= month_end]
        weekdays = _weekdays_between(m.month, month_end)
        month_target = m.target * weekdays
        month_cum_target += month_target
        plan_cum_end = min(amount, month_cum_target)
        monthly_plan_cum.append(plan_cum_end)
        traded_m = [d for d in in_month if d.pnl is not None]
        month_pnl = sum(d.pnl for d in traded_m)
        cum_actual_at_end = None
        if last_entry_date is not None and m.month <= last_entry_date:
            cum_actual += month_pnl
            cum_actual_at_end = cum_actual
        if cum_actual_at_end is None:
            ahead = None
        else:
            ref = plan_at_last_entry if month_end > last_entry_date else plan_cum_end
            ahead = cum_actual_at_end - ref
        month_rows.append({
            "row": m.row, "Month": m.month, "Daily target": m.target, "Weekdays": weekdays,
            "Month target": month_target, "Days traded": len(traded_m), "Month P&L": month_pnl,
            "Cumulative P&L": cum_actual_at_end,
            "Remaining": None if cum_actual_at_end is None else amount - cum_actual_at_end,
            "% recovered": None if cum_actual_at_end is None else (0.0 if amount == 0 else cum_actual_at_end / amount),
            "Plan cumulative": plan_cum_end, "Ahead / (behind)": ahead,
        })

    def plan_for_year(y: int):
        idx = next((i for i, m in enumerate(model.months) if m.month == dt.date(y, 12, 1)), None)
        return monthly_plan_cum[idx] if idx is not None else None

    model.summary = {
        "net_total": net_total,
        "gross_loss": gross_loss,
        "amount": amount,
        "completion": completion,  # None means "Beyond tracker"
        "weekdays_in_plan": weekdays_in_plan,
        "avg_target": avg_target,
        "plan_by_year": {y: plan_for_year(y) for y in range(2027, 2033)},
        "recovered": recovered,
        "remaining": amount - recovered,
        "pct_recovered": 0.0 if amount == 0 else recovered / amount,
        "last_entry": last_entry_date,
        "plan_at_last_entry": plan_at_last_entry if last_entry_date else 0.0,
        "ahead_behind": recovered - (plan_at_last_entry if last_entry_date else 0.0),
        "days_traded": len(traded),
        "days_hit": hit,
        "hit_rate": 0.0 if not traded else hit / len(traded),
        "tracking_start": start,
        "tracking_end": days[-1].date,
    }
    model.daily_table = daily_rows
    model.monthly_table = month_rows
    return model


def load_model(path: Path) -> Model:
    return calculate(load_inputs(path))


# --------------------------------------------------------------------------- #
# Writing
# --------------------------------------------------------------------------- #
def _check_not_open_in_excel(path: Path) -> None:
    """Best effort: Excel creates a '~$' lock file next to an open workbook."""
    lock = path.parent / f"~${path.name}"
    if lock.exists():
        raise WorkbookLockedError(
            "The workbook looks open in Excel. Close it in Excel first (Excel would overwrite "
            "any change saved from here when it next saves)."
        )


def backup(path: Path) -> Path:
    BACKUP_DIR.mkdir(exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    dest = BACKUP_DIR / f"{path.stem}_{stamp}.xlsx"
    shutil.copyfile(path, dest)
    old = sorted(BACKUP_DIR.glob(f"{path.stem}_*.xlsx"))
    for f in old[:-MAX_BACKUPS]:
        f.unlink()
    return dest


def save_changes(path: Path, daily_pnl: dict[int, float | None] | None = None,
                 monthly_targets: dict[int, float] | None = None) -> Path:
    """Write changed input cells back to the workbook.

    daily_pnl:       {sheet row in 'Daily Tracker': value or None to clear}
    monthly_targets: {sheet row in 'Monthly Plan': daily target}
    Only those cells are touched; formulas and formatting are kept.
    """
    if not daily_pnl and not monthly_targets:
        return path
    _check_not_open_in_excel(path)
    backup_path = backup(path)

    wb = openpyxl.load_workbook(path)
    if daily_pnl:
        ws = wb["Daily Tracker"]
        for row, value in daily_pnl.items():
            if not (DAILY_FIRST_ROW <= row <= DAILY_LAST_ROW):
                raise ValueError(f"Row {row} is outside the daily entry range")
            ws.cell(row, 4).value = value
    if monthly_targets:
        ws = wb["Monthly Plan"]
        for row, value in monthly_targets.items():
            if not (MONTH_FIRST_ROW <= row <= MONTH_LAST_ROW):
                raise ValueError(f"Row {row} is outside the monthly plan range")
            ws.cell(row, 2).value = value
    wb.calculation.fullCalcOnLoad = True  # Excel recalculates everything on open

    tmp = APP_DIR / f".tmp_{path.name}"
    wb.save(tmp)
    shutil.copyfile(tmp, path)
    tmp.unlink()
    # Re-open to make sure the file is readable after the write
    openpyxl.load_workbook(path)
    return backup_path
