"""
Two-year call volume and headcount forecast for a contact center.

Demo for "Harborview Pet Health", a fictional company. The history is generated
(see make_history below), so every number is made up.

Steps
-----
1. Build 24 months of fictional history (2024-2025): calls, handle time, shrinkage.
2. Split the history into a straight-line trend and a seasonal index per month.
3. Project 2026-2027 and apply three planning scenarios for self-service
   deflection (low / base / high), plus a one-month spike for a system launch.
4. Turn each month's volume into required staff with Erlang C at an 80/30
   service level, then add shrinkage to get scheduled FTE.
5. Write an Excel workbook and two charts.

Run:  python src/forecast.py
"""
from pathlib import Path
import math

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
DATA, OUT = ROOT / "data", ROOT / "output"
DATA.mkdir(exist_ok=True)
OUT.mkdir(exist_ok=True)
rng = np.random.default_rng(7)

# ------------------------------------------------------------------ settings
SL_TARGET, SL_SECONDS = 0.80, 30          # 80% of calls answered within 30 seconds
INTERVAL_SEC = 1800                      # half-hour intervals
PEAK_SHARE = 0.11                        # busiest half hour carries ~11% of a day's calls
OCCUPANCY_CAP = 0.85
CURRENT_FTE = 20
SCENARIOS = {"Low deflection": 0.04, "Base": 0.07, "High deflection": 0.10}   # yearly volume lost to self-service
LAUNCH_MONTH, LAUNCH_LIFT = pd.Timestamp("2027-03-01"), 0.25                  # new ordering portal, one-month spike


# ------------------------------------------------------------------ helpers
def erlang_c_agents(calls, aht, sl=SL_TARGET, t=SL_SECONDS, interval=INTERVAL_SEC, occ_cap=OCCUPANCY_CAP):
    """Smallest number of agents that meets the service level (and an occupancy cap) for one interval."""
    a = calls * aht / interval                       # traffic in Erlangs
    n = max(1, math.ceil(a))
    while True:
        # Erlang C probability that a call waits
        s = sum(a ** k / math.factorial(k) for k in range(n))
        top = a ** n / math.factorial(n) * n / (n - a) if n > a else float("inf")
        pw = top / (s + top) if n > a else 1.0
        service = 1 - pw * math.exp(-(n - a) * t / aht)
        if n > a and service >= sl and a / n <= occ_cap:
            return n, service, a / n
        n += 1


def workdays(month_start):
    days = pd.date_range(month_start, month_start + pd.offsets.MonthEnd(0), freq="B")
    return len(days)


# ------------------------------------------------------------------ 1. fictional history
def make_history():
    months = pd.date_range("2024-01-01", "2025-12-01", freq="MS")
    season = np.array([1.12, 1.05, 1.08, 1.00, 0.97, 0.93, 0.90, 0.95, 1.02, 1.04, 0.98, 0.96])
    trend = np.linspace(9800, 9100, len(months))      # gentle decline
    calls = trend * season[months.month - 1] * rng.normal(1, 0.025, len(months))
    aht = rng.normal(395, 12, len(months))             # seconds
    shrink = np.clip(0.30 + 0.05 * np.isin(months.month, [6, 7, 8, 12]) + rng.normal(0, 0.01, len(months)), 0.25, 0.40)
    hist = pd.DataFrame({"month": months, "calls": calls.round(), "aht_sec": aht.round(1), "shrinkage": shrink.round(3)})
    hist.to_csv(DATA / "history_2024_2025.csv", index=False)
    return hist


hist = make_history()

# ------------------------------------------------------------------ 2. trend + seasonality
hist["t"] = np.arange(len(hist))
hist["month_num"] = hist["month"].dt.month
seasonal = hist.groupby("month_num")["calls"].mean()
seasonal = seasonal / seasonal.mean()                  # seasonal index, averages 1.0
hist["deseason"] = hist["calls"] / hist["month_num"].map(seasonal)
slope, intercept = np.polyfit(hist["t"], hist["deseason"], 1)
fitted = (intercept + slope * hist["t"]) * hist["month_num"].map(seasonal)
mape = (abs(fitted - hist["calls"]) / hist["calls"]).mean()
print(f"Trend: {slope:+.1f} calls per month | in-sample error (MAPE): {mape:.1%}")

# ------------------------------------------------------------------ 3. forecast + scenarios
future = pd.DataFrame({"month": pd.date_range("2026-01-01", "2027-12-01", freq="MS")})
future["t"] = np.arange(len(hist), len(hist) + len(future))
future["month_num"] = future["month"].dt.month
future["baseline"] = (intercept + slope * future["t"]) * future["month_num"].map(seasonal)
aht_plan = hist["aht_sec"].tail(6).mean()
shrink_by_month = hist.groupby("month_num")["shrinkage"].mean()

rows = []
for name, yearly in SCENARIOS.items():
    for r in future.itertuples():
        years_out = (r.t - len(hist) + 1) / 12           # deflection builds month by month
        calls = r.baseline * (1 - yearly) ** years_out
        if r.month == LAUNCH_MONTH:
            calls *= 1 + LAUNCH_LIFT
        days = workdays(r.month)
        peak = calls / days * PEAK_SHARE
        agents, sl, occ = erlang_c_agents(peak, aht_plan)
        fte = agents / (1 - shrink_by_month[r.month_num])
        rows.append({"scenario": name, "month": r.month, "calls": round(calls), "workdays": days,
                     "peak_half_hour_calls": round(peak, 1), "aht_sec": round(aht_plan, 1),
                     "agents_needed_at_peak": agents, "service_level": round(sl, 3),
                     "occupancy": round(occ, 3), "shrinkage": round(shrink_by_month[r.month_num], 3),
                     "fte_needed": round(fte, 1), "fte_gap_vs_current": round(fte - CURRENT_FTE, 1)})
fc = pd.DataFrame(rows)

summary = (fc.assign(year=fc["month"].dt.year)
             .groupby(["scenario", "year"])
             .agg(total_calls=("calls", "sum"), avg_fte_needed=("fte_needed", "mean"),
                  peak_fte_needed=("fte_needed", "max"))
             .round(1).reset_index())
print(summary.to_string(index=False))

# ------------------------------------------------------------------ 4. outputs
with pd.ExcelWriter(OUT / "forecast_2026_2027.xlsx", engine="openpyxl") as xw:
    summary.to_excel(xw, sheet_name="Summary", index=False)
    fc.to_excel(xw, sheet_name="Monthly forecast", index=False)
    hist.drop(columns=["t", "deseason"]).to_excel(xw, sheet_name="History", index=False)
    pd.DataFrame({"month_num": seasonal.index, "seasonal_index": seasonal.round(3).values}).to_excel(
        xw, sheet_name="Seasonal index", index=False)
    pd.DataFrame([["Service level", f"{SL_TARGET:.0%} in {SL_SECONDS}s"], ["Peak half-hour share", PEAK_SHARE],
                  ["Occupancy cap", OCCUPANCY_CAP], ["Current FTE", CURRENT_FTE],
                  ["Planning AHT (sec)", round(aht_plan, 1)], ["Launch spike", f"+{LAUNCH_LIFT:.0%} in {LAUNCH_MONTH:%b %Y}"],
                  ["In-sample MAPE", f"{mape:.1%}"]] +
                 [[f"Deflection: {k}", f"{v:.0%} per year"] for k, v in SCENARIOS.items()],
                 columns=["Assumption", "Value"]).to_excel(xw, sheet_name="Assumptions", index=False)
    for ws in xw.book.worksheets:
        ws.freeze_panes = "A2"
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = max(12, min(40, max(len(str(c.value or "")) for c in col) + 2))

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

colors = {"Low deflection": "#7FA7D3", "Base": "#1F3A5F", "High deflection": "#E08A3C"}
fig, ax = plt.subplots(figsize=(11, 4))
ax.plot(hist["month"], hist["calls"], color="#5F6368", lw=2, label="Actual (2024-2025)")
for name, g in fc.groupby("scenario"):
    ax.plot(g["month"], g["calls"], color=colors[name], lw=2, ls="-" if name == "Base" else "--", label=name)
ax.annotate("Portal launch\n+25%", xy=(LAUNCH_MONTH, fc.query("scenario=='Base' and month==@LAUNCH_MONTH")["calls"].iloc[0]),
            xytext=(10, 10), textcoords="offset points", fontsize=9)
ax.set_ylabel("Calls per month")
ax.set_title("Monthly call volume: history and 2026-2027 scenarios (fictional data)")
ax.spines[["top", "right"]].set_visible(False)
ax.legend(frameon=False, fontsize=9, ncol=4, loc="lower left")
fig.tight_layout()
fig.savefig(OUT / "volume_forecast.png", dpi=160)

fig, ax = plt.subplots(figsize=(11, 3.6))
for name, g in fc.groupby("scenario"):
    ax.plot(g["month"], g["fte_needed"], color=colors[name], lw=2, ls="-" if name == "Base" else "--", label=name)
ax.axhline(CURRENT_FTE, color="#C62828", lw=1.2, label=f"Current staff ({CURRENT_FTE} FTE)")
ax.set_ylabel("Scheduled FTE needed")
ax.set_title("Staff needed to hit 80/30 service level, after shrinkage (fictional data)")
ax.spines[["top", "right"]].set_visible(False)
ax.legend(frameon=False, fontsize=9, ncol=4, loc="lower left")
fig.tight_layout()
fig.savefig(OUT / "fte_forecast.png", dpi=160)
print("Wrote forecast_2026_2027.xlsx, volume_forecast.png, fte_forecast.png")
