"""
Python in Excel for Finance - Crash Course
Commented snippet reference for live coding.

Each block is what goes into the =PY cell noted in the comment, in course order.
fpa_df is loaded once in Section 3 and reused everywhere after - no reloading.
DataFrames use the _df suffix; a single column over time stays a bare Series (ts, fcst).
Set a cell's output to Excel Value (Ctrl+Alt+M) when you want it to spill onto the grid.
pandas is available as pd, numpy as np. No pip install - the library set is fixed.
"""


# Section 0 - setup check (data sheet, any scratch cell)
1 + 1  # should return 2; first PY cell can take ~30s while the kernel warms up


# Section 3 - groupwise stats (sheet 03_groupwise_stats)

# Step 1 (A8): load the table once
fpa_df = xl("fpa[#All]", headers=True)
fpa_df["month"] = pd.to_datetime(fpa_df["month"])   # convert to datetime now; resample() later depends on it
fpa_df.head()

# Step 2 (A16): all stats, every numeric column
fpa_df.describe()

# Step 3 (A24): the same stats, but per segment (Excel can't do quartiles by group)
fpa_df.groupby("segment")["revenue_actual"].describe()

# Step 4 (A32): pick the stats and the columns you want
fpa_df.groupby("segment")[["revenue_actual", "opex_actual", "te_expenses"]].agg(
    ["mean", "std", "min", "max"]
)

# Step 5 (A40, optional): coefficient of variation, per segment
# .agg() can take a custom function - here a lambda that receives each segment's
# column as a Series (s) and returns std/mean, i.e. spread relative to size.
# .round(3) tidies the output; sort_values ranks segments most-to-least volatile.
cv_df = fpa_df.groupby("segment")[["revenue_actual", "te_expenses"]].agg(
    lambda s: s.std() / s.mean()
).round(3).sort_values("revenue_actual", ascending=False)
cv_df


# Section 4 - lead/lag (sheet 04_lead_lag). No reload - fpa_df is still in memory.

# Step 1 (A8): sort so shift() lines up within each segment
fpa_df = fpa_df.sort_values(["segment", "month"])
fpa_df.head()

# Step 2 (A14): month-over-month per segment
# groupby(...).shift(1) pulls each row's value from the previous row *within its own
# segment* - the grouping is what stops December of one segment leaking into January
# of the next. That's why this survives a re-sort and a plain cell offset wouldn't.
fpa_df["rev_prev"] = fpa_df.groupby("segment")["revenue_actual"].shift(1)
fpa_df["mom_change"] = fpa_df["revenue_actual"] - fpa_df["rev_prev"]
fpa_df["mom_pct"] = fpa_df["mom_change"] / fpa_df["rev_prev"]
fpa_df[["month", "segment", "revenue_actual", "mom_change", "mom_pct"]].tail(12)

# Step 3 (A22): year-over-year - same pattern, shift 12 rows (12 months) back
fpa_df["rev_yoy_prior"] = fpa_df.groupby("segment")["revenue_actual"].shift(12)
fpa_df["yoy_pct"] = (fpa_df["revenue_actual"] - fpa_df["rev_yoy_prior"]) / fpa_df["rev_yoy_prior"]
fpa_df[["month", "segment", "revenue_actual", "yoy_pct"]].tail(6)

# Step 4 (A28): T&E lagged 2 months, to line up against current revenue next section
fpa_df["te_lag2"] = fpa_df.groupby("segment")["te_expenses"].shift(2)
fpa_df[["month", "segment", "revenue_actual", "te_expenses", "te_lag2"]].tail(8)


# Section 5 - rolling + resampling (sheet 05_rolling_resample)

# Step 1 (A8): 12-month rolling correlation of revenue vs lagged T&E, per segment.
# roll_corr takes one segment's rows (g) and returns a Series: at each month it
# correlates the trailing 12 months of revenue against the trailing 12 of te_lag2,
# so the number moves over time instead of being one static correlation.
def roll_corr(g):
    return g["revenue_actual"].rolling(12).corr(g["te_lag2"])

# apply() runs roll_corr once per segment. group_keys=False keeps the result flat and
# index-aligned with fpa_df - without it pandas prepends the segment as an extra index
# level and the assignment back into the column won't line up.
fpa_df["roll_corr"] = fpa_df.groupby("segment", group_keys=False).apply(roll_corr)
fpa_df[["month", "segment", "roll_corr"]].dropna().tail(12)

# Step 2 (A16): monthly company totals, then roll up to quarter-end
# groupby("month").agg({...}) collapses the six segments into one company-wide row per
# month. resample("QE") then rebuckets those monthly rows into quarters - it only works
# because the index is a real datetime (set back in Section 3). QE = quarter end;
# MS is month start, YE is year end.
co_df = fpa_df.groupby("month").agg({
    "revenue_actual": "sum",
    "revenue_budget": "sum",
    "te_expenses": "sum",
})
q_df = co_df.resample("QE").sum()
q_df["variance"] = q_df["revenue_actual"] - q_df["revenue_budget"]
q_df.tail(6)

# Step 3 (A24): plot the rolling correlation
import seaborn as sns
import matplotlib.pyplot as plt
sub_df = fpa_df.dropna(subset=["roll_corr"])                        # drop the early months before the window fills
sns.lineplot(data=sub_df, x="month", y="roll_corr", hue="segment") # hue draws one line per segment
plt.axhline(0, color="gray", linestyle="--", linewidth=1)          # zero reference line
plt.title("12-mo rolling correlation: revenue vs T&E (lag 2)")
plt.tight_layout()

# Step 4 (A32, optional): quarterly variance as a percent of budget
q_df["variance_pct"] = q_df["variance"] / q_df["revenue_budget"]
q_df[["variance", "variance_pct"]].tail(8)


# Section 6 - relationships (sheet 06_relationships)

# Step 1 (A8): monthly metrics table, plus DSO.
# This uses named aggregation - each output column is defined as name=(source_column,
# function), which is cleaner than agg({...}) when you want to rename as you sum.
metrics_df = fpa_df.groupby("month").agg(
    revenue=("revenue_actual", "sum"),
    opex=("opex_actual", "sum"),
    ar=("ar_balance", "sum"),
    te=("te_expenses", "sum"),
    headcount=("headcount", "sum"),
)
metrics_df["dso"] = metrics_df["ar"] / metrics_df["revenue"] * 30   # days sales outstanding (AR / revenue, scaled to a 30-day month)
metrics_df.head()

# Step 2 (A16): correlation matrix - every metric against every other, -1 to 1
metrics_df.corr().round(2)

# Step 3 (A22): same matrix as a heatmap.
# annot=True prints the number in each cell; center=0 anchors the colormap midpoint at
# zero so positive/negative correlations read as opposite colors; fmt=".2f" formats labels.
import seaborn as sns
import matplotlib.pyplot as plt
sns.heatmap(metrics_df.corr(), annot=True, cmap="RdGy_r", center=0, fmt=".2f")
plt.tight_layout()

# Step 4 (A30, optional): pairplot - scatter of every pair, distributions on the diagonal
sns.pairplot(metrics_df)
plt.tight_layout()


# Section 7 - forecast (sheet 07_forecast)

# Step 1 (A8): total revenue per month as a Series (one column over time, so no _df suffix)
ts = fpa_df.groupby("month")["revenue_actual"].sum().sort_index()
ts.tail(6)

# Step 2 (A14): plain-language YoY summary (set output to Excel Value so the string spills).
# tail(24).head(12) grabs the 12 months *before* the last 12. The f-string formatting:
# :,.0f = thousands separators, no decimals; :.1% = show as a percent with one decimal.
last_12 = ts.tail(12).sum()
prior_12 = ts.tail(24).head(12).sum()
yoy = (last_12 - prior_12) / prior_12
f"Last 12 mo: ${last_12:,.0f}. Prior 12 mo: ${prior_12:,.0f}. YoY: {yoy:.1%}."

# Step 3 (A20): Holt-Winters forecast, 12 months out.
# ExponentialSmoothing models level + trend + seasonality. The kwargs are the whole point,
# because unlike Excel's FORECAST.ETS you can see and defend them:
#   trend="add"          -> a straight-line trend that adds a fixed amount each period
#   seasonal="add"       -> a seasonal swing of constant size (use "mul" if it grows with the level)
#   seasonal_periods=12  -> length of one cycle; 12 for monthly-with-annual seasonality
# .fit() estimates the parameters from ts; .forecast(12) projects the next 12 months.
from statsmodels.tsa.holtwinters import ExponentialSmoothing
model = ExponentialSmoothing(
    ts,
    trend="add",
    seasonal="add",
    seasonal_periods=12,
).fit()
fcst = model.forecast(12).round(0)
fcst

# Step 4 (A28, optional): plot actual, fitted, and forecast.
# model.fittedvalues is what the model predicts for the *past* - overlaying it on the
# actuals shows how well the model tracks history before you trust its future.
import matplotlib.pyplot as plt
fitted = model.fittedvalues
ax = ts.plot(label="Actual", color="gray")                          # reuse this axis for the next two lines
fitted.plot(ax=ax, label="Fit", linestyle="--", color="#707070")
fcst.plot(ax=ax, label="Forecast", color="#CF3338", linewidth=2)
ax.set_title("Revenue: actual, fit, and 12-mo forecast")
ax.legend()
plt.tight_layout()
