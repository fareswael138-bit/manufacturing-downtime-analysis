"""
Next-day downtime forecast and batch estimate.

Prints the results and writes downtime_forecast.xlsx. The workbook uses
live formulas, so it recalculates when you change the inputs on the
Forecast sheet.

Method
- Downtime per batch = Production Duration - Min batch time.
- Downtime per batch is forecast from the most recent batches:
  typical = average, calm/bad = 10th/90th percentile.
- Batches tomorrow = complete batches that fit in the planned run time.
"""

import io

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------
# 1. DATA
# Sample typed from the screenshots. For full exports, replace each
# string with pd.read_csv("file.csv").
# ---------------------------------------------------------------
FACTORS_CSV = """Factor,Description,Operator Error
1,Emergency stop,No
2,Batch change,Yes
3,Labeling error,No
4,Inventory shortage,No
5,Product spill,Yes
6,Machine adjustment,Yes
7,Machine failure,No
8,Batch coding error,Yes
9,Conveyor belt jam,No
10,Calibration error,Yes
11,Label switch,Yes
12,Other,No
"""

PRODUCTS_CSV = """Product,Flavor,Size,Min batch time
OR-600,Orange,600 ml,60
LE-600,Lemon lime,600 ml,60
CO-600,Cola,600 ml,60
DC-600,Diet Cola,600 ml,60
RB-600,Root Berry,600 ml,60
CO-2L,Cola,2 L,98
"""

PRODUCTION_CSV = """Date,Product,Batch,Operator,Production Duration
2024-08-29,OR-600,422111,Mac,135
2024-08-29,LE-600,422112,Mac,100
2024-08-29,LE-600,422113,Mac,110
2024-08-29,LE-600,422114,Mac,100
2024-08-29,LE-600,422115,Charlie,84
2024-08-29,LE-600,422116,Charlie,60
2024-08-29,LE-600,422117,Charlie,75
2024-08-30,CO-600,422118,Dee,120
2024-08-30,CO-600,422119,Dee,85
2024-08-30,CO-600,422120,Dee,112
2024-08-30,CO-600,422121,Dennis,75
2024-08-30,CO-600,422122,Dennis,85
2024-08-30,CO-600,422123,Dennis,133
2024-08-30,CO-600,422124,Dennis,100
2024-08-30,CO-600,422125,Charlie,80
2024-08-30,CO-600,422126,Charlie,104
2024-08-30,CO-600,422127,Charlie,83
2024-08-30,CO-600,422128,Charlie,112
2024-08-30,CO-600,422129,Charlie,75
2024-08-31,CO-600,422130,Dee,80
2024-08-31,CO-600,422131,Dee,90
2024-08-31,CO-600,422132,Dee,60
2024-08-31,DC-600,422133,Dee,80
2024-08-31,DC-600,422134,Mac,110
2024-08-31,DC-600,422135,Mac,105
2024-08-31,DC-600,422136,Mac,60
2024-09-02,RB-600,422137,Dee,105
2024-09-02,RB-600,422138,Dee,80
2024-09-02,RB-600,422139,Dee,95
2024-09-02,RB-600,422140,Dee,123
2024-09-02,RB-600,422141,Dennis,67
2024-09-02,RB-600,422142,Dennis,90
2024-09-02,RB-600,422143,Dennis,118
2024-09-02,CO-2L,422144,Dennis,152
2024-09-02,CO-2L,422145,Charlie,120
2024-09-02,CO-2L,422146,Charlie,160
2024-09-02,CO-2L,422147,Charlie,205
2024-09-03,CO-2L,422148,Mac,130
"""

DOWNTIME_CSV = """Batch,FactorID,DownTime Duration
422111,2,60
422111,7,15
422112,2,20
422112,8,20
422113,2,50
422114,4,25
422114,6,15
422115,10,24
422117,2,10
422117,6,5
422118,6,14
422118,7,16
422118,11,10
422118,12,20
422119,4,25
422120,4,20
422120,5,15
422120,9,17
422121,7,15
422122,7,25
422123,4,43
422123,7,30
422124,5,20
422124,6,20
422125,11,10
422125,12,10
422126,8,44
422127,6,23
422128,5,22
422128,7,30
422129,12,15
422130,2,20
422131,4,20
422131,10,10
422133,7,20
422134,7,30
422134,8,20
"""

factors = pd.read_csv(io.StringIO(FACTORS_CSV))
downtime = pd.read_csv(io.StringIO(DOWNTIME_CSV))
prod = pd.read_csv(io.StringIO(PRODUCTION_CSV), parse_dates=["Date"])
products = pd.read_csv(io.StringIO(PRODUCTS_CSV))

# ---------------------------------------------------------------
# 2. SETTINGS
# ---------------------------------------------------------------
RECENT_BATCHES = 20          # forecast learns from the latest N batches
PLANNED_MINUTES = None       # tomorrow's run time in minutes; None = median past day
OUTPUT_XLSX = "downtime_forecast.xlsx"

# ---------------------------------------------------------------
# 3. BATCH TABLE (one row per batch)
# ---------------------------------------------------------------
batches = (prod.merge(products[["Product", "Min batch time"]], on="Product", how="left")
               .sort_values("Batch")
               .reset_index(drop=True))

# Pattern in the data: Production Duration = Min batch time + downtime
batches["Downtime (min)"] = batches["Production Duration"] - batches["Min batch time"]

# The downtime log only covers batches up to its last row. Later batches
# have no logged rows yet, so their logged value stays blank.
logged = downtime.groupby("Batch")["DownTime Duration"].sum()
last_logged = int(downtime["Batch"].max())


def logged_min(batch):
    if batch in logged.index:
        return float(logged[batch])
    return 0.0 if batch <= last_logged else np.nan


batches["Logged (min)"] = batches["Batch"].map(logged_min)
covered = batches["Logged (min)"].notna()
mismatch = batches.loc[covered & (batches["Downtime (min)"] != batches["Logged (min)"]), "Batch"].tolist()
print(f"Downtime log covers batches up to {last_logged}; later batches use production time.")
print(f"Mismatches in covered batches: {mismatch if mismatch else 'none'}\n")

# ---------------------------------------------------------------
# 4. DAILY SUMMARY
# ---------------------------------------------------------------
daily = batches.groupby("Date").agg(
    batches=("Batch", "count"),
    operating_min=("Production Duration", "sum"),
    downtime_min=("Downtime (min)", "sum"),
)
daily["downtime_%"] = (100 * daily["downtime_min"] / daily["operating_min"]).round(1)
print("DAILY SUMMARY")
print(daily.to_string())
print()

# ---------------------------------------------------------------
# 5. FORECAST DOWNTIME PER BATCH
# ---------------------------------------------------------------
recent = batches.tail(RECENT_BATCHES)
dt = recent["Downtime (min)"].to_numpy(dtype=float)
run_per_batch = recent["Min batch time"].mean()   # productive minutes per batch

scenarios = {
    "Calm day": np.percentile(dt, 10),
    "Typical day": dt.mean(),
    "Bad day": np.percentile(dt, 90),
}

# ---------------------------------------------------------------
# 6. TOMORROW: downtime and number of batches
# ---------------------------------------------------------------
if PLANNED_MINUTES is not None:
    planned = float(PLANNED_MINUTES)
    source = "your setting"
else:
    planned = float(daily["operating_min"].median())   # median: robust to a partial last day
    source = "median of past production days"

rows = []
for name, d in scenarios.items():
    cycle = run_per_batch + d            # minutes per batch, downtime included
    n = int(planned // cycle)            # complete batches that fit
    rows.append({
        "Scenario": name,
        "Downtime per batch (min)": round(d, 1),
        "Cycle per batch (min)": round(cycle, 1),
        "Batches": n,
        "Predicted downtime (min)": round(n * d, 1),
        "Productive time (min)": round(n * run_per_batch, 1),
        "Unused time (min)": round(planned - n * cycle, 1),
    })
result = pd.DataFrame(rows)

typical = result.loc[result["Scenario"] == "Typical day"].iloc[0]
print(f"Planned run time tomorrow: {planned:.0f} min ({source})\n")
print(result.to_string(index=False))
print()
print("=" * 52)
print(f"  EXPECTED BATCHES TOMORROW: {typical['Batches']}")
print(f"  Expected downtime:         {typical['Predicted downtime (min)']:.1f} min")
print(f"  Likely range:              {result['Batches'].min()} to {result['Batches'].max()} batches")
print("=" * 52)
print()

# ---------------------------------------------------------------
# 7. WHY: causes of downtime (logged table)
# ---------------------------------------------------------------
log = downtime.merge(factors, left_on="FactorID", right_on="Factor", how="left")
total_logged = log["DownTime Duration"].sum()
cause_totals = (log.groupby("Description")["DownTime Duration"].sum()
                   .reindex(factors["Description"], fill_value=0)
                   .sort_values(ascending=False))
print("TOP CAUSES (logged minutes)")
print(cause_totals.head(5).to_string())
operator_min = log.loc[log["Operator Error"] == "Yes", "DownTime Duration"].sum()
print(f"\nOperator-related share of logged downtime: {operator_min / total_logged:.0%}\n")

# ---------------------------------------------------------------
# 8. EXCEL EXPORT (formulas, so the workbook recalculates on change)
# ---------------------------------------------------------------
ARIAL = "Arial"
BLUE, BLACK = "0000FF", "000000"
HEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="FFFF00")
DATE_FMT = "ddd dd-mmm-yyyy"


def put(ws, ref, value, fmt=None, color=BLACK, bold=False, fill=None, wrap=False):
    cell = ws[ref]
    cell.value = value
    cell.font = Font(name=ARIAL, size=10, bold=bold, color=color)
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if wrap:
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    return cell


def header(ws, row, labels):
    for col, text in enumerate(labels, start=1):
        put(ws, f"{get_column_letter(col)}{row}", text, bold=True, fill=HEADER_FILL, wrap=True)


def set_widths(ws, widths):
    for col, width in widths.items():
        ws.column_dimensions[col].width = width


wb = Workbook()
fc = wb.active
fc.title = "Forecast"
bt = wb.create_sheet("Batches")
dy = wb.create_sheet("Daily")
dl = wb.create_sheet("Downtime Log")
cs = wb.create_sheet("Causes")

# ---- Batches ----
last_b = len(batches) + 1
header(bt, 1, ["Batch", "Date", "Product", "Operator", "Production duration (min)",
               "Min batch time (min)", "Downtime (min)", "Logged downtime (min)",
               "Log check", "In recent window", "Recent downtime (min)"])
for i, (_, r) in enumerate(batches.iterrows(), start=2):
    put(bt, f"A{i}", int(r["Batch"]), color=BLUE)
    put(bt, f"B{i}", r["Date"].to_pydatetime(), fmt=DATE_FMT, color=BLUE)
    put(bt, f"C{i}", r["Product"], color=BLUE)
    put(bt, f"D{i}", r["Operator"], color=BLUE)
    put(bt, f"E{i}", int(r["Production Duration"]), fmt="#,##0", color=BLUE)
    put(bt, f"F{i}", int(r["Min batch time"]), fmt="#,##0", color=BLUE)
    put(bt, f"G{i}", f"=E{i}-F{i}", fmt="#,##0")
    lg = r["Logged (min)"]
    put(bt, f"H{i}", None if pd.isna(lg) else float(lg), fmt="#,##0", color=BLUE)
    put(bt, f"I{i}", f'=IF(H{i}="","No log yet",IF(G{i}=H{i},"OK","Mismatch"))')
    put(bt, f"J{i}", f'=IF(ROW()-1>COUNT($A$2:$A${last_b})-Forecast!$B$6,"Yes","No")')
    put(bt, f"K{i}", f'=IF(J{i}="Yes",G{i},"")', fmt="#,##0")
bt.freeze_panes = "A2"
set_widths(bt, {"A": 10, "B": 18, "C": 10, "D": 11, "E": 16, "F": 16,
                "G": 14, "H": 16, "I": 13, "J": 14, "K": 18})

# ---- Daily ----
header(dy, 1, ["Date", "Batches", "Operating time (min)", "Downtime (min)",
               "Downtime % of operating time"])
for i, (day, _) in enumerate(daily.iterrows(), start=2):
    put(dy, f"A{i}", day.to_pydatetime(), fmt=DATE_FMT, color=BLUE)
    put(dy, f"B{i}", f"=COUNTIF(Batches!$B$2:$B${last_b},A{i})", fmt="0")
    put(dy, f"C{i}", f"=SUMIF(Batches!$B$2:$B${last_b},A{i},Batches!$E$2:$E${last_b})", fmt="#,##0")
    put(dy, f"D{i}", f"=SUMIF(Batches!$B$2:$B${last_b},A{i},Batches!$G$2:$G${last_b})", fmt="#,##0")
    put(dy, f"E{i}", f"=IF(C{i}=0,0,D{i}/C{i})", fmt="0.0%")
last_d = len(daily) + 1
dy.freeze_panes = "A2"
set_widths(dy, {"A": 18, "B": 10, "C": 20, "D": 16, "E": 26})

# ---- Downtime Log ----
header(dl, 1, ["Batch", "FactorID", "Description", "Operator error", "Downtime (min)"])
for i, (_, r) in enumerate(log.iterrows(), start=2):
    put(dl, f"A{i}", int(r["Batch"]), color=BLUE)
    put(dl, f"B{i}", int(r["FactorID"]), color=BLUE)
    put(dl, f"C{i}", r["Description"], color=BLUE)
    put(dl, f"D{i}", r["Operator Error"], color=BLUE)
    put(dl, f"E{i}", int(r["DownTime Duration"]), fmt="#,##0", color=BLUE)
last_l = len(log) + 1
dl.freeze_panes = "A2"
set_widths(dl, {"A": 10, "B": 10, "C": 24, "D": 15, "E": 15})

# ---- Causes ----
last_c = len(cause_totals) + 1
tot = last_c + 1
op_flag = factors.set_index("Description")["Operator Error"]
header(cs, 1, ["Description", "Operator error", "Downtime (min)", "Share of logged downtime"])
for i, desc in enumerate(cause_totals.index, start=2):
    put(cs, f"A{i}", desc)
    put(cs, f"B{i}", op_flag[desc], color=BLUE)
    put(cs, f"C{i}", f"=SUMIF('Downtime Log'!$C$2:$C${last_l},A{i},'Downtime Log'!$E$2:$E${last_l})",
        fmt="#,##0")
    put(cs, f"D{i}", f"=IF($C${tot}=0,0,C{i}/$C${tot})", fmt="0.0%")
put(cs, f"A{tot}", "Total", bold=True)
put(cs, f"C{tot}", f"=SUM(C2:C{last_c})", fmt="#,##0", bold=True)
put(cs, f"D{tot}", f"=SUM(D2:D{last_c})", fmt="0.0%", bold=True)
put(cs, f"A{tot + 2}", "Operator-related share of logged downtime")
put(cs, f"C{tot + 2}", f'=IF(C{tot}=0,0,SUMIF(B2:B{last_c},"Yes",C2:C{last_c})/C{tot})', fmt="0.0%")
put(cs, f"A{tot + 4}", f"Logged downtime rows end at batch {last_logged}. "
                       f"Later batches have no cause breakdown yet.")
cs.freeze_panes = "A2"
set_widths(cs, {"A": 36, "B": 16, "C": 16, "D": 24})

# ---- Forecast (inputs, calculations, results) ----
put(fc, "A1", "Next-day downtime and batch forecast", bold=True)
put(fc, "A2", "Predicted by downtime_forecast.py. Blue on yellow = input you can change. Black = formula.")

put(fc, "A4", "INPUTS", bold=True)
put(fc, "A5", "Planned run time tomorrow (min)")
put(fc, "B5", PLANNED_MINUTES, fmt="#,##0", color=BLUE, fill=INPUT_FILL)
put(fc, "C5", "Leave blank to use the median of past production days.")
put(fc, "A6", "Recent batches the forecast learns from")
put(fc, "B6", RECENT_BATCHES, fmt="0", color=BLUE, fill=INPUT_FILL)
put(fc, "C6", "Latest N batches in the Batches sheet.")

put(fc, "A8", "CALCULATED", bold=True)
put(fc, "A9", "Planned run time used (min)")
put(fc, "B9", f'=IF(B5="",MEDIAN(Daily!$C$2:$C${last_d}),B5)', fmt="#,##0")
put(fc, "A10", "Productive minutes per batch (recent average)")
put(fc, "B10", f'=AVERAGEIF(Batches!$J$2:$J${last_b},"Yes",Batches!$F$2:$F${last_b})', fmt="0.0")
put(fc, "A11", "Recent batches used")
put(fc, "B11", f'=COUNTIF(Batches!$J$2:$J${last_b},"Yes")', fmt="0")

header(fc, 13, ["Scenario", "Downtime per batch (min)", "Cycle per batch (min)", "Batches",
                "Predicted downtime (min)", "Productive time (min)", "Unused time (min)"])
scenario_formulas = [
    ("Calm day", f"=PERCENTILE(Batches!$K$2:$K${last_b},0.1)"),
    ("Typical day", f"=AVERAGE(Batches!$K$2:$K${last_b})"),
    ("Bad day", f"=PERCENTILE(Batches!$K$2:$K${last_b},0.9)"),
]
for r, (name, dt_formula) in enumerate(scenario_formulas, start=14):
    put(fc, f"A{r}", name)
    put(fc, f"B{r}", dt_formula, fmt="0.0")
    put(fc, f"C{r}", f"=$B$10+B{r}", fmt="0.0")
    put(fc, f"D{r}", f"=INT($B$9/C{r})", fmt="0")
    put(fc, f"E{r}", f"=D{r}*B{r}", fmt="0.0")
    put(fc, f"F{r}", f"=D{r}*$B$10", fmt="0.0")
    put(fc, f"G{r}", f"=$B$9-D{r}*C{r}", fmt="0.0")

put(fc, "A18", "EXPECTED TOMORROW", bold=True)
put(fc, "A19", "Expected batches")
put(fc, "B19", "=D15", fmt="0", bold=True)
put(fc, "A20", "Expected downtime (min)")
put(fc, "B20", "=E15", fmt="0.0", bold=True)
put(fc, "A21", "Fewest batches (bad day)")
put(fc, "B21", "=MIN(D14:D16)", fmt="0")
put(fc, "A22", "Most batches (calm day)")
put(fc, "B22", "=MAX(D14:D16)", fmt="0")

put(fc, "A24", "NOTES", bold=True)
put(fc, "A25", "Downtime per batch = production duration minus the product's minimum batch time.")
put(fc, "A26", f"Downtime log covers batches up to {last_logged}; later batches use production time only.")
put(fc, "A27", "Calm and bad days use the 10th and 90th percentile of recent downtime per batch.")
put(fc, "A28", "Batches = complete batches that fit: run time / (productive minutes + downtime per batch), "
               "rounded down.")
put(fc, "A29", "Small sample: treat this as a rough planning estimate, not a precise prediction.")
set_widths(fc, {"A": 46, "B": 20, "C": 20, "D": 14, "E": 22, "F": 22, "G": 20})

wb.calculation.fullCalcOnLoad = True
wb.save(OUTPUT_XLSX)
print(f"Excel workbook written to {OUTPUT_XLSX}")

# ---------------------------------------------------------------
# 9. POWER BI CSV EXPORT (plain tables: no formulas, no sheet layout)
# ---------------------------------------------------------------
pbi_batches = batches.rename(columns={
    "Production Duration": "Production duration (min)",
    "Min batch time": "Min batch time (min)",
    "Logged (min)": "Logged downtime (min)",
})[["Batch", "Date", "Product", "Operator", "Production duration (min)",
    "Min batch time (min)", "Downtime (min)", "Logged downtime (min)"]].copy()
pbi_batches["Logged downtime (min)"] = pbi_batches["Logged downtime (min)"].astype("Int64")
pbi_batches.to_csv("powerbi_batches.csv", index=False, date_format="%Y-%m-%d")

pbi_log = log.rename(columns={
    "Operator Error": "Operator error",
    "DownTime Duration": "Downtime (min)",
})[["Batch", "FactorID", "Description", "Operator error", "Downtime (min)"]]
pbi_log.to_csv("powerbi_downtime_log.csv", index=False)

result.to_csv("powerbi_scenarios.csv", index=False)
print("Power BI files written: powerbi_batches.csv, powerbi_downtime_log.csv, powerbi_scenarios.csv")
