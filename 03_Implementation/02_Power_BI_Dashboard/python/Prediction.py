import pandas as pd

# ==========================================
# Manufacturing Downtime Prediction
# Uses the cleaned tables exported from Power BI
# ==========================================

FILE_NAME = "Manufacturing_Data.xlsx"

# 1. Read the three Excel sheets
prod = pd.read_excel(FILE_NAME, sheet_name="Line productivity")
down = pd.read_excel(FILE_NAME, sheet_name="Line downtime")
products = pd.read_excel(FILE_NAME, sheet_name="Products")

# Remove accidental leading/trailing spaces from column names
for table in (prod, down, products):
    table.columns = table.columns.astype(str).str.strip()

# 2. Prepare data types
prod["Date"] = pd.to_datetime(prod["Date"])
down["DownTime Duration"] = pd.to_numeric(
    down["DownTime Duration"], errors="coerce"
).fillna(0)
products["Min batch time"] = pd.to_numeric(
    products["Min batch time"], errors="coerce"
)

# 3. Sum all downtime records belonging to the same batch
downtime_by_batch = (
    down.groupby("Batch", as_index=False)["DownTime Duration"].sum()
)

# Attach each batch's production date to its downtime
batch_dates = prod[["Batch", "Date"]].drop_duplicates()
downtime_with_dates = downtime_by_batch.merge(
    batch_dates, on="Batch", how="left"
)

# 4. Calculate total downtime for each production date
daily_downtime = (
    downtime_with_dates.groupby("Date", as_index=False)["DownTime Duration"]
    .sum()
    .rename(columns={"DownTime Duration": "Actual Downtime (min)"})
)

# Keep all calendar dates; dates without production are shown separately.
calendar = pd.DataFrame({
    "Date": pd.date_range(
        prod["Date"].min(), prod["Date"].max(), freq="D"
    )
})
daily_downtime = calendar.merge(daily_downtime, on="Date", how="left")
daily_downtime["Actual Downtime (min)"] = (
    daily_downtime["Actual Downtime (min)"].fillna(0)
)

# 5. Forecast downtime using the average of recorded operating days
operating_dates = prod["Date"].drop_duplicates()
operating_downtime = daily_downtime[
    daily_downtime["Date"].isin(operating_dates)
]

predicted_downtime = operating_downtime[
    "Actual Downtime (min)"
].mean()

next_day = prod["Date"].max() + pd.Timedelta(days=1)

# 6. Calculate next-day theoretical production capacity
available_time = 24 * 60  # 24 hours = 1,440 minutes
remaining_time = available_time - predicted_downtime

# Calculate the average minimum batch time using the actual historical
# product mix (38 batches), rather than averaging the six product types equally.
batch_mix = prod.merge(
    products[["Product", "Min batch time"]],
    on="Product",
    how="left",
    validate="many_to_one"
)

if batch_mix["Min batch time"].isna().any():
    missing_products = batch_mix.loc[
        batch_mix["Min batch time"].isna(), "Product"
    ].unique()
    raise ValueError(
        f"Missing minimum batch time for: {missing_products}"
    )

average_min_batch_time = batch_mix["Min batch time"].mean()
potential_batches = int(remaining_time // average_min_batch_time)

# 7. Create output tables
prediction = pd.DataFrame([{
    "Forecast Date": next_day,
    "Operating Hours": 24,
    "Available Production Time (min)": available_time,
    "Predicted Downtime (min)": predicted_downtime,
    "Remaining Production Time (min)": remaining_time
}])

capacity = pd.DataFrame([{
    "Forecast Date": next_day,
    "Available Production Time (min)": available_time,
    "Predicted Downtime (min)": predicted_downtime,
    "Remaining Production Time (min)": remaining_time,
    "Average Minimum Batch Time (min)": average_min_batch_time,
    "Theoretical Potential Batches": potential_batches
}])

# 8. Export results for Power BI
with pd.ExcelWriter("Prediction_Results.xlsx", engine="openpyxl") as writer:
    daily_downtime.to_excel(
        writer, sheet_name="Historical Downtime", index=False
    )
    prediction.to_excel(
        writer, sheet_name="Downtime Prediction", index=False
    )
    capacity.to_excel(
        writer, sheet_name="Production Capacity", index=False
    )

print("Prediction completed!")
print(f"Forecast date: {next_day.date()}")
print(f"Predicted downtime: {predicted_downtime:.1f} minutes")
print(f"Remaining production time: {remaining_time:.1f} minutes")
print(f"Average minimum batch time: {average_min_batch_time:.1f} minutes")
print(f"Theoretical potential batches: {potential_batches}")
print("Results saved in Prediction_Results.xlsx")
