
# CELL 1 - Import libraries

import pandas as pd
import numpy as np
from datetime import date
import warnings
warnings.filterwarnings("ignore")

print("Libraries loaded successfully")
print(f"  pandas  : {pd.__version__}")
print(f"  numpy   : {np.__version__}")


# CELL 2 - File paths

FILE_FM = "/lakehouse/default/Files/FM_ED_Metrics_FY_26.xlsx"
FILE_MM = "/lakehouse/default/Files/MM_ED_Metrics_FY_26.xlsx"
FILE_BR = "/lakehouse/default/Files/BR_ED_Metrics_FY_26.xlsx"

# Delta table names -- these will appear under Tables in Lakehouse
TABLE_DAILY   = "ed_daily_metrics"
TABLE_MONTHLY = "ed_monthly_summary"

import os
for label, path in [("FM", FILE_FM), ("MM", FILE_MM), ("BR", FILE_BR)]:
    exists = os.path.exists(path)
    size   = round(os.path.getsize(path) / 1024, 1) if exists else 0
    print(f"  {label}: {'FOUND' if exists else 'NOT FOUND -- check path'} | {path} | {size} KB")


# CELL 3 - Calendar and column constants

# Fiscal year: FY26 starts July 2025
FISCAL_MONTH_ORDER = {
    7:1, 8:2, 9:3, 10:4, 11:5, 12:6,
    1:7, 2:8, 3:9, 4:10, 5:11, 6:12
}

# Maximum calendar days per month (Feb 2026 is non-leap year = 28 days)
DAYS_IN_MONTH = {
    1:31, 2:28, 3:31, 4:30, 5:31, 6:30,
    7:31, 8:31, 9:30, 10:31, 11:30, 12:31
}

# Sheet name -> (calendar_year, month_num)
# Covers all three naming conventions across FM, MM, and BR files:
#   FM: "July 25", "August 25" (duplicate), "Aug 25", "Sept 25" ...
#   MM: "July 25", "Aug 25", "Sept 25" ...
#   BR: "July 25", "AUG 25", "SEPT 25" ... (uppercase variants)
SHEET_MAP = {
    "July 25":   (2025,  7),
    "Aug 25":    (2025,  8),
    "August 25": (2025,  8),   
    "AUG 25":    (2025,  8),  
    "Sept 25":   (2025,  9),
    "SEPT 25":   (2025,  9),   
    "Oct 25":    (2025, 10),
    "Nov 25":    (2025, 11),
    "Dec 25":    (2025, 12),
    "Jan 26":    (2026,  1),
    "Feb 26":    (2026,  2),
    "March 26":  (2026,  3),
    "April 26":  (2026,  4),
}

# FM column map: 29 columns -- NO Transfers column
FM_COL_MAP = {
    0:  "day",
    1:  "er_volume",
    2:  "provider_productivity",
    3:  "er_admits",
    4:  "er_adm_pct",       
    5:  "lwbs",
    6:  "lwbs_pct",
    7:  "ama",
    8:  "ama_pct",
    9:  "total_lwot_ama",
    10: "pct_total_lwot_ama",
    11: "dc_los_min",
    12: "adm_los_min",
    13: "floor_30min_avg",
    14: "floor_30min_pct",
    15: "door_to_bed_min",
    16: "bed_to_dr_exam_min",
    17: "door_to_doc_min",
    18: "door_to_triage_10min_pct",
    19: "esi_1",
    20: "esi_2",
    21: "esi_3",
    22: "esi_4",
    23: "esi_5",
    24: "ems_volume",
    25: "admit_holds",
    26: "holds_gt_4h",
    27: "psych_holds",
    28: "notes",
}

# MM and BR column map: 30 columns -- HAS Transfers at positions 4 and 5
MM_BR_COL_MAP = {
    0:  "day",
    1:  "er_volume",
    2:  "provider_productivity",
    3:  "er_admits",
    4:  "transfers",               
    5:  "er_adm_transfers_pct",  
    6:  "lwbs",
    7:  "lwbs_pct",
    8:  "ama",
    9:  "ama_pct",
    10: "total_lwot_ama",
    11: "pct_total_lwot_ama",
    12: "dc_los_min",
    13: "adm_los_min",
    14: "floor_30min_avg",
    15: "floor_30min_pct",
    16: "door_to_bed_min",
    17: "bed_to_dr_exam_min",
    18: "door_to_doc_min",
    19: "door_to_triage_10min_pct",
    20: "esi_1",
    21: "esi_2",
    22: "esi_3",
    23: "esi_4",
    24: "esi_5",
    25: "ems_volume",
    26: "admit_holds",
    27: "holds_gt_4h",
    28: "psych_holds",
    29: "notes",
}

# Numeric columns per facility type (everything except day and notes)
FM_NUMERIC_COLS    = [v for k, v in FM_COL_MAP.items()     if k not in (0, 28)]
MM_BR_NUMERIC_COLS = [v for k, v in MM_BR_COL_MAP.items()  if k not in (0, 29)]

# Percentage columns stored as decimals 0.0-1.0 in source data
PCT_COLS = [
    "er_adm_pct", "lwbs_pct", "ama_pct", "pct_total_lwot_ama",
    "floor_30min_pct", "er_adm_transfers_pct", "door_to_triage_10min_pct",
]

# Final column order for ed_daily_metrics output table
OUTPUT_COLS = [
    "facility", "fiscal_year", "calendar_year", "month_num", "month_name",
    "fiscal_month_num", "date", "day", "day_of_week",
    "er_volume", "provider_productivity",
    "er_admits", "er_adm_pct",
    "transfers", "er_adm_transfers_pct",
    "lwbs", "lwbs_pct",
    "ama", "ama_pct",
    "total_lwot_ama", "pct_total_lwot_ama",
    "dc_los_min", "adm_los_min",
    "floor_30min_avg", "floor_30min_pct",
    "door_to_bed_min", "bed_to_dr_exam_min", "door_to_doc_min",
    "door_to_triage_10min_pct",
    "esi_1", "esi_2", "esi_3", "esi_4", "esi_5",
    "ems_volume", "admit_holds", "holds_gt_4h", "psych_holds",
    "notes", "data_source_file",
]

print("Constants defined successfully")
print(f"  SHEET_MAP entries      : {len(SHEET_MAP)}")
print(f"  FM columns mapped      : {len(FM_COL_MAP)}")
print(f"  MM/BR columns mapped   : {len(MM_BR_COL_MAP)}")
print(f"  Output columns defined : {len(OUTPUT_COLS)}")


# CELL 4 - Helper functions

def clean_numeric(val):
    if val is None:
        return np.nan
    if isinstance(val, float) and np.isnan(val):
        return np.nan
    s = str(val).strip()
    # Known non-numeric placeholders
    if s in ("", "-", "%", "N/A", "#DIV/0!", "nan", "NaN"):
        return np.nan
    # Remove stray % suffix (FM LWBS data entry error)
    s = s.replace("%", "").strip()
    # Fix double-dot typo: '6..96' -> '6.96'
    if s.count(".") > 1:
        first = s.index(".")
        s = s[:first + 1] + s[first + 1:].replace(".", "")
    if s == "":
        return np.nan
    try:
        return round(float(s), 4)
    except ValueError:
        return np.nan


def get_max_valid_day(cal_year, month_num):
    if month_num == 2:
        is_leap = (cal_year % 4 == 0 and cal_year % 100 != 0) or (cal_year % 400 == 0)
        return 29 if is_leap else 28
    return DAYS_IN_MONTH[month_num]


def month_name_from_num(m):
    return {
        1: "January",   2: "February",  3: "March",
        4: "April",     5: "May",       6: "June",
        7: "July",      8: "August",    9: "September",
        10: "October",  11: "November", 12: "December",
    }[m]


def get_day_of_week(cal_year, month_num, day):
    try:
        return date(cal_year, month_num, int(day)).strftime("%A")
    except (ValueError, TypeError):
        return None


def load_sheet(path, sheet_name, facility, col_map, numeric_cols):
    cal_year, month_num = SHEET_MAP[sheet_name]
    max_day = get_max_valid_day(cal_year, month_num)

    # Step 1-3: Read raw and apply column names
    raw  = pd.read_excel(path, sheet_name=sheet_name, header=None, dtype=str)
    data = raw.iloc[4:, :len(col_map)].copy()
    data.columns = list(col_map.values())

    # Step 4: Keep only rows with a valid integer day value
    data["day"] = pd.to_numeric(data["day"], errors="coerce")
    data = data[data["day"].notna()].copy()
    data["day"] = data["day"].astype(int)

    # Step 5: Drop days beyond this month's calendar maximum
    data = data[data["day"] <= max_day].copy()

    # Step 6: Drop rows with missing or zero er_volume
    data["er_volume"] = pd.to_numeric(data["er_volume"], errors="coerce")
    data = data[data["er_volume"].notna() & (data["er_volume"] > 0)].copy()

    # Step 7: Clean all numeric columns
    for col in numeric_cols:
        if col in data.columns and col != "er_volume":
            data[col] = data[col].apply(clean_numeric)

    # Step 8: Round percentage columns
    for col in PCT_COLS:
        if col in data.columns:
            data[col] = data[col].apply(
                lambda x: round(x, 4) if pd.notna(x) else np.nan
            )

    # Step 9: Clean notes
    if "notes" in data.columns:
        data["notes"] = data["notes"].apply(
            lambda x: str(x).strip()
            if pd.notna(x) and str(x).strip() not in ("nan", "") else None
        )

    # Step 10: Add metadata columns
    data["facility"]         = facility
    data["fiscal_year"]      = 2026
    data["calendar_year"]    = cal_year
    data["month_num"]        = month_num
    data["month_name"]       = month_name_from_num(month_num)
    data["fiscal_month_num"] = FISCAL_MONTH_ORDER[month_num]
    data["date"] = data["day"].apply(
        lambda d: pd.Timestamp(year=cal_year, month=month_num, day=int(d))
        if pd.notna(d) else pd.NaT
    )
    data["day_of_week"] = data["day"].apply(
        lambda d: get_day_of_week(cal_year, month_num, d) if pd.notna(d) else None
    )

    return data


def process_facility(path, facility, col_map, numeric_cols):
    xl         = pd.ExcelFile(path)
    all_sheets = []
    processed  = set()  # tracks (cal_year, month_num) already loaded

    for sheet in xl.sheet_names:
        if sheet not in SHEET_MAP:
            print(f"    [SKIP] '{sheet}' not recognised in SHEET_MAP")
            continue
        key = SHEET_MAP[sheet]
        if key in processed:
            print(f"    [SKIP] '{sheet}' is a duplicate of {key[0]}-{key[1]:02d}")
            continue
        processed.add(key)

        df = load_sheet(path, sheet, facility, col_map, numeric_cols)
        df["data_source_file"] = os.path.basename(path)
        all_sheets.append(df)
        print(f"    {sheet:<12} -> {key[0]}-{key[1]:02d}  |  {len(df):>3} rows")

    combined = pd.concat(all_sheets, ignore_index=True)
    combined  = combined.sort_values("date").reset_index(drop=True)
    return combined


print("Helper functions defined successfully")


# CELL 5 - Load and clean FM (Florence)

print("=" * 55)
print("LOADING FM (Florence)")
print("=" * 55)

import os

fm_df = process_facility(FILE_FM, "FM_Florence", FM_COL_MAP, FM_NUMERIC_COLS)

# FM has no Transfers columns -- add as NaN to match the unified schema
fm_df["transfers"]            = np.nan
fm_df["er_adm_transfers_pct"] = np.nan

# FM's er_adm_pct is already loaded from the source column (col 4)
# No derivation needed for FM

print(f"\n  FM rows loaded: {len(fm_df)}")
print(f"  Date range    : {fm_df['date'].min().date()} to {fm_df['date'].max().date()}")
print(f"  Avg daily vol : {fm_df['er_volume'].mean():.1f}")


# CELL 6 - Load and clean MM (Murrells Inlet)

print("=" * 55)
print("LOADING MM (Murrells Inlet)")
print("=" * 55)

mm_df = process_facility(FILE_MM, "MM_Murrells_Inlet", MM_BR_COL_MAP, MM_BR_NUMERIC_COLS)

# MM has no standalone ER ADM % column -- only combined ADM+Transfers %
# Derive pure admit rate for apples-to-apples comparison with FM and BR
mm_df["er_adm_pct"] = (mm_df["er_admits"] / mm_df["er_volume"]).round(4)

print(f"\n  MM rows loaded: {len(mm_df)}")
print(f"  Date range    : {mm_df['date'].min().date()} to {mm_df['date'].max().date()}")
print(f"  Avg daily vol : {mm_df['er_volume'].mean():.1f}")


# CELL 7 - Load and clean BR (Beaufort)

print("=" * 55)
print("LOADING BR (Beaufort)")
print("=" * 55)

br_df = process_facility(FILE_BR, "BR_Beaufort", MM_BR_COL_MAP, MM_BR_NUMERIC_COLS)

# BR same structure as MM -- derive er_adm_pct the same way
br_df["er_adm_pct"] = (br_df["er_admits"] / br_df["er_volume"]).round(4)

print(f"\n  BR rows loaded: {len(br_df)}")
print(f"  Date range    : {br_df['date'].min().date()} to {br_df['date'].max().date()}")
print(f"  Avg daily vol : {br_df['er_volume'].mean():.1f}")


# CELL 8 - Combine all three facilities

print("=" * 55)
print("COMBINING ALL THREE FACILITIES")
print("=" * 55)

combined = pd.concat([fm_df, mm_df, br_df], ignore_index=True)

# Ensure every expected output column exists (fills any missing cols with NaN)
for col in OUTPUT_COLS:
    if col not in combined.columns:
        combined[col] = np.nan

# Apply final column order and sort by facility then date
combined = combined[OUTPUT_COLS]
combined = combined.sort_values(["facility", "date"]).reset_index(drop=True)

# Convert date column to proper datetime
combined["date"] = pd.to_datetime(combined["date"])

print(f"  Total rows    : {len(combined):,}")
print(f"  Columns       : {len(combined.columns)}")
print(f"  Facilities    : {sorted(combined['facility'].unique().tolist())}")
print(f"  Date range    : {combined['date'].min().date()} to {combined['date'].max().date()}")
print(f"  Fiscal months : {combined['month_name'].nunique()} months covered")


# CELL 9 - Data quality report

print("=" * 55)
print("DATA QUALITY REPORT")
print("=" * 55)

key_cols = [
    "er_volume", "provider_productivity", "er_admits", "er_adm_pct",
    "lwbs_pct", "dc_los_min", "adm_los_min",
    "door_to_doc_min", "door_to_bed_min", "door_to_triage_10min_pct",
]

print(f"\n  {'Column':<35} {'Nulls':>6}  {'%':>6}  {'Min':>8}  {'Max':>8}  {'Mean':>8}")
print("  " + "-" * 75)
for col in key_cols:
    n   = combined[col].isna().sum()
    pct = round(n / len(combined) * 100, 1)
    mn  = round(combined[col].min(), 1)  if combined[col].notna().any() else "N/A"
    mx  = round(combined[col].max(), 1)  if combined[col].notna().any() else "N/A"
    avg = round(combined[col].mean(), 1) if combined[col].notna().any() else "N/A"
    print(f"  {col:<35} {n:>6}  {pct:>5.1f}%  {str(mn):>8}  {str(mx):>8}  {str(avg):>8}")

print("\n  Per-facility row summary:")
print(f"  {'Facility':<25} {'Rows':>5}  {'From':<12}  {'To':<12}  {'Avg Vol/Day':>12}")
print("  " + "-" * 70)
for fac in sorted(combined["facility"].unique()):
    sub = combined[combined["facility"] == fac]
    print(f"  {fac:<25} {len(sub):>5}  "
          f"{str(sub['date'].min().date()):<12}  "
          f"{str(sub['date'].max().date()):<12}  "
          f"{sub['er_volume'].mean():>12.1f}")


# CELL 10 - Build ed_monthly_summary

print("=" * 55)
print("BUILDING MONTHLY SUMMARY TABLE")
print("=" * 55)

grp = combined.groupby([
    "facility", "fiscal_year", "calendar_year",
    "month_num", "month_name", "fiscal_month_num"
])

monthly = grp.agg(
    days_with_data            = ("date",                    "count"),
    total_er_volume           = ("er_volume",               "sum"),
    avg_daily_volume          = ("er_volume",               "mean"),
    min_daily_volume          = ("er_volume",               "min"),
    max_daily_volume          = ("er_volume",               "max"),
    avg_provider_productivity = ("provider_productivity",   "mean"),
    min_provider_productivity = ("provider_productivity",   "min"),
    max_provider_productivity = ("provider_productivity",   "max"),
    total_er_admits           = ("er_admits",               "sum"),
    avg_er_adm_pct            = ("er_adm_pct",              "mean"),
    min_er_adm_pct            = ("er_adm_pct",              "min"),
    max_er_adm_pct            = ("er_adm_pct",              "max"),
    total_transfers           = ("transfers",               "sum"),
    avg_er_adm_transfers_pct  = ("er_adm_transfers_pct",   "mean"),
    total_lwbs                = ("lwbs",                    "sum"),
    avg_lwbs_pct              = ("lwbs_pct",                "mean"),
    total_ama                 = ("ama",                     "sum"),
    avg_ama_pct               = ("ama_pct",                 "mean"),
    total_lwot_ama            = ("total_lwot_ama",          "sum"),
    avg_pct_lwot_ama          = ("pct_total_lwot_ama",      "mean"),
    avg_dc_los_min            = ("dc_los_min",              "mean"),
    avg_adm_los_min           = ("adm_los_min",             "mean"),
    max_adm_los_min           = ("adm_los_min",             "max"),
    avg_floor_30min           = ("floor_30min_avg",         "mean"),
    avg_door_to_bed           = ("door_to_bed_min",         "mean"),
    avg_bed_to_dr             = ("bed_to_dr_exam_min",      "mean"),
    avg_door_to_doc           = ("door_to_doc_min",         "mean"),
    avg_triage_10min_pct      = ("door_to_triage_10min_pct", "mean"),
    total_esi_1               = ("esi_1",                   "sum"),
    total_esi_2               = ("esi_2",                   "sum"),
    total_esi_3               = ("esi_3",                   "sum"),
    total_esi_4               = ("esi_4",                   "sum"),
    total_esi_5               = ("esi_5",                   "sum"),
    total_ems                 = ("ems_volume",              "sum"),
    total_admit_holds         = ("admit_holds",             "sum"),
    total_holds_gt_4h         = ("holds_gt_4h",             "sum"),
    total_psych_holds         = ("psych_holds",             "sum"),
).reset_index()

# Round time-based and volume averages to 1 decimal place
for col in [
    "avg_daily_volume", "avg_dc_los_min", "avg_adm_los_min",
    "avg_door_to_bed", "avg_bed_to_dr", "avg_door_to_doc", "avg_floor_30min"
]:
    monthly[col] = monthly[col].round(1)

# Round rate / ratio columns to 4 decimal places
for col in [
    "avg_provider_productivity", "min_provider_productivity", "max_provider_productivity",
    "avg_er_adm_pct", "min_er_adm_pct", "max_er_adm_pct",
    "avg_er_adm_transfers_pct", "avg_lwbs_pct", "avg_ama_pct",
    "avg_pct_lwot_ama", "avg_triage_10min_pct",
]:
    monthly[col] = monthly[col].round(4)

# ESI acuity mix percentages
esi_total = (
    monthly["total_esi_1"] + monthly["total_esi_2"] + monthly["total_esi_3"] +
    monthly["total_esi_4"] + monthly["total_esi_5"]
)
monthly["pct_high_acuity_esi_1_2"] = ((monthly["total_esi_1"] + monthly["total_esi_2"]) / esi_total).round(4)
monthly["pct_esi_1"]               = (monthly["total_esi_1"] / esi_total).round(4)
monthly["pct_esi_2"]               = (monthly["total_esi_2"] / esi_total).round(4)
monthly["pct_esi_3"]               = (monthly["total_esi_3"] / esi_total).round(4)
monthly["pct_low_acuity_esi_4_5"]  = ((monthly["total_esi_4"] + monthly["total_esi_5"]) / esi_total).round(4)

# Goal attainment: count of days per month that met each operational goal
monthly["days_lwbs_goal_met"]     = grp["lwbs_pct"].apply(
    lambda s: int((s.dropna() < 0.02).sum())).values          # goal: LWBS rate < 2%
monthly["days_door_doc_goal_met"] = grp["door_to_doc_min"].apply(
    lambda s: int((s.dropna() <= 30).sum())).values            # goal: door-to-doc <= 30 min
monthly["days_triage_goal_met"]   = grp["door_to_triage_10min_pct"].apply(
    lambda s: int((s.dropna() <= 10).sum())).values            # goal: triage <= 10 min
monthly["days_zero_holds"]        = grp["admit_holds"].apply(
    lambda s: int((s.dropna() == 0).sum())).values             # goal: zero admit holds

# Goal attainment rates (proportion of days in the month meeting each goal)
monthly["pct_days_lwbs_goal"]     = (monthly["days_lwbs_goal_met"]     / monthly["days_with_data"]).round(4)
monthly["pct_days_door_doc_goal"] = (monthly["days_door_doc_goal_met"] / monthly["days_with_data"]).round(4)
monthly["pct_days_zero_holds"]    = (monthly["days_zero_holds"]        / monthly["days_with_data"]).round(4)

# Sort by facility then fiscal month number
monthly = monthly.sort_values(["facility", "fiscal_month_num"]).reset_index(drop=True)

print(f"  Monthly summary rows   : {len(monthly)}")
print(f"  Monthly summary columns: {len(monthly.columns)}")
print(f"\n  Preview (volume and admit rate by facility/month):")
preview_cols = ["facility", "month_name", "calendar_year", "days_with_data",
                "total_er_volume", "avg_daily_volume", "avg_er_adm_pct",
                "avg_lwbs_pct", "avg_door_to_doc", "pct_high_acuity_esi_1_2"]
print(monthly[preview_cols].to_string(index=False))


# CELL 11 - Write ed_daily_metrics to Lakehouse Delta table

print("=" * 55)
print("WRITING ed_daily_metrics TO LAKEHOUSE")
print("=" * 55)

# Convert pandas DataFrame to Spark DataFrame
# Spark handles NaN -> null conversion automatically
spark_daily = spark.createDataFrame(combined)

# Write as Delta table (overwrites if it already exists)
spark_daily.write \
    .format("delta") \
    .mode("overwrite") \
    .option("overwriteSchema", "true") \
    .saveAsTable(TABLE_DAILY)

print(f"  Table written : {TABLE_DAILY}")
print(f"  Rows          : {len(combined):,}")
print(f"  Columns       : {len(combined.columns)}")

# Verify by reading back the row count from the Delta table
count_daily = spark.sql(f"SELECT COUNT(*) AS row_count FROM {TABLE_DAILY}").collect()[0]["row_count"]
print(f"  Verified rows in Lakehouse: {count_daily:,}")


# CELL 12 - Write ed_monthly_summary to Lakehouse Delta table

print("=" * 55)
print("WRITING ed_monthly_summary TO LAKEHOUSE")
print("=" * 55)

spark_monthly = spark.createDataFrame(monthly)

spark_monthly.write \
    .format("delta") \
    .mode("overwrite") \
    .option("overwriteSchema", "true") \
    .saveAsTable(TABLE_MONTHLY)

print(f"  Table written : {TABLE_MONTHLY}")
print(f"  Rows          : {len(monthly):,}")
print(f"  Columns       : {len(monthly.columns)}")

count_monthly = spark.sql(f"SELECT COUNT(*) AS row_count FROM {TABLE_MONTHLY}").collect()[0]["row_count"]
print(f"  Verified rows in Lakehouse: {count_monthly:,}")


# CELL 13 - Validation queries

print("=" * 55)
print("VALIDATION -- SPOT CHECKS")
print("=" * 55)

# Check 1: Row counts per facility
print("\n  [1] Row counts per facility in ed_daily_metrics:")
spark.sql(f"""
    SELECT
        facility,
        COUNT(*) AS row_count,
        MIN(date) AS first_date,
        MAX(date) AS last_date,
        ROUND(AVG(er_volume), 1) AS avg_daily_vol
    FROM {TABLE_DAILY}
    GROUP BY facility
    ORDER BY facility
""").show(truncate=False)

# Check 2: Monthly volume totals
print("\n  [2] Monthly volume by facility in ed_monthly_summary:")
spark.sql(f"""
    SELECT
        facility,
        month_name,
        calendar_year,
        days_with_data,
        total_er_volume,
        avg_daily_volume,
        ROUND(avg_er_adm_pct * 100, 1) AS admit_pct,
        ROUND(avg_lwbs_pct * 100, 2)   AS lwbs_pct,
        ROUND(avg_door_to_doc, 1)      AS avg_door_to_doc_min
    FROM {TABLE_MONTHLY}
    ORDER BY facility, fiscal_month_num
""").show(35, truncate=False)

# Check 3: Confirm data quality fixes worked
print("\n  [3] ADM LOS nulls (expected ~10 -- days with zero admits):")
spark.sql(f"""
    SELECT facility, COUNT(*) AS null_adm_los_days
    FROM {TABLE_DAILY}
    WHERE adm_los_min IS NULL
    GROUP BY facility
""").show()

print("\n  [4] Confirm no data for impossible days (Feb day 29 etc):")
spark.sql(f"""
    SELECT facility, month_name, day, er_volume
    FROM {TABLE_DAILY}
    WHERE (month_num = 2  AND day >= 29)
       OR (month_num IN (4,6,9,11) AND day = 31)
    ORDER BY facility, month_num, day
""").show()


# CELL 14 - Final summary

print("=" * 55)
print("PIPELINE COMPLETE")
print("=" * 55)
print(f"""
  Tables written to Lakehouse:
    {TABLE_DAILY:<30} {count_daily:>5} rows x {len(combined.columns)} cols
    {TABLE_MONTHLY:<30} {count_monthly:>5} rows x {len(monthly.columns)} cols

  Facilities:
    FM_Florence        -- {len(combined[combined.facility=='FM_Florence']):>3} days  |  avg {combined[combined.facility=='FM_Florence']['er_volume'].mean():.1f} visits/day
    MM_Murrells_Inlet  -- {len(combined[combined.facility=='MM_Murrells_Inlet']):>3} days  |  avg {combined[combined.facility=='MM_Murrells_Inlet']['er_volume'].mean():.1f} visits/day
    BR_Beaufort        -- {len(combined[combined.facility=='BR_Beaufort']):>3} days  |  avg {combined[combined.facility=='BR_Beaufort']['er_volume'].mean():.1f} visits/day

  Coverage: July 2025 through April 2026 (FY26)
""")