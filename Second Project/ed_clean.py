import pandas as pd
import numpy as np
import os
from datetime import date

# CONFIGURATION
FILE_FM    = "FM ED Metrics FY 26.xlsx"
FILE_MM    = "MM ED Metrics FY 26.xlsx"
FILE_BR    = "BR ED Metrics FY 26.xlsx"
OUTPUT_DIR = "ed_cleaned_output"
os.makedirs(OUTPUT_DIR, exist_ok=True)

# CALENDAR CONSTANTS

# Fiscal year starts July -- position within FY26
FISCAL_MONTH_ORDER = {
    7:1, 8:2, 9:3, 10:4, 11:5, 12:6,
    1:7, 2:8, 3:9, 4:10, 5:11, 6:12
}

# Max calendar days per month (Feb 2026 is non-leap = 28)
DAYS_IN_MONTH = {
    1:31, 2:28, 3:31, 4:30, 5:31, 6:30,
    7:31, 8:31, 9:30, 10:31, 11:30, 12:31
}

# All valid sheet names across all three files mapped to (calendar_year, month_num)
# Covers FM naming (Aug 25), MM naming (Aug 25), and BR naming (AUG 25 / SEPT 25)
SHEET_MAP = {
    # Standard casing (FM and MM)
    "July 25":   (2025, 7),
    "Aug 25":    (2025, 8),
    "August 25": (2025, 8),   # FM duplicate sheet name
    "Sept 25":   (2025, 9),
    "Oct 25":    (2025, 10),
    "Nov 25":    (2025, 11),
    "Dec 25":    (2025, 12),
    "Jan 26":    (2026, 1),
    "Feb 26":    (2026, 2),
    "March 26":  (2026, 3),
    "April 26":  (2026, 4),
    # BR uppercase variants
    "AUG 25":    (2025, 8),
    "SEPT 25":   (2025, 9),
}

# COLUMN MAPS

# FM: 29 columns -- NO transfers column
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

# MM and BR: 30 columns -- HAS transfers at position 4 and 5
MM_BR_COL_MAP = {
    0:  "day",
    1:  "er_volume",
    2:  "provider_productivity",
    3:  "er_admits",
    4:  "transfers",               # MM and BR only
    5:  "er_adm_transfers_pct",    # MM and BR only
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

# Numeric columns by facility type (everything except day and notes)
FM_NUMERIC_COLS  = [v for k, v in FM_COL_MAP.items()     if k not in (0, 28)]
MM_BR_NUMERIC_COLS = [v for k, v in MM_BR_COL_MAP.items() if k not in (0, 29)]

# Percentage columns stored as decimals (0.0 to 1.0) in source data
PCT_COLS = [
    "er_adm_pct", "lwbs_pct", "ama_pct", "pct_total_lwot_ama",
    "floor_30min_pct", "er_adm_transfers_pct", "door_to_triage_10min_pct",
]

# Final column order for the output table -- shared across all facilities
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

# HELPER FUNCTIONS

def clean_numeric(val):
    """
    Convert any value to float.
    Handles:
      - NaN / None
      - Dash '-'  (no admits that day -- ADM LOS becomes NULL)
      - Percent symbol '%' (data entry error in FM LWBS column)
      - Double-dot typo '6..96' (BR March 26 bed-to-dr column)
      - Whitespace, empty strings, 'N/A', '#DIV/0!'
    Returns np.nan for anything that cannot be parsed as a number.
    """
    if val is None:
        return np.nan
    if isinstance(val, float) and np.isnan(val):
        return np.nan
    s = str(val).strip()
    if s in ('', '-', '%', 'N/A', '#DIV/0!', 'nan', 'NaN'):
        return np.nan
    # Remove stray % (FM LWBS data entry error)
    s = s.replace('%', '').strip()
    # Fix double-dot typo (BR March 26: '6..96' -> '6.96')
    if s.count('.') > 1:
        first = s.index('.')
        s = s[:first+1] + s[first+1:].replace('.', '')
    if s == '':
        return np.nan
    try:
        return round(float(s), 4)
    except ValueError:
        return np.nan


def get_max_valid_day(cal_year, month_num):
    """Return the last valid calendar day for a given year and month."""
    if month_num == 2:
        is_leap = (cal_year % 4 == 0 and cal_year % 100 != 0) or (cal_year % 400 == 0)
        return 29 if is_leap else 28
    return DAYS_IN_MONTH[month_num]


def month_name_from_num(m):
    return {
        1:"January", 2:"February", 3:"March", 4:"April",
        5:"May", 6:"June", 7:"July", 8:"August",
        9:"September", 10:"October", 11:"November", 12:"December"
    }[m]


def get_day_of_week(year, month, day):
    try:
        return date(year, month, int(day)).strftime("%A")
    except (ValueError, TypeError):
        return None

# CORE SHEET LOADER

def load_sheet(path, sheet_name, facility, col_map, numeric_cols):
    cal_year, month_num = SHEET_MAP[sheet_name]
    max_day = get_max_valid_day(cal_year, month_num)

    # Step 1 -- Read raw as strings
    raw = pd.read_excel(path, sheet_name=sheet_name, header=None, dtype=str)

    # Step 2 -- Slice data rows, apply column names
    data = raw.iloc[4:, :len(col_map)].copy()
    data.columns = list(col_map.values())

    # Step 3 -- Parse day column and keep only integer day rows
    data["day"] = pd.to_numeric(data["day"], errors="coerce")
    data = data[data["day"].notna()].copy()
    data["day"] = data["day"].astype(int)

    # Step 4 -- Drop days beyond this month's calendar maximum
    data = data[data["day"] <= max_day].copy()

    # Step 5 -- Drop rows with missing or zero er_volume
    data["er_volume"] = pd.to_numeric(data["er_volume"], errors="coerce")
    data = data[data["er_volume"].notna() & (data["er_volume"] > 0)].copy()

    # Step 6 -- Clean all numeric columns
    for col in numeric_cols:
        if col in data.columns and col != "er_volume":
            data[col] = data[col].apply(clean_numeric)

    # Step 7 -- Round percentage columns
    for col in PCT_COLS:
        if col in data.columns:
            data[col] = data[col].apply(
                lambda x: round(x, 4) if pd.notna(x) else np.nan)

    # Step 8 -- Clean notes
    if "notes" in data.columns:
        data["notes"] = data["notes"].apply(
            lambda x: str(x).strip()
            if pd.notna(x) and str(x).strip() not in ("nan", "") else None)

    # Step 9 -- Add metadata
    data["facility"]         = facility
    data["fiscal_year"]      = 2026
    data["calendar_year"]    = cal_year
    data["month_num"]        = month_num
    data["month_name"]       = month_name_from_num(month_num)
    data["fiscal_month_num"] = FISCAL_MONTH_ORDER[month_num]
    data["date"] = data["day"].apply(
        lambda d: pd.Timestamp(year=cal_year, month=month_num, day=int(d))
        if pd.notna(d) else pd.NaT)
    data["day_of_week"] = data["day"].apply(
        lambda d: get_day_of_week(cal_year, month_num, d) if pd.notna(d) else None)

    return data

# FACILITY PROCESSOR

def process_facility(path, facility, col_map, numeric_cols):
    """
    Load and combine all monthly sheets for one facility.
    Handles:
      - Sheets not in SHEET_MAP (skipped with warning)
      - Duplicate month entries (e.g. Aug 25 and August 25) -- first wins
    """
    xl = pd.ExcelFile(path)
    all_sheets = []
    processed  = set()   # tracks (cal_year, month_num) keys already loaded

    for sheet in xl.sheet_names:
        if sheet not in SHEET_MAP:
            print(f"  [SKIP] {facility} | sheet '{sheet}' not recognised -- skipping")
            continue

        key = SHEET_MAP[sheet]   # (cal_year, month_num)
        if key in processed:
            print(f"  [SKIP] {facility} | '{sheet}' is a duplicate of {key[0]}-{key[1]:02d} -- skipping")
            continue
        processed.add(key)

        print(f"  Loading {facility} | {sheet} -> {key[0]}-{key[1]:02d} ...", end=" ")
        df = load_sheet(path, sheet, facility, col_map, numeric_cols)
        df["data_source_file"] = os.path.basename(path)
        all_sheets.append(df)
        print(f"{len(df)} rows")

    combined = pd.concat(all_sheets, ignore_index=True)
    combined  = combined.sort_values("date").reset_index(drop=True)
    return combined


# MAIN -- LOAD AND CLEAN ALL THREE FACILITIES

print("\n" + "="*60)
print("STEP 1 -- FM (Florence)")
print("="*60)
fm_df = process_facility(FILE_FM, "FM_Florence", FM_COL_MAP, FM_NUMERIC_COLS)
# FM has no transfers columns -- add as NaN for schema consistency
fm_df["transfers"]            = np.nan
fm_df["er_adm_transfers_pct"] = np.nan
# FM has its own er_adm_pct column -- already loaded from source
print(f"  FM total: {len(fm_df)} rows")

print("\n" + "="*60)
print("STEP 2 -- MM (Murrells Inlet)")
print("="*60)
mm_df = process_facility(FILE_MM, "MM_Murrells_Inlet", MM_BR_COL_MAP, MM_BR_NUMERIC_COLS)
# MM has no standalone ER ADM % column (only combined ADM+Transfers %)
# Derive pure admit rate for apples-to-apples comparison with FM
mm_df["er_adm_pct"] = (mm_df["er_admits"] / mm_df["er_volume"]).round(4)
print(f"  MM total: {len(mm_df)} rows")

print("\n" + "="*60)
print("STEP 3 -- BR (Beaufort)")
print("="*60)
br_df = process_facility(FILE_BR, "BR_Beaufort", MM_BR_COL_MAP, MM_BR_NUMERIC_COLS)
# BR same structure as MM -- derive er_adm_pct the same way
br_df["er_adm_pct"] = (br_df["er_admits"] / br_df["er_volume"]).round(4)
print(f"  BR total: {len(br_df)} rows")

# COMBINE INTO MASTER DAILY METRICS TABLE

print("\n" + "="*60)
print("STEP 4 -- Combining all three facilities")
print("="*60)

combined = pd.concat([fm_df, mm_df, br_df], ignore_index=True)

# Ensure all expected output columns exist (fills any missing cols with NaN)
for col in OUTPUT_COLS:
    if col not in combined.columns:
        combined[col] = np.nan

# Apply final column order and sort
combined = combined[OUTPUT_COLS]
combined = combined.sort_values(["facility", "date"]).reset_index(drop=True)

print(f"  Combined total rows : {len(combined):,}")
print(f"  Facilities          : {sorted(combined['facility'].unique().tolist())}")
print(f"  Date range          : {combined['date'].min().date()} to {combined['date'].max().date()}")
print(f"  Months covered      : {combined['month_name'].nunique()} unique months")
print(f"  Columns             : {len(combined.columns)}")

# DATA QUALITY REPORT

print("\n" + "="*60)
print("STEP 5 -- Data quality report")
print("="*60)

key_cols = [
    "er_volume", "provider_productivity", "er_admits", "er_adm_pct",
    "lwbs_pct", "dc_los_min", "adm_los_min", "door_to_doc_min",
    "door_to_bed_min", "door_to_triage_10min_pct",
]

print(f"\n  {'Column':<35} {'Nulls':>6}  {'Null %':>7}  {'Min':>10}  {'Max':>10}  {'Mean':>10}")
print("  " + "-"*80)
for col in key_cols:
    n   = combined[col].isna().sum()
    pct = round(n / len(combined) * 100, 1)
    mn  = round(combined[col].min(), 2) if combined[col].notna().any() else "N/A"
    mx  = round(combined[col].max(), 2) if combined[col].notna().any() else "N/A"
    avg = round(combined[col].mean(), 2) if combined[col].notna().any() else "N/A"
    print(f"  {col:<35} {n:>6}  {pct:>6.1f}%  {str(mn):>10}  {str(mx):>10}  {str(avg):>10}")

# Per-facility row count validation
print("\n  Row counts per facility:")
for fac in sorted(combined["facility"].unique()):
    sub = combined[combined["facility"]==fac]
    print(f"    {fac:<25} {len(sub):>4} rows | "
          f"{sub['date'].min().date()} to {sub['date'].max().date()} | "
          f"avg daily vol: {sub['er_volume'].mean():.1f}")

# SAVE ed_daily_metrics

daily_path = os.path.join(OUTPUT_DIR, "ed_daily_metrics.csv")
combined.to_csv(daily_path, index=False)
print(f"\n  SAVED: ed_daily_metrics.csv")
print(f"    Path   : {os.path.abspath(daily_path)}")
print(f"    Rows   : {len(combined):,}")
print(f"    Columns: {len(combined.columns)}")

# BUILD ed_monthly_summary

print("\n" + "="*60)
print("STEP 6 -- Building monthly summary table")
print("="*60)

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
    avg_triage_10min_pct      = ("door_to_triage_10min_pct","mean"),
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

# Round numeric columns
for col in ["avg_daily_volume", "avg_dc_los_min", "avg_adm_los_min",
            "avg_door_to_bed", "avg_bed_to_dr", "avg_door_to_doc", "avg_floor_30min"]:
    monthly[col] = monthly[col].round(1)

for col in ["avg_provider_productivity", "avg_er_adm_pct", "avg_lwbs_pct",
            "avg_ama_pct", "avg_pct_lwot_ama", "avg_er_adm_transfers_pct",
            "avg_triage_10min_pct", "min_provider_productivity", "max_provider_productivity"]:
    monthly[col] = monthly[col].round(4)

for col in ["min_er_adm_pct", "max_er_adm_pct"]:
    monthly[col] = monthly[col].round(4)

# ESI acuity mix percentages
esi_total = (monthly["total_esi_1"] + monthly["total_esi_2"] +
             monthly["total_esi_3"] + monthly["total_esi_4"] + monthly["total_esi_5"])

monthly["pct_high_acuity_esi_1_2"] = ((monthly["total_esi_1"] + monthly["total_esi_2"]) / esi_total).round(4)
monthly["pct_esi_1"]               = (monthly["total_esi_1"] / esi_total).round(4)
monthly["pct_esi_2"]               = (monthly["total_esi_2"] / esi_total).round(4)
monthly["pct_esi_3"]               = (monthly["total_esi_3"] / esi_total).round(4)
monthly["pct_low_acuity_esi_4_5"]  = ((monthly["total_esi_4"] + monthly["total_esi_5"]) / esi_total).round(4)

# Goal attainment counts -- days per month meeting each goal
monthly["days_lwbs_goal_met"]     = grp["lwbs_pct"].apply(
    lambda s: int((s.dropna() < 0.02).sum())).values
monthly["days_door_doc_goal_met"] = grp["door_to_doc_min"].apply(
    lambda s: int((s.dropna() <= 30).sum())).values
monthly["days_triage_goal_met"]   = grp["door_to_triage_10min_pct"].apply(
    lambda s: int((s.dropna() <= 10).sum())).values
monthly["days_zero_holds"]        = grp["admit_holds"].apply(
    lambda s: int((s.dropna() == 0).sum())).values

# Goal attainment rates (% of days in month meeting each goal)
monthly["pct_days_lwbs_goal"]     = (monthly["days_lwbs_goal_met"]     / monthly["days_with_data"]).round(4)
monthly["pct_days_door_doc_goal"] = (monthly["days_door_doc_goal_met"] / monthly["days_with_data"]).round(4)
monthly["pct_days_zero_holds"]    = (monthly["days_zero_holds"]        / monthly["days_with_data"]).round(4)

# Sort by facility then fiscal month
monthly = monthly.sort_values(["facility", "fiscal_month_num"]).reset_index(drop=True)

# SAVE ed_monthly_summary

monthly_path = os.path.join(OUTPUT_DIR, "ed_monthly_summary.csv")
monthly.to_csv(monthly_path, index=False)
print(f"  SAVED: ed_monthly_summary.csv")
print(f"    Path   : {os.path.abspath(monthly_path)}")
print(f"    Rows   : {len(monthly):,}")
print(f"    Columns: {len(monthly.columns)}")

# SANITY CHECK PRINTOUT

print("\n" + "="*60)
print("SANITY CHECK -- Monthly summary by facility")
print("="*60)
check_cols = [
    "facility", "month_name", "calendar_year", "days_with_data",
    "total_er_volume", "avg_daily_volume", "avg_er_adm_pct",
    "avg_lwbs_pct", "avg_door_to_doc", "pct_high_acuity_esi_1_2"
]
print(monthly[check_cols].to_string(index=False))

# DONE

print("\n" + "="*60)
print("COMPLETE")
print("="*60)
print(f"  ed_daily_metrics.csv   -> {len(combined):,} rows x {len(combined.columns)} cols")
print(f"  ed_monthly_summary.csv -> {len(monthly):,} rows x {len(monthly.columns)} cols")
print(f"  Facilities             -> FM_Florence, MM_Murrells_Inlet, BR_Beaufort")
print(f"  Output folder          -> {os.path.abspath(OUTPUT_DIR)}/")