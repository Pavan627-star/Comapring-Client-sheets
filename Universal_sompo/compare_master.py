import os
import hashlib
import numpy as np
import pandas as pd


def read_excel_cached(path):
    """Read an Excel file, caching the parsed result as a pickle.

    Parsing a large .xlsx with openpyxl is slow. We cache by file path +
    modification time, so re-runs on the same file load near-instantly.
    Delete the .cache_*.pkl files in the output folder to force a re-parse.
    """
    mtime = os.path.getmtime(path)
    key = hashlib.md5(f"{path}|{mtime}".encode()).hexdigest()
    cache_file = os.path.join(OUTPUT_DIR, f".cache_{key}.pkl")
    if os.path.exists(cache_file):
        print(f"  (using cached read: {os.path.basename(cache_file)})")
        return pd.read_pickle(cache_file)
    df = pd.read_excel(path, engine="openpyxl", dtype=str)
    try:
        df.to_pickle(cache_file)
    except Exception as e:
        print(f"  (could not write cache: {e})")
    return df

# ── File paths ──────────────────────────────────────────────────────────────
CURRENT_MASTER_PATH = r"C:\Users\Mansi\Downloads\6551b736f8114200289911ce.csv"
NEW_MASTER_PATH     = r"C:\Users\Mansi\Downloads\USGI MAKE MODEL MASTER - AS 0N 05.06.26\USGI MAKE MODEL MASTER - AS 0N 05.06.26.xlsx"

# ── Output folder ─────────────────────────────────────────────────────────────
OUTPUT_DIR          = "output"
os.makedirs(OUTPUT_DIR, exist_ok=True)

OUTPUT_PATH         = os.path.join(OUTPUT_DIR, "updated_master_24_June.csv")
NEW_ROWS_PATH       = os.path.join(OUTPUT_DIR, "new_rows_24_June.csv")
DELETED_ROWS_PATH   = os.path.join(OUTPUT_DIR, "deleted_rows_24_June.csv")
DIFF_REPORT_PATH    = os.path.join(OUTPUT_DIR, "difference_report_24_June.xlsx")

# ── Column mapping: current_master_col -> new_master_col ────────────────────
COL_MAP = {
    "CLASS_CODE"      : "VEHICLECLASSCODE",
    "_id"            : "VEHICLEMODELCODE",
    "make_id"        : "MANUFACTURER CODE",
    "make"           : "MANUFACTURER",
    "model"          : "VEHICLEMODEL",
    "variant"        : "VEHICLEVARIANT",
    "fuel"           : "FUEL_TYPE",
    "cc"             : "CUBICCAPACITY",
    "gvw"            : "GROSSVEHICLEWEIGHT",
    "seatingCapacity": "SEATINGCAPACITY",
    "classCodeName"  : "VEHICLECLASSCODE NAME",
    "NO_OF_WHEELS" : "NUMBEROFWHEELS",
    # "vehicleType"    : "VEHICLECLASSCODE NAME",
    # "bodyType"       : "BODYTYPE",
}

MATCH_COL       = "_id"          # current_master column used for matching
MATCH_COL_NEW   = "VEHICLEMODELCODE"  # corresponding column in new_master

# ── Load files ───────────────────────────────────────────────────────────────
print("Loading files...")
current = pd.read_csv(CURRENT_MASTER_PATH, dtype=str)
new_raw = read_excel_cached(NEW_MASTER_PATH)

# Rename current_master columns to the names used in COL_MAP / business rules
current = current.rename(columns={"ClassCode": "CLASS_CODE", "NumberOfWheels": "NO_OF_WHEELS"})

print(f"\nTotal records in current_master : {len(current):,}")
print(f"Total records in new_master     : {len(new_raw):,}")

# ── Select & rename new_master columns to match current_master names ─────────
reverse_map = {v: k for k, v in COL_MAP.items()}   # new_col -> current_col
new_cols_needed = list(COL_MAP.values())
new_selected = new_raw[new_cols_needed].rename(columns=reverse_map)

# new_selected now has current_master-style column names
# Add model_id (not in new_master; mirror _id as seen in current_master)
new_selected = new_selected.copy()
new_selected["model_id"] = new_selected["_id"]

# Reorder to match current_master column order, appending new-only columns
# (e.g. classCodeName, bodyType) that don't exist in current_master.
current_cols = list(current.columns)
for extra in ["classCodeName", "bodyType"]:
    if extra not in current_cols:
        current_cols.append(extra)
new_selected = new_selected.reindex(columns=current_cols)

# ── Strip whitespace from match column ──────────────────────────────────────
current[MATCH_COL]  = current[MATCH_COL].astype(str).str.strip()
new_selected[MATCH_COL] = new_selected[MATCH_COL].astype(str).str.strip()

current_ids = set(current[MATCH_COL].dropna())
new_ids     = set(new_selected[MATCH_COL].dropna())

# ── New rows (in new_master but NOT in current_master) ───────────────────────
new_rows = new_selected[~new_selected[MATCH_COL].isin(current_ids)].copy()

# ── Deleted rows (in current_master but NOT in new_master) ──────────────────
deleted_rows = current[~current[MATCH_COL].isin(new_ids)].copy()

# ── Updated master = current rows still present + new rows ──────────────────
# For existing rows, use current_master data (preserves any manual edits)
retained = current[current[MATCH_COL].isin(new_ids)].copy()
# Ensure bodyType column exists in retained
if "bodyType" not in retained.columns:
    retained["bodyType"] = pd.NA

# classCodeName doesn't exist in current_master — pull it from new_master by _id
ccname_map = new_selected.set_index(MATCH_COL)["classCodeName"]
ccname_map = ccname_map[~ccname_map.index.duplicated(keep="first")]
retained["classCodeName"] = retained[MATCH_COL].map(ccname_map)

updated_master = pd.concat([retained, new_rows], ignore_index=True)
updated_master = updated_master.reindex(columns=current_cols)

# ── Business rules: derive vehicleType & gvw from ClassCode/NumberOfWheels ───
# Normalize the driver columns (strip whitespace and trailing ".0")
_cc     = updated_master["CLASS_CODE"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
_wheels = pd.to_numeric(
    updated_master["NO_OF_WHEELS"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True),
    errors="coerce",
)

if "vehicleType" not in updated_master.columns:
    updated_master["vehicleType"] = ""

# CLASSCODE 35 -> gvw=2, vehicleType=M
m = _cc == "35"
updated_master.loc[m, ["gvw", "vehicleType"]] = ["2", "M"]

# CLASSCODE 37 -> gvw=0, vehicleType=blank
m = _cc == "37"
updated_master.loc[m, ["gvw", "vehicleType"]] = ["0", ""]

# CLASSCODE 45 -> gvw=0, vehicleType=blank
m = _cc == "45"
updated_master.loc[m, ["gvw", "vehicleType"]] = ["0", ""]

# CLASSCODE 41 & NO_OF_WHEELS == 2 -> gvw=0, vehicleType=TWT
m = (_cc == "41") & (_wheels == 2)
updated_master.loc[m, ["gvw", "vehicleType"]] = ["0", "TWT"]

# CLASSCODE 41 & NO_OF_WHEELS == 3 -> gvw=1, vehicleType=blank
m = (_cc == "41") & (_wheels == 3)
updated_master.loc[m, ["gvw", "vehicleType"]] = ["1", ""]

# CLASSCODE 41 & NO_OF_WHEELS >= 4 -> gvw=1, vehicleType=T
m = (_cc == "41") & (_wheels >= 4)
updated_master.loc[m, ["gvw", "vehicleType"]] = ["0", "T"]

# fuel: uppercase all values, blank out missing, and map ELECTRICAL -> ELECTRIC
_fuel = updated_master["fuel"].astype(str).str.strip().str.upper()
_fuel = _fuel.replace({"NAN": "", "NONE": "", "<NA>": ""})
_fuel = _fuel.replace({"ELECTRICAL": "ELECTRIC"})
updated_master["fuel"] = _fuel

# ── Save outputs ─────────────────────────────────────────────────────────────
updated_master.to_csv(OUTPUT_PATH,      index=False)
new_rows.to_csv(NEW_ROWS_PATH,          index=False)
deleted_rows.to_csv(DELETED_ROWS_PATH,  index=False)

# ── Difference report (old vs new, column by column) ─────────────────────────
# Compare records present in BOTH masters and show where values changed.
compare_cols = [c for c in COL_MAP.keys() if c != MATCH_COL]

def norm_series(s):
    """Vectorized normalize: strip whitespace, drop trailing ``.0`` on numeric
    codes (``"136.0"`` -> ``"136"``), and blank out missing values."""
    s = s.astype(str).str.strip()
    s = s.str.replace(r"^(-?\d+)\.0$", r"\1", regex=True)
    return s.replace({"nan": "", "None": "", "NaN": "", "<NA>": ""})

# Index both masters by match column and drop duplicate ids for a clean 1:1 join
cur_idx = current.set_index(MATCH_COL)
new_idx = new_selected.set_index(MATCH_COL)
cur_idx = cur_idx[~cur_idx.index.duplicated(keep="first")]
new_idx = new_idx[~new_idx.index.duplicated(keep="first")]

common_ids = cur_idx.index.intersection(new_idx.index)
cur_c = cur_idx.reindex(common_ids)
new_c = new_idx.reindex(common_ids)

# Build old/new columns vectorized and accumulate a per-row "changed" mask
data = {MATCH_COL: common_ids.to_numpy()}
changed = np.zeros(len(common_ids), dtype=bool)
for col in compare_cols:
    old_s = norm_series(cur_c[col]) if col in cur_c.columns else pd.Series([""] * len(common_ids))
    new_s = norm_series(new_c[col]) if col in new_c.columns else pd.Series([""] * len(common_ids))
    data[f"{col}_old"] = old_s.to_numpy()
    data[f"{col}_new"] = new_s.to_numpy()
    changed |= data[f"{col}_old"] != data[f"{col}_new"]

diff_df = pd.DataFrame(data)[changed].reset_index(drop=True)

# Summary sheet
summary_df = pd.DataFrame({
    "Metric": [
        "Total records in current_master",
        "Total records in new_master",
        "New rows added",
        "Deleted rows (not in new_master)",
        "Retained rows (in both)",
        "Changed rows (values differ)",
        "Total records in updated_master",
    ],
    "Value": [
        len(current),
        len(new_raw),
        len(new_rows),
        len(deleted_rows),
        len(retained),
        len(diff_df),
        len(updated_master),
    ],
})

with pd.ExcelWriter(DIFF_REPORT_PATH, engine="openpyxl") as writer:
    summary_df.to_excel(writer, sheet_name="Summary", index=False)
    (diff_df if not diff_df.empty else pd.DataFrame(columns=[MATCH_COL])) \
        .to_excel(writer, sheet_name="Changed Rows", index=False)

# ── Summary ──────────────────────────────────────────────────────────────────
print("\n" + "="*55)
print("COMPARISON SUMMARY")
print("="*55)
print(f"Total records in current_master  : {len(current):,}")
print(f"Total records in new_master      : {len(new_raw):,}")
print(f"New rows added                   : {len(new_rows):,}")
print(f"Deleted rows (not in new_master) : {len(deleted_rows):,}")
print(f"Retained rows (in both)          : {len(retained):,}")
print(f"Changed rows (values differ)     : {len(diff_df):,}")
print(f"Total records in updated_master  : {len(updated_master):,}")
print("="*55)
print(f"\nOutputs saved to '{OUTPUT_DIR}/':")
print(f"  {OUTPUT_PATH}     — updated master")
print(f"  {NEW_ROWS_PATH}          — new rows only")
print(f"  {DELETED_ROWS_PATH}      — deleted rows only")
print(f"  {DIFF_REPORT_PATH} — difference report (old vs new)")
