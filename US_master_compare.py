import pandas as pd

# ── File paths ──────────────────────────────────────────────────────────────
CURRENT_MASTER_PATH = "current master.csv"
NEW_MASTER_PATH     = "new_master.xlsb"
OUTPUT_PATH         = "updated_master.csv"
NEW_ROWS_PATH       = "new_rows.csv"
DELETED_ROWS_PATH   = "deleted_rows.csv"

# ── Column mapping: current_master_col -> new_master_col ────────────────────
COL_MAP = {
    "ClassCode"      : "VEHICLECLASSCODE",
    "_id"            : "VEHICLEMODELCODE",
    "make_id"        : "MANUFACTURER CODE",
    "make"           : "MANUFACTURER",
    "model"          : "VEHICLEMODEL",
    "variant"        : "VEHICLEVARIANT",
    "fuel"           : "FUEL_TYPE",
    "cc"             : "CUBICCAPACITY",
    "gvw"            : "GROSSVEHICLEWEIGHT",
    "seatingCapacity": "SEATINGCAPACITY",
    "vehicleType"    : "VEHICLECLASSCODE NAME",
    "NumberOfWheels" : "NUMBEROFWHEELS",
    "bodyType"       : "BODYTYPE",
}

MATCH_COL       = "_id"          # current_master column used for matching
MATCH_COL_NEW   = "VEHICLEMODELCODE"  # corresponding column in new_master

# ── Load files ───────────────────────────────────────────────────────────────
print("Loading files...")
current = pd.read_csv(CURRENT_MASTER_PATH, dtype=str)
new_raw = pd.read_excel(NEW_MASTER_PATH, engine="pyxlsb", dtype=str)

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

# Reorder to match current_master column order (add bodyType at end if absent)
current_cols = list(current.columns)
if "bodyType" not in current_cols:
    current_cols = current_cols + ["bodyType"]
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

updated_master = pd.concat([retained, new_rows], ignore_index=True)
updated_master = updated_master.reindex(columns=current_cols)

# ── Save outputs ─────────────────────────────────────────────────────────────
updated_master.to_csv(OUTPUT_PATH,      index=False)
new_rows.to_csv(NEW_ROWS_PATH,          index=False)
deleted_rows.to_csv(DELETED_ROWS_PATH,  index=False)

# ── Summary ──────────────────────────────────────────────────────────────────
print("\n" + "="*55)
print("COMPARISON SUMMARY")
print("="*55)
print(f"Total records in current_master  : {len(current):,}")
print(f"Total records in new_master      : {len(new_raw):,}")
print(f"New rows added                   : {len(new_rows):,}")
print(f"Deleted rows (not in new_master) : {len(deleted_rows):,}")
print(f"Total records in updated_master  : {len(updated_master):,}")
print("="*55)
print(f"\nOutputs saved:")
print(f"  {OUTPUT_PATH}     — updated master")
print(f"  {NEW_ROWS_PATH}          — new rows only")
print(f"  {DELETED_ROWS_PATH}      — deleted rows only")
