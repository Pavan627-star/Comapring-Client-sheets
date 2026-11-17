import pandas as pd
import numpy as np

# --- File paths ---
NEW_MASTER_FILE = "PB_Master_CV.xlsx"
CURRENT_MASTER_FILE = "6549e32b59ec090027ee04f3 - 6549e32b59ec090027ee04f3.csv.csv"
FINAL_MASTER_OUTPUT = "policy bazar master updated CV.csv"

try:
    new_master_raw = pd.read_excel(NEW_MASTER_FILE, dtype=str)
    current_master_raw = pd.read_csv(CURRENT_MASTER_FILE, encoding='latin-1', dtype=str)
except FileNotFoundError as e:
    print(f"Error: {e}. Please ensure the master files are in the correct directory.")
    exit()

# ---------------------------------------------------------------------------
# Column mapping (new CV Excel  ->  current master)
#   PBVehicleId        -> _id            (prefixed with "CV_")
#   manufacturername   -> make
#   modelname          -> model
#   variantname        -> variant
#   FuelTypeName       -> fuel
#   CubicCapacity      -> cc
#   GrossVehicleWeight -> gvw
#   SeatingCapacity    -> seatingCapacity
#   subclassname       -> vehicleType    (with className rules, see below)
#   vehiclemakeid      -> make_id
#   pbmodelid          -> model_id
#
# vehicleType / gvw rules based on className:
#   GCV  -> vehicleType = subclassname,      gvw = GrossVehicleWeight
#   MISC -> vehicleType = "M",               gvw = 2
#   PCV  -> vehicleType = "T",               gvw = 0
#   Bus  -> vehicleType = "T",               gvw = 0
#
# Override (applied AFTER the className rule):
#   3-wheelers (NumberOfwheels == 3) -> gvw = 1 AND vehicleType = "" (blank)
# ---------------------------------------------------------------------------

print("--- Step 1: Comparing Master Files ---")
# New CV ids get the "CV_" prefix so they line up with the existing CV records.
new_ids_cleaned = ("CV_" + new_master_raw['PBVehicleId'].dropna().str.strip()).str.lower()
current_ids_cleaned = current_master_raw['_id'].dropna().str.strip().str.lower()

new_id_set = set(new_ids_cleaned)
current_id_set = set(current_ids_cleaned)

added_ids = new_id_set - current_id_set
deleted_ids = current_id_set - new_id_set
common_ids = new_id_set.intersection(current_id_set)

print(f"New Records Found: {len(added_ids)}")
print(f"Deleted Records (not in new master): {len(deleted_ids)}")
print(f"Common Records in Both Files: {len(common_ids)}")
print("-" * 30)


print("--- Step 2: Mapping new master columns ---")
nm = new_master_raw.copy()
nm['_id'] = "CV_" + nm['PBVehicleId'].astype(str).str.strip()
nm['make'] = nm['manufacturername'].fillna('').astype(str).str.strip()
nm['model'] = nm['modelname'].fillna('').astype(str).str.strip()
nm['variant'] = nm['variantname'].fillna('').astype(str).str.strip()
nm['fuel'] = nm['FuelTypeName'].fillna('').astype(str).str.strip()
nm['cc'] = pd.to_numeric(nm['CubicCapacity'], errors='coerce')
nm['seatingCapacity'] = pd.to_numeric(nm['SeatingCapacity'], errors='coerce')
nm['make_id'] = nm['vehiclemakeid'].fillna('').astype(str).str.strip()
nm['model_id'] = nm['pbmodelid'].fillna('').astype(str).str.strip()

# className-driven vehicleType + gvw
cls = nm['className'].fillna('').astype(str).str.strip().str.upper()
subclass = nm['subclassname'].fillna('').astype(str).str.strip()
raw_gvw = pd.to_numeric(nm['GrossVehicleWeight'], errors='coerce')

nm['vehicleType'] = np.select(
    [cls == 'GCV', cls == 'MISC', cls == 'PCV', cls == 'BUS'],
    [subclass, 'M', 'T', 'T'],
    default=subclass,
)
nm['gvw'] = np.select(
    [cls == 'GCV', cls == 'MISC', cls == 'PCV', cls == 'BUS'],
    [raw_gvw, 2, 0, 0],
    default=raw_gvw,
)

# 3-wheeler override: NumberOfwheels == 3 -> gvw = 1 and vehicleType blank.
wheels = pd.to_numeric(nm['NumberOfwheels'], errors='coerce')
nm.loc[wheels == 3, 'gvw'] = 1
nm.loc[wheels == 3, 'vehicleType'] = ''

combined_new_rows = nm
print("Mapping complete.")
print("-" * 30)


print("--- Step 3: Merging current and new master files ---")
merged_update = pd.merge(
    current_master_raw,
    combined_new_rows,
    on="_id",
    how="outer",
    suffixes=("_old", "_new")
)
print(f"Merged dataframe has {len(merged_update)} rows.")
print("-" * 30)


print("--- Step 4: Applying Update Logic (new value wins when present) ---")
update_cols = ['cc', 'gvw', 'seatingCapacity', 'fuel', 'make', 'make_id', 'model', 'model_id', 'variant', 'vehicleType']
for col in update_cols:
    if f'{col}_new' in merged_update.columns and f'{col}_old' in merged_update.columns:
        merged_update[col] = merged_update.apply(
            lambda row: row[f'{col}_new'] if pd.notna(row[f'{col}_new']) and row[f'{col}_new'] != '' else row[f'{col}_old'],
            axis=1
        )
    elif f'{col}_new' in merged_update.columns:
        merged_update[col] = merged_update[f'{col}_new']

# Force 3-wheelers to blank vehicleType even if the update logic kept an old value
# (new blank value would otherwise let the old vehicleType win).
threewheel_ids = set("CV_" + new_master_raw.loc[
    pd.to_numeric(new_master_raw['NumberOfwheels'], errors='coerce') == 3, 'PBVehicleId'
].astype(str).str.strip())
merged_update.loc[merged_update['_id'].isin(threewheel_ids), 'vehicleType'] = ''
print("Update logic applied.")
print("-" * 30)


print("--- Step 5: Final Cleanup and Deduplication ---")
final_cols = [
    '_id', 'make', 'model', 'variant', 'fuel', 'cc',
    'gvw', 'seatingCapacity', 'vehicleType', 'make_id', 'model_id',
]
for col in final_cols:
    if col not in merged_update.columns:
        merged_update[col] = np.nan if col in ['cc', 'gvw', 'seatingCapacity'] else ''

print(f"Rows before deduplication: {len(merged_update)}")
print(f"Unique _ids before deduplication: {merged_update['_id'].nunique()}")

final_master = merged_update.drop_duplicates("_id", keep="first").reset_index(drop=True)
print(f"Rows after deduplication: {len(final_master)}")

# Drop stale CV_ records: any _id starting with "CV_" that is NOT in the new
# Excel is removed. Non-CV_ records (2W/car etc.) are always kept as-is.
id_lower = final_master['_id'].astype(str).str.strip().str.lower()
is_cv = id_lower.str.startswith('cv_')
in_new = id_lower.isin(new_id_set)
keep_mask = ~(is_cv & ~in_new)
removed_cv = int((~keep_mask).sum())
final_master = final_master[keep_mask].reset_index(drop=True)
print(f"Stale CV_ records removed (not in new Excel): {removed_cv}")
print(f"Rows after removing stale CV_ records: {len(final_master)}")

final_master = final_master[final_cols]

# Normalise numeric columns to clean integer strings (avoid "7200.0" style).
for col in ['cc', 'gvw', 'seatingCapacity']:
    final_master[col] = (
        pd.to_numeric(final_master[col], errors='coerce')
        .astype('Int64').astype(str).replace('<NA>', '')
    )
print("Final cleanup complete.")
print("-" * 30)


print("--- Step 6: Saving Final Updated Master File ---")
final_master.to_csv(FINAL_MASTER_OUTPUT, index=False, encoding='utf-8-sig')
print(f"Saved: '{FINAL_MASTER_OUTPUT}' with {len(final_master)} records.")
print("-" * 30)


print("--- Step 7: Building diff report (full master) ---")
REPORT_XLSX = "diff_report_pb_cv.xlsx"
report_cols = ['_id', 'make', 'model', 'variant', 'fuel', 'cc',
               'gvw', 'seatingCapacity', 'vehicleType', 'make_id', 'model_id']


def _int_str(s):
    return pd.to_numeric(s, errors='coerce').astype('Int64').astype(str).replace('<NA>', '')


def _cv_split(df):
    """Return (with_CV_count, without_CV_count) for a dataframe's _id column."""
    if df.empty:
        return 0, 0
    is_cv = df['_id'].astype(str).str.strip().str.lower().str.startswith('cv_')
    return int(is_cv.sum()), int((~is_cv).sum())


# OLD = full current master, NEW = full final result. Compare over ALL records.
old_df = current_master_raw.copy()
for c in report_cols:
    if c not in old_df.columns:
        old_df[c] = ''
old_df = old_df[report_cols].copy()
new_df = final_master[report_cols].copy()

for d in (old_df, new_df):
    for c in ['cc', 'gvw', 'seatingCapacity']:
        d[c] = _int_str(d[c])

old_id_lower = old_df['_id'].astype(str).str.strip().str.lower()
new_id_lower = new_df['_id'].astype(str).str.strip().str.lower()

new_rows = new_df[~new_id_lower.isin(set(old_id_lower))].copy()
deleted_rows = old_df[~old_id_lower.isin(set(new_id_lower))].copy()

# Common-id merge for per-field mismatch checks.
merged_cmp = pd.merge(
    old_df.add_suffix('_old'), new_df.add_suffix('_new'),
    left_on='_id_old', right_on='_id_new', how='inner'
)
merged_cmp['_id'] = merged_cmp['_id_old']


def make_mismatch_df(merged, col_old, col_new):
    mask = merged[col_old].fillna('') != merged[col_new].fillna('')
    df = merged.loc[mask, ['_id', 'make_old', 'model_old', 'variant_old', col_old, col_new]].copy()
    return df.rename(columns={'make_old': 'make', 'model_old': 'model', 'variant_old': 'variant'})


mismatch = {
    'cc': make_mismatch_df(merged_cmp, 'cc_old', 'cc_new'),
    'fuel': make_mismatch_df(merged_cmp, 'fuel_old', 'fuel_new'),
    'seatingCapacity': make_mismatch_df(merged_cmp, 'seatingCapacity_old', 'seatingCapacity_new'),
    'vehicleType': make_mismatch_df(merged_cmp, 'vehicleType_old', 'vehicleType_new'),
    'gvw': make_mismatch_df(merged_cmp, 'gvw_old', 'gvw_new'),
}

# ---- CV vs non-CV count summary ----
summary_rows = []
for label, df in [('current_master', old_df), ('final_master', new_df),
                  ('new_rows', new_rows), ('deleted_rows', deleted_rows),
                  ('mismatch_cc', mismatch['cc']), ('mismatch_fuel', mismatch['fuel']),
                  ('mismatch_seating', mismatch['seatingCapacity']),
                  ('mismatch_vehicleType', mismatch['vehicleType']),
                  ('mismatch_gvw', mismatch['gvw'])]:
    cv_n, noncv_n = _cv_split(df)
    summary_rows.append({'sheet': label, 'total': len(df),
                         'with_CV_': cv_n, 'without_CV_': noncv_n})
summary_df = pd.DataFrame(summary_rows)

print(summary_df.to_string(index=False))

with pd.ExcelWriter(REPORT_XLSX, engine='openpyxl') as writer:
    summary_df.to_excel(writer, sheet_name='summary_counts', index=False)
    new_rows.to_excel(writer, sheet_name='new_rows', index=False)
    deleted_rows.to_excel(writer, sheet_name='deleted_rows', index=False)
    mismatch['cc'].to_excel(writer, sheet_name='mismatch_cc', index=False)
    mismatch['fuel'].to_excel(writer, sheet_name='mismatch_fuel', index=False)
    mismatch['seatingCapacity'].to_excel(writer, sheet_name='mismatch_seating', index=False)
    mismatch['vehicleType'].to_excel(writer, sheet_name='mismatch_vehicleType', index=False)
    mismatch['gvw'].to_excel(writer, sheet_name='mismatch_gvw', index=False)
    merged_update.to_excel(writer, sheet_name='merged_raw', index=False)
    final_master.to_excel(writer, sheet_name='final_clean_data', index=False)
print(f"Saved diff report: '{REPORT_XLSX}'")
print("-" * 30)

print("" + "=" * 50)
print("Processing complete.")
print("=" * 50)
