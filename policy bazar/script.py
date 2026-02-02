import pandas as pd
import numpy as np

try:
    new_master_raw = pd.read_excel("PB_Master_MMV.xlsx", dtype=str)
    current_master_raw = pd.read_csv("curent mastser of policy bazar.csv", encoding='latin-1', dtype=str)
except FileNotFoundError as e:
    print(f"Error: {e}. Please ensure the master files are in the correct directory.")
    exit()

print("--- Step 1: Comparing Master Files ---")
new_ids_cleaned = new_master_raw['VehicleCode'].dropna().str.strip().str.lower()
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

nm = new_master_raw.copy()
nm['_id'] = nm['VehicleCode'].astype(str).str.strip()
nm['make'] = nm['MakeName'].fillna('').astype(str).str.strip()
nm['model'] = nm['ModelName'].fillna('').astype(str).str.strip()
nm['variant'] = nm['VariantName'].fillna('').astype(str).str.strip()
nm['fuel'] = nm['FuelTypeId'].fillna('').astype(str).str.strip()
nm['cc'] = pd.to_numeric(nm['CubicCapacity'], errors='coerce')
nm['seatingCapacity'] = pd.to_numeric(nm['SeatingCapacity'], errors='coerce')
nm['gvw'] = np.nan
nm['vehicleType'] = ''
nm['make_id'] = ''
nm['model_id'] = ''

combined_new_rows = nm

print("--- Step 2: Merging current and new master files ---")
merged_update = pd.merge(
    current_master_raw,
    combined_new_rows,
    on="_id",
    how="outer",
    suffixes=("_old", "_new")
)
print(f"Merged dataframe has {len(merged_update)} rows.")
print("-" * 30)


print("--- Step 3: Applying Update Logic ---")
update_cols = ['cc', 'gvw', 'seatingCapacity', 'fuel', 'make', 'make_id', 'model', 'model_id', 'variant', 'vehicleType']
for col in update_cols:
    if f'{col}_new' in merged_update.columns and f'{col}_old' in merged_update.columns:
        merged_update[col] = merged_update.apply(
            lambda row: row[f'{col}_new'] if pd.notna(row[f'{col}_new']) and row[f'{col}_new'] != '' else row[f'{col}_old'],
            axis=1
        )
    elif f'{col}_new' in merged_update.columns:
         merged_update[col] = merged_update[f'{col}_new']

print("Update logic applied.")
print("-" * 30)


print("--- Step 4: Final Cleanup and Deduplication ---")
final_cols = [
    '_id', 'make',  'model',  'variant', 'fuel', 'cc',
    'gvw', 'seatingCapacity', 'vehicleType','make_id','model_id',
]
for col in final_cols:
    if col not in merged_update.columns:
        merged_update[col] = np.nan if col in ['cc', 'gvw', 'seatingCapacity'] else ''

# Verify duplicate counts before dropping
print(f"Rows before deduplication: {len(merged_update)}")
print(f"Unique _ids before deduplication: {merged_update['_id'].nunique()}")

final_master = merged_update.drop_duplicates("_id", keep="first").reset_index(drop=True)
print(f"Rows after deduplication: {len(final_master)}")

# Select only the final columns
final_master = final_master[final_cols]

print("Final cleanup complete.")
print("-" * 30)


FINAL_MASTER_OUTPUT = 'policy bazar master updated.csv'
print(f"--- Step 6: Saving Final Updated Master File ---")
final_master.to_csv(FINAL_MASTER_OUTPUT, index=False)
print(f"✓ Saved: '{FINAL_MASTER_OUTPUT}' with {len(final_master)} records.")


print("" + "="*50)
print("Processing complete.")
print("="*50)