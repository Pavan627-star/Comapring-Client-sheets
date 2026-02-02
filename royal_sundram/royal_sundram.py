import pandas as pd
import numpy as np

try:
    new_master_raw = pd.read_csv("new_master_royal_sundram.csv", encoding='latin-1', dtype=str)
    current_master_raw = pd.read_csv("royal_sundram_current_master.csv", encoding='latin-1', dtype=str)
except FileNotFoundError as e:
    print(f"Error: {e}. Please ensure CSV files are in the correct directory.")
    exit()

print("--- Step 1: Finding New Record IDs (Case-Insensitive) ---")
new_ids_cleaned = new_master_raw['MODEL_CODE'].dropna().str.strip().str.lower()
current_ids_cleaned = current_master_raw['_id'].dropna().str.strip().str.lower()

new_id_set = set(new_ids_cleaned)
current_id_set = set(current_ids_cleaned)
added_ids = new_id_set - current_id_set
print(f"Found {len(added_ids)} new unique IDs.")
print("-" * 30)


print("--- Step 2: Filtering New Records from Raw Data ---")
new_records_mask = new_master_raw['MODEL_CODE'].str.strip().str.lower().isin(added_ids)
new_records_raw = new_master_raw[new_records_mask].copy()
print(f"Filtered {len(new_records_raw)} raw records to be processed.")
print("-" * 30)

print("--- Step 3: Transforming New Records to Final Format ---")
nm = new_records_raw

# Applying the exact mapping logic requested by the user
nm['_id'] = nm['MODEL_CODE'].astype(str).str.strip()
nm['make'] = nm['MAKE'].fillna('').astype(str).str.strip()
nm['make_id'] = nm['MAKE_ID'].fillna('').astype(str).str.strip() if 'MAKE_ID' in nm.columns else ''
nm['model'] = nm['MODEL_NAME'].fillna('').astype(str).str.strip()
nm['variant'] = nm['VARIANT_NAME'].fillna('').astype(str).str.strip()
nm['fuel'] = nm['FUEL_TYPE'].fillna('').astype(str).str.strip()
nm['cc'] = pd.to_numeric(nm['ENGINE_CAPACITY_AMOUNT'], errors='coerce')
nm['seatingCapacity'] = pd.to_numeric(nm['SEATING_CAPACITY'], errors='coerce')
nm['gvw'] = pd.to_numeric(nm['VEHICLEWEIGHT'], errors='coerce')
nm['startYear'] = nm['EFFECTIVE_START_DATE'].fillna('').astype(str).str.strip()
nm['endYear'] = nm['EFFECTIVE_END_DATE'].fillna('').astype(str).str.strip()
nm['model_id'] = nm['MODEL_ID'].fillna('').astype(str).str.strip() if 'MODEL_ID' in nm.columns else ''
nm['vehicleType'] = nm['VEHICLE_TYPE'].fillna('').astype(str).str.strip()

# Defining the exact column order requested by the user
new_cols = ['fuel', 'seatingCapacity', 'make_id', 'make', '_id', 'model', 'variant',
            'startYear', 'endYear', 'cc', 'gvw', 'vehicleType', 'model_id']

# Ensure all columns exist before selection, adding any that might be missing
for col in new_cols:
    if col not in nm.columns:
        nm[col] = '' 

# Selecting and ordering the final columns
final_new_records = nm[new_cols]
print("Transformation and column ordering complete.")
print("-" * 30)

print("--- Step 4: Saving Final New Records ---")
if not final_new_records.empty:
    final_new_records.to_csv('new_records44.csv', index=False)
    print(f"✓ Saved: 'new_records44.csv' with {len(final_new_records)} records.")
else:
    print("ℹ No new records found to save.")

print("\n" + "="*50)
print("Processing complete.")
print("="*50)