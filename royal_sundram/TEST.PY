import pandas as pd
import numpy as np

# --- 1. Load Data ---
try:
    new_master_raw = pd.read_csv("new_master_royal_sundram.csv", encoding='latin-1')
    current_master = pd.read_csv("royal_sundram_current_master.csv", encoding='latin-1')
except FileNotFoundError as e:
    print(f"Error: {e}. Please ensure CSV files are in the correct directory.")
    exit()

print("--- Initial Data Loading ---")
print(f"Current Master Records: {len(current_master)}")
print(f"New Master Records: {len(new_master_raw)}")
print("-" * 30)

# --- 2. Standardize New Master Data ---
# Create a working copy and build expected fields with sensible fallbacks
nm = new_master_raw.copy()

# normalize keys and strip whitespace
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
nm['class_code'] = nm['UPDATED_VEHICLE_CLASS_FOR_PAYOUT'].fillna('').astype(str).str.strip()

# select the normalized columns as new_master
new_master = nm[['fuel', 'seatingCapacity', 'make_id', 'make', '_id', 'model', 'variant', 
              'startYear', 'endYear', 'cc', 'gvw', 'vehicleType', 'model_id']].copy()

print("--- Data Standardization ---")
print(f"Standardized new master has {len(new_master)} records.")
print("-" * 30)


# --- 3. Identify Changes ---
# Normalize _id columns to string and strip whitespace for fair comparison
new_master['_id'] = new_master['_id'].astype(str).str.strip()
current_master['_id'] = current_master['_id'].astype(str).str.strip()

print("\n--- Debug Info ---")
print(f"New Master unique _ids: {new_master['_id'].nunique()}")
print(f"Current Master unique _ids: {current_master['_id'].nunique()}")
print(f"Sample new _ids: {new_master['_id'].head(3).tolist()}")
print(f"Sample current _ids: {current_master['_id'].head(3).tolist()}")

# Filter new records: those in new_master but not in current_master
new_only = new_master[~new_master['_id'].isin(current_master['_id'])].copy()

# Filter deleted records: those in current_master but not in new_master
deleted_rows = current_master[~current_master['_id'].isin(new_master['_id'])].copy()

# Filter common records: those present in both
common_rows = current_master[current_master['_id'].isin(new_master['_id'])].copy()

print(f"IDs in both: {len(common_rows)}")
print("-" * 30)

print("--- Change Analysis ---")
print(f"Records to Add (New): {len(new_only)}")
print(f"Records to Delete: {len(deleted_rows)}")
print(f"Records Common (No changes): {len(common_rows)}")
print("-" * 30)


# --- 4. Process Deletions ---
print("--- Deleted Records ---")
print(f"Total Deleted: {len(deleted_rows)}")
print("-" * 30)


# --- 5. Process New Records (Additions) ---
new_records = new_only.copy()

# Define columns for new records - FULL FORMAT
new_cols = ['fuel', 'seatingCapacity', 'make_id', 'make', '_id', 'model', 'variant', 
            'startYear', 'endYear', 'cc', 'gvw', 'vehicleType', 'model_id']

new_records = new_records[new_cols].copy()

# Replace 'nan' strings and null values with empty strings
new_records = new_records.fillna('').replace('nan', '').replace('None', '')

print("--- New Records ---")
print(f"Total New: {len(new_records)}")
print("-" * 30)


# --- 6. Assemble Final Master (without modifications) ---
# Keep only common records (unchanged)
final_master = common_rows.copy()

# Reorder columns to match schema
final_cols = ['fuel', 'seatingCapacity', 'make_id', 'make', '_id', 'model', 'variant', 
              'startYear', 'endYear', 'cc', 'gvw', 'vehicleType', 'model_id']

# Select only available columns from final_master
available_cols = [col for col in final_cols if col in final_master.columns]
final_master = final_master[available_cols]

print("--- Final Master Assembly ---")
print(f"Final master has {len(final_master)} records (unchanged + kept).")
print(f"Unique _id count: {final_master['_id'].nunique()}")
print("-" * 30)


# --- 7. Save Results ---
# Save final master
# final_master.to_csv('royal_sundram_final_master.csv', index=False)
# print("✓ Saved: 'royal_sundram_final_master.csv'")

# Save new records (NEW SHEET)
new_records.to_csv('new_records33.csv', index=False)
print("✓ Saved: 'new_records33.csv' (New Records Only)")

# # Save deleted records for reference
# deleted_records.to_csv('royal_sundram_deleted_records.csv', index=False)
# print("✓ Saved: 'royal_sundram_deleted_records.csv' (Deleted Records)")

# Summary report
summary_report = pd.DataFrame({
    'Category': ['Total New Records', 'Total Deleted Records', 'Common Records (Unchanged)', 'Final Master Total'],
    'Count': [len(new_records), len(deleted_rows), len(common_rows), len(final_master)]
})

# summary_report.to_csv('royal_sundram_summary_report.csv', index=False)
# print("✓ Saved: 'royal_sundram_summary_report.csv'")

# print("\n" + "="*50)