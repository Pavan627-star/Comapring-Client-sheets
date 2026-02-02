import pandas as pd
import numpy as np

try:
    # Read the new master and current master files
    new_master_raw = pd.read_csv("new_shriram_master_clean_data.csv", encoding='latin-1', dtype=str)
    current_master_raw = pd.read_csv("shriram finance cureent master.csv", encoding='latin-1', dtype=str)
    
    # Clean up column names by stripping leading/trailing whitespace
    new_master_raw.columns = new_master_raw.columns.str.strip()
    current_master_raw.columns = current_master_raw.columns.str.strip()

except FileNotFoundError as e:
    print(f"Error: {e}. Please ensure both 'new_shriram_master_clean_data.csv' and 'shriram finance cureent master.csv' are in the correct directory.")
    exit()
except Exception as e:
    print(f"An error occurred while reading the files: {e}")
    exit()

print("--- Pre-processing: Handling duplicates in current master ---")
# Drop duplicates from the current master, keeping the first occurrence
initial_current_master_rows = len(current_master_raw)
current_master_raw.drop_duplicates(subset=['_id'], keep='first', inplace=True)
duplicates_removed = initial_current_master_rows - len(current_master_raw)
if duplicates_removed > 0:
    print(f"Removed {duplicates_removed} duplicate '_id' entries from 'shriram finance cureent master.csv'.")
else:
    print("No duplicates found in 'shriram finance cureent master.csv'.")
print("-" * 30)


print("--- Step 1: Finding New and Deleted Record IDs ---")

# Use '_id' from both new master and current master for comparison
new_ids = new_master_raw['_id'].dropna().str.strip()
current_ids = current_master_raw['_id'].dropna().str.strip()

new_id_set = set(new_ids)
current_id_set = set(current_ids)

added_ids = new_id_set - current_id_set
deleted_ids = current_id_set - new_id_set

print(f"Found {len(added_ids)} new unique IDs.")
print(f"Found {len(deleted_ids)} deleted unique IDs.")
print("-" * 30)


print("--- Step 2: Processing New Records ---")
# Filter new records from the new_master_raw
new_records_df = new_master_raw[new_master_raw['_id'].isin(added_ids)].copy()

# Select the required columns directly, as they already match
final_new_records = new_records_df[[
    '_id', 'make', 'model', 'variant', 'fuel', 'cc', 'seatingCapacity', 'gvw', 'vehicleType'
]]

print(f"Processed {len(final_new_records)} new records.")
print("-" * 30)

print("--- Step 3: Processing Deleted Records ---")
# Filter out deleted records from the current master
updated_master = current_master_raw[~current_master_raw['_id'].isin(deleted_ids)].copy()
print(f"Removed {len(deleted_ids)} deleted records from the current master.")
print("-" * 30)

print("--- Step 4: Combining and Saving the Updated Master ---")
# Append the new records to the updated master
final_master = pd.concat([updated_master, final_new_records], ignore_index=True)

# Save the updated master file
output_filename = 'shriram_master_updated.csv'
final_master.to_csv(output_filename, index=False)

print(f"✓ Saved: '{output_filename}' with {len(final_master)} records.")
print("\n" + "="*50)
print("Processing complete.")
print("="*50)