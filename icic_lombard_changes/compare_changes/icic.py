import pandas as pd
import numpy as np

# --- 1. Load Data ---
try:
    # Load the new master data and the current master data
    new_master_raw = pd.read_csv("output1.csv")
    current_master = pd.read_csv("icici_lombard_current_master.csv")
except FileNotFoundError as e:
    print(f"Error: {e}. Please make sure 'output1.csv' and 'icici_lombard_current_master.csv' are in the correct directory.")
    exit()

print("--- Initial Data Loading ---")
print(f"Current Master Records: {len(current_master)}")
print(f"New Master Records: {len(new_master_raw)}")
print("-" * 30)


# --- 2. Standardize New Master Data ---
# Function to split model and variant based on manufacturer name
def split_model_variant(row):
    name_parts = row['name'].split()
    manufacturer = row['manufacturer']
    
    # Check if manufacturer is a string before calling lower()
    if isinstance(manufacturer, str) and name_parts and name_parts[0].lower() == manufacturer.lower():
        model = name_parts[1] if len(name_parts) > 1 else ''
        variant = ' '.join(name_parts[2:])
    else:
        model = name_parts[0] if name_parts else ''
        variant = ' '.join(name_parts[1:])
        
    return pd.Series([model, variant])

# Apply the function to create new model and variant columns
new_master_raw[['model_new', 'variant_new']] = new_master_raw.apply(split_model_variant, axis=1)

# Create a new DataFrame with standardized column names for easier merging
new_master = pd.DataFrame({
    '_id': new_master_raw['modelCode'],
    'make_new': new_master_raw['manufacturer'],
    'model_new': new_master_raw['model_new'],
    'variant_new': new_master_raw['variant_new'],
    'fuel_new': new_master_raw['fuelType'],
    'cc_new': new_master_raw['cubicCapacity'],
    'seatingCapacity_new': new_master_raw['seatCapacity'],
    'NO_OF_WHEELS_new': new_master_raw['noOfWheels'],
    'gvw_new': new_master_raw['grossWeight'],
    'CLASS_CODE_new': new_master_raw['classCode'],
    'carSegment_new': new_master_raw['carSegment'] if 'carSegment' in new_master_raw.columns else np.nan
})

# Convert numeric columns to numeric types, coercing errors
for col in ['cc_new', 'seatingCapacity_new', 'gvw_new', 'NO_OF_WHEELS_new']:
    new_master[col] = pd.to_numeric(new_master[col], errors='coerce')

print("--- Data Standardization ---")
print(f"Standardized new master has {len(new_master)} records.")
print("-" * 30)


# --- 3. Identify Changes ---
current_ids = set(current_master['_id'])
new_ids = set(new_master['_id'])

ids_to_add = new_ids - current_ids
ids_to_delete = current_ids - new_ids
ids_to_update = current_ids.intersection(new_ids)

print("--- Change Analysis ---")
print(f"Records to Add: {len(ids_to_add)}")
print(f"Records to Delete: {len(ids_to_delete)}")
print(f"Records to Update: {len(ids_to_update)}")
print("-" * 30)


# --- 4. Process Deletions and Updates ---
# Remove deleted rows from the current master
master_after_deletions = current_master[~current_master['_id'].isin(ids_to_delete)].copy()

# Isolate the rows that will be updated
rows_to_update_old = master_after_deletions[master_after_deletions['_id'].isin(ids_to_update)].copy()

# Merge with new data to get the new values for updates
merged_updates = rows_to_update_old.merge(new_master, on='_id', how='left')

# Convert relevant old columns to numeric for comparison
for col in ['cc', 'seatingCapacity', 'gvw', 'NO_OF_WHEELS']:
    if col in merged_updates.columns:
        merged_updates[col] = pd.to_numeric(merged_updates[col], errors='coerce')


# --- 5. Apply Update Logic ---
# Rule: Update make, model, variant, fuel, cc, and other specs from new master.
merged_updates['make'] = merged_updates['make_new']
# merged_updates['model'] = merged_updates['model_new']
# merged_updates['variant'] = merged_updates['variant_new']
merged_updates['fuel'] = merged_updates['fuel_new']
merged_updates['cc'] = merged_updates['cc_new']

# Rule: Use the specific conditional logic for gvw
# Note: The lambda function is adapted to use the column names from the merged frame ('gvw' and 'gvw_new')
merged_updates["gvw"] = merged_updates.apply(
    lambda row: (
        row["gvw_new"]
        if pd.notna(row.get("gvw_new"))
        and pd.notna(row.get("gvw"))
        and float(row.get("gvw")) > 3
        and row.get("gvw") != row.get("gvw_new")
        else row.get("gvw")
    ),
    axis=1
)

# Rule: Update seatingCapacity if the new value is different
merged_updates['seatingCapacity'] = np.where(
    merged_updates['seatingCapacity'] != merged_updates['seatingCapacity_new'],
    merged_updates['seatingCapacity_new'],
    merged_updates['seatingCapacity']
)

# Rule: Update CLASS_CODE and NO_OF_WHEELS from new master
merged_updates['CLASS_CODE'] = merged_updates['CLASS_CODE_new']
merged_updates['NO_OF_WHEELS'] = merged_updates['NO_OF_WHEELS_new']

# Rule: Update vehicleType for updated rows with CLASS_CODE 24
if 'carSegment_new' in merged_updates.columns:
    mask = (merged_updates['CLASS_CODE_new'] == 24) & (merged_updates['carSegment_new'].notna())
    merged_updates.loc[mask, 'vehicleType'] = merged_updates.loc[mask, 'carSegment_new']

# Rule: Update vehicleType and gvw for updated rows based on specific CLASS_CODEs
# For CLASS_CODE 35
is_class_35 = merged_updates['CLASS_CODE_new'] == 35
merged_updates.loc[is_class_35, 'vehicleType'] = 'M'
merged_updates.loc[is_class_35, 'gvw'] = 2

# For CLASS_CODE 41
is_class_41 = merged_updates['CLASS_CODE_new'] == 41

# Special exception for CLASS_CODE 41
exception_mask = is_class_41 & (merged_updates['NO_OF_WHEELS_new'] == 3) & (merged_updates['gvw_new'] == 1)
merged_updates.loc[exception_mask, 'vehicleType'] = np.nan
merged_updates.loc[exception_mask, 'gvw'] = 1 # Set gvw to 1 as per the new rule

# General rule for all other CLASS_CODE 41 rows
general_class_41_mask = is_class_41 & ~exception_mask
merged_updates.loc[general_class_41_mask, 'gvw'] = 0
is_twt_within_general_41 = general_class_41_mask & (merged_updates['NO_OF_WHEELS_new'] == 2)
is_t_within_general_41 = general_class_41_mask & (merged_updates['NO_OF_WHEELS_new'] != 2)
merged_updates.loc[is_twt_within_general_41, 'vehicleType'] = 'TWT'
merged_updates.loc[is_t_within_general_41, 'vehicleType'] = 'T'

# For CLASS_CODE 45
is_class_45 = merged_updates['CLASS_CODE_new'] == 45
merged_updates.loc[is_class_45, 'vehicleType'] = np.nan
merged_updates.loc[is_class_45, 'gvw'] = 0


# --- 6. Process Additions ---
# Get the full records for the new IDs to be added
rows_to_add = new_master[new_master['_id'].isin(ids_to_add)].copy()
# Rename columns to match the final master schema
rows_to_add = rows_to_add.rename(columns={
    'make_new': 'make', 'model_new': 'model', 'variant_new': 'variant',
    'fuel_new': 'fuel', 'cc_new': 'cc', 'seatingCapacity_new': 'seatingCapacity',
    'NO_OF_WHEELS_new': 'NO_OF_WHEELS', 'gvw_new': 'gvw', 'CLASS_CODE_new': 'CLASS_CODE'
})
# For new rows, vehicleType will be NaN unless we have a default.
rows_to_add['vehicleType'] = np.nan

# Rule: For new rows with CLASS_CODE 24, use carSegment for vehicleType
if 'carSegment_new' in rows_to_add.columns:
    rows_to_add['vehicleType'] = np.where(
        (rows_to_add['CLASS_CODE'] == 24) & (rows_to_add['carSegment_new'].notna()),
        rows_to_add['carSegment_new'],
        rows_to_add['vehicleType']
    )


# --- 7. Assemble the Final DataFrame ---
# Define the columns for the final master file
final_cols = [
    '_id', 'make', 'model', 'variant', 'cc', 'fuel', 'seatingCapacity',
    'NO_OF_WHEELS', 'gvw', 'vehicleType', 'CLASS_CODE'
]

# Get the rows that were not updated
untouched_rows = master_after_deletions[~master_after_deletions['_id'].isin(ids_to_update)]

# Combine the three parts: untouched, updated, and new
final_master = pd.concat([
    untouched_rows[final_cols],
    merged_updates[final_cols],
    rows_to_add[final_cols]
], ignore_index=True)

# Drop duplicates as a final safety check
final_master = final_master.drop_duplicates(subset=['_id'], keep='first')

print("--- Final Assembly ---")
print(f"Final master has {len(final_master)} records.")
print(f"Unique _id count in final master: {final_master['_id'].nunique()}")
print(f"Expected unique count from new master: {new_master['_id'].nunique()}")
print("-" * 30)


# --- 8. Save the Result ---
final_master.to_csv('icic sheet with vehicletype.csv', index=False)
print("Successfully saved the updated master file to 'icic sheet with vehicletype.csv'")

# Save the gvw and vehicleType report
gvw_vehicle_type_report = final_master[['_id', 'gvw', 'vehicleType']]
gvw_vehicle_type_report.to_csv('gvw_vehicleType_updates.csv', index=False)
print("Successfully saved the gvw and vehicleType report to 'gvw_vehicleType_updates.csv'")
