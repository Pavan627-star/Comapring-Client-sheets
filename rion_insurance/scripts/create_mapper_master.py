import pandas as pd
import numpy as np

def load_data(new_master_path): # Removed current_master_path
    """Loads new master data from CSV and creates an empty current master."""
    try:
        new_master_raw = pd.read_csv(new_master_path)
        # Create an empty current master DataFrame with _id column
        current_master = pd.DataFrame(columns=['_id']) 
        
        print("--- Initial Data Loading ---")
        print(f"New Master Records: {len(new_master_raw)}")
        print(f"Current Master Records: {len(current_master)}")
        print("-" * 30)
        return new_master_raw, current_master
    except FileNotFoundError as e:
        print(f"Error: {e}. Please check file paths.")
        exit()

def standardize_fuel(fuel_type):
    """Standardizes fuel type strings."""
    if not isinstance(fuel_type, str):
        return fuel_type
    fuel_type_lower = fuel_type.lower()
    if 'diesel' in fuel_type_lower:
        return 'Diesel'
    if 'petrol' in fuel_type_lower:
        return 'Petrol'
    if 'electric' in fuel_type_lower:
        return 'Electric Hybrid' if 'hybrid' in fuel_type_lower else 'Electric'
    return fuel_type

def standardize_new_master(new_master_raw):
    """Standardizes the new master DataFrame."""
    
    # Standardize column names to lowercase
    new_master_raw.columns = [col.lower() for col in new_master_raw.columns]

    # Define the mapping from old column names to new column names
    column_mapping = {
        'vehiclemodelcode': '_id',
        'vehiclemanufacturecode': 'make_id_new',
        'manufacture': 'make_new',
        'vehiclemodel': 'model_new',
        'fueltype': 'fuel_new',
        'cubiccapacity': 'cc_new',
        'seatingcapacity': 'seatingcapacity_new',
        'numberofwheels': 'no_of_wheels_new',
        'gvw': 'gvw_new',
        'vehicleclasscode': 'class_code_new',
        'segment': 'segment_new'
    }

    # Create a new DataFrame with the mapped columns
    new_master = new_master_raw.rename(columns=column_mapping)
    
    # Create variant_new from model_new
    new_master['variant_new'] = new_master['model_new']

    # Apply fuel standardization
    new_master['fuel_new'] = new_master['fuel_new'].apply(standardize_fuel)

    # Ensure all columns from the mapping are present
    for new_col in column_mapping.values():
        if new_col not in new_master.columns:
            new_master[new_col] = np.nan

    numeric_cols = ['cc_new', 'seatingcapacity_new', 'gvw_new', 'no_of_wheels_new']
    for col in numeric_cols:
        if col in new_master.columns:
            new_master[col] = pd.to_numeric(new_master[col], errors='coerce')
    
    print("--- Data Standardization ---")
    print(f"Standardized new master has {len(new_master)} records.")
    print("Columns in standardized new master:", new_master.columns.tolist())
    print("-" * 30)
    return new_master

def identify_changes(current_master, new_master):
    """Identifies records to add, delete, and update.
    Modified to treat all new_master records as additions if current_master is empty."""
    current_ids = set(current_master['_id'])
    new_ids = set(new_master['_id'])
    
    # If current_master is empty, treat all new_master records as additions
    if len(current_master) == 0:
        ids_to_add = new_ids
        ids_to_delete = set()
        ids_to_update = set()
    else: # Original logic if current_master is not empty
        ids_to_add = new_ids - current_ids
        ids_to_delete = current_ids - new_ids
        ids_to_update = current_ids.intersection(new_ids)
    
    print("--- Change Analysis ---")
    print(f"Records to Add: {len(ids_to_add)}")
    print(f"Records to Delete: {len(ids_to_delete)}")
    print(f"Records to Update: {len(ids_to_update)}")
    print("-" * 30)
    return ids_to_add, ids_to_delete, ids_to_update

def _apply_vehicletype_logic(df):
    """Applies vehicle type and GVW logic based on class_code and other fields.
    Assumes columns are already renamed (e.g., class_code, segment)."""
    
    # Initialize vehicletype if it doesn't exist
    if 'vehicletype' not in df.columns:
        df['vehicletype'] = pd.Series(dtype='object')

    # Vehicle type updates based on CLASS_CODE
    if 'segment' in df.columns: # Changed from segment_new
        mask = (df['class_code'] == 24) & (df['segment'].notna()) # Changed from class_code_new
        df.loc[mask, 'vehicletype'] = df.loc[mask, 'segment']

    # Class-specific rules
    is_class_35 = df['class_code'] == 35 # Changed from class_code_new
    df.loc[is_class_35, 'vehicletype'] = 'M'
    df.loc[is_class_35, 'gvw'] = 2

    is_class_41 = df['class_code'] == 41 # Changed from class_code_new
    exception_mask = is_class_41 & (df['no_of_wheels'] == 3) & (df['gvw'] == 1) # Changed from _new
    df.loc[exception_mask, 'vehicletype'] = np.nan
    df.loc[exception_mask, 'gvw'] = 1
    
    general_class_41_mask = is_class_41 & ~exception_mask
    df.loc[general_class_41_mask, 'gvw'] = 0
    df.loc[general_class_41_mask & (df['no_of_wheels'] == 2), 'vehicletype'] = 'TWT' # Changed from _new
    df.loc[general_class_41_mask & (df['no_of_wheels'] != 2), 'vehicletype'] = 'T' # Changed from _new

    is_class_45 = df['class_code'] == 45 # Changed from class_code_new
    df.loc[is_class_45, 'vehicletype'] = np.nan
    df.loc[is_class_45, 'gvw'] = 0
    
    return df


def apply_update_logic(merged_updates):
    """Applies business rules to update records."""
    # Basic field updates
    merged_updates['make_id'] = merged_updates['make_id_new']
    merged_updates['make'] = merged_updates['make_new']
    merged_updates['model'] = merged_updates['model_new']
    merged_updates['variant'] = merged_updates['variant_new']
    merged_updates['fuel'] = merged_updates['fuel_new']
    merged_updates['cc'] = merged_updates['cc_new']
    merged_updates['class_code'] = merged_updates['class_code_new']
    merged_updates['no_of_wheels'] = merged_updates['no_of_wheels_new']
    merged_updates['gvw'] = merged_updates['gvw_new'] # Directly assign gvw

    # Update seating capacity if different
    merged_updates['seatingcapacity'] = np.where(
        merged_updates['seatingcapacity'] != merged_updates['seatingcapacity_new'],
        merged_updates['seatingcapacity_new'],
        merged_updates['seatingcapacity']
    )

    # Now apply the standardized vehicle type logic
    merged_updates = _apply_vehicletype_logic(merged_updates)

    return merged_updates

def process_changes(current_master, new_master, ids_to_add, ids_to_delete, ids_to_update):
    """Processes additions, deletions, and updates to the master data."""
    # Handle Deletions
    master_after_deletions = current_master[~current_master['_id'].isin(ids_to_delete)].copy()

    # Handle Updates - simplified as we only want data from new master
    updated_rows = new_master[new_master['_id'].isin(ids_to_update)].copy()

    # Handle Additions
    rows_to_add = new_master[new_master['_id'].isin(ids_to_add)].copy()
    
    # Rename columns first for both updates and additions
    for df in [rows_to_add, updated_rows]:
        df.rename(columns={
            'make_id_new': 'make_id',
            'make_new': 'make', 
            'model_new': 'model', 
            'variant_new': 'variant',
            'fuel_new': 'fuel', 
            'cc_new': 'cc', 
            'seatingcapacity_new': 'seatingcapacity',
            'no_of_wheels_new': 'no_of_wheels', 
            'gvw_new': 'gvw', 
            'class_code_new': 'class_code',
            'segment_new': 'segment' # Also rename segment_new
        }, inplace=True)
    
        # Apply vehicle type logic to additions after renaming columns
        _apply_vehicletype_logic(df)

    # Untouched rows - simplified as we only want data from new master
    untouched_rows = pd.DataFrame(columns=current_master.columns) # Empty dataframe for untouched

    return untouched_rows, updated_rows, rows_to_add

def assemble_and_save(untouched_rows, updated_rows, new_rows, final_cols, output_path):
    """Assembles the final master DataFrame and saves it."""
    # Ensure all dataframes have the final columns before concatenation
    for df_item in [untouched_rows, updated_rows, new_rows]:
        for col in final_cols:
            if col not in df_item.columns:
                df_item[col] = np.nan
        # Reset index to ensure unique indices for concatenation
        df_item.reset_index(drop=True, inplace=True)
                
    final_master = pd.concat([
        untouched_rows[final_cols],
        updated_rows[final_cols],
        new_rows[final_cols]
    ], ignore_index=True)
    
    final_master = final_master.drop_duplicates(subset=['_id'], keep='first')
    
    print("--- Final Assembly ---")
    print(f"Final master has {len(final_master)} records.")
    print("-" * 30)
    
    final_master.to_csv(output_path, index=False)
    print(f"Successfully saved updated master file to '{output_path}'")
    return final_master

def main():
    """Main function to run the data processing pipeline."""
    # Configuration
    new_master_path = "output/new_master_rion_final.csv"
    output_path = 'output/mapper_master.csv'
    final_cols = [
        '_id', 'make_id', 'make', 'model', 'variant', 'cc', 'fuel', 'seatingcapacity',
        'no_of_wheels', 'gvw', 'vehicletype', 'class_code'
    ]

    #  Data Loading 
    new_master_raw, current_master = load_data(new_master_path) # Only new_master_path passed

    # Standardization
    new_master = standardize_new_master(new_master_raw)

    # Change Identification
    ids_to_add, ids_to_delete, ids_to_update = identify_changes(current_master, new_master)

    # Process Changes
    untouched, updated, additions = process_changes(current_master, new_master, ids_to_add, ids_to_delete, ids_to_update)

    # Assemble and Save
    final_clean_data = assemble_and_save(untouched, updated, additions, final_cols, output_path)

if __name__ == "__main__":
    main()