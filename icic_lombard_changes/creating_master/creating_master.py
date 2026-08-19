import pandas as pd
import numpy as np

def load_data(new_master_path, current_master_path):
    """Loads new and current master data from CSV files."""
    try:
        new_master_raw = pd.read_csv(r"C:\mapper\Comapring-Client-sheets\icic_lombard_changes\compare_changes\output_new_25th_June.csv")
        current_master = pd.read_csv(r"C:\Users\Mansi\Downloads\631878a24ea5f1001e2eb0cd - 631878a24ea5f1001e2eb0cd.csv (1).csv")
        print("--- Initial Data Loading ---")
        print(f"Current Master Records: {len(current_master)}")
        print(f"New Master Records: {len(new_master_raw)}")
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

def split_model_variant(row):
    """Splits vehicle name into model and variant, handling manufacturer prefix."""
    name_parts = row['name'].split()
    manufacturer = row['manufacturer']
    if isinstance(manufacturer, str) and name_parts and name_parts[0].lower() == manufacturer.lower():
        model = name_parts[1] if len(name_parts) > 1 else ''
        variant = ' '.join(name_parts[2:])
    else:
        model = name_parts[0] if name_parts else ''
        variant = ' '.join(name_parts[1:])
    return pd.Series([model, variant])

def standardize_new_master(new_master_raw):
    """Standardizes the new master DataFrame."""
    new_master_raw[['model_new', 'variant_new']] = new_master_raw.apply(split_model_variant, axis=1)
    
    new_master = pd.DataFrame({
        '_id': new_master_raw['modelCode'],
        'make_new': new_master_raw['manufacturer'],
        'model_new': new_master_raw['name'],
        'variant_new': new_master_raw['name'],
        'fuel_new': new_master_raw['fuelType'].apply(standardize_fuel),
        'cc_new': new_master_raw['cubicCapacity'],
        'seatingCapacity_new': new_master_raw['seatCapacity'],
        'NO_OF_WHEELS_new': new_master_raw['noOfWheels'],
        'gvw_new': new_master_raw['grossWeight'],
        'CLASS_CODE_new': new_master_raw['classCode'],
        'carSegment_new': new_master_raw.get('carSegment')
    })
    
    numeric_cols = ['cc_new', 'seatingCapacity_new', 'gvw_new', 'NO_OF_WHEELS_new', 'CLASS_CODE_new']
    new_master[numeric_cols] = new_master[numeric_cols].apply(pd.to_numeric, errors='coerce')
    
    print("--- Data Standardization ---")
    print(f"Standardized new master has {len(new_master)} records.")
    print("-" * 30)
    return new_master

def identify_changes(current_master, new_master):
    """Identifies records to add, delete, and update."""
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
    return ids_to_add, ids_to_delete, ids_to_update

def apply_class_code_rules(df, class_col, wheels_col, carseg_col='carSegment_new'):
    """Sets vehicleType and gvw on `df` based on CLASS_CODE-driven rules.

    Writes always go to the final `vehicleType` and `gvw` columns. The *_col
    args name the columns to read from (which differ between the update path —
    where new values live in `_new` columns — and the add path, where they
    have already been renamed to their final names).
    """
    if carseg_col in df.columns:
        mask_24 = (df[class_col] == 24) & (df[carseg_col].notna())
        df.loc[mask_24, 'vehicleType'] = df.loc[mask_24, carseg_col]

    is_35 = df[class_col] == 35
    df.loc[is_35, 'vehicleType'] = 'M'
    df.loc[is_35, 'gvw'] = 2

    is_41 = df[class_col] == 41
    exception = is_41 & (df[wheels_col] == 3)
    df.loc[exception, 'vehicleType'] = np.nan
    df.loc[exception, 'gvw'] = 1

    general_41 = is_41 & ~exception
    df.loc[general_41, 'gvw'] = 0
    df.loc[general_41 & (df[wheels_col] == 2), 'vehicleType'] = 'TWT'
    df.loc[general_41 & (df[wheels_col] >= 4), 'vehicleType'] = 'T'

    for klass in (45, 37):
        mask = df[class_col] == klass
        df.loc[mask, 'vehicleType'] = np.nan
        df.loc[mask, 'gvw'] = 0

    return df

def apply_update_logic(merged_updates):
    """Applies business rules to update records."""
    # Basic field updates
    merged_updates['make'] = merged_updates['make_new']
    merged_updates['model'] = merged_updates['model_new']
    merged_updates['variant'] = merged_updates['variant_new']
    merged_updates['fuel'] = merged_updates['fuel_new']
    merged_updates['cc'] = merged_updates['cc_new']
    merged_updates['CLASS_CODE'] = merged_updates['CLASS_CODE_new']
    merged_updates['NO_OF_WHEELS'] = merged_updates['NO_OF_WHEELS_new']

    # Conditional GVW update
    merged_updates["gvw"] = merged_updates.apply(
        lambda row: row["gvw_new"] if pd.notna(row.get("gvw_new")) and pd.notna(row.get("gvw")) and float(row.get("gvw")) > 3 and row.get("gvw") != row.get("gvw_new") else row.get("gvw"),
        axis=1
    )

    # Update seating capacity if different
    merged_updates['seatingCapacity'] = np.where(
        merged_updates['seatingCapacity'] != merged_updates['seatingCapacity_new'],
        merged_updates['seatingCapacity_new'],
        merged_updates['seatingCapacity']
    )

    # Vehicle type / gvw updates based on CLASS_CODE
    apply_class_code_rules(
        merged_updates,
        class_col='CLASS_CODE_new',
        wheels_col='NO_OF_WHEELS_new',
    )

    return merged_updates

def process_changes(current_master, new_master, ids_to_add, ids_to_delete, ids_to_update):
    """Processes additions, deletions, and updates to the master data."""
    # Handle Deletions
    master_after_deletions = current_master[~current_master['_id'].isin(ids_to_delete)].copy()

    # Handle Updates
    rows_to_update_old = master_after_deletions[master_after_deletions['_id'].isin(ids_to_update)].copy()
    merged_updates = rows_to_update_old.merge(new_master, on='_id', how='left')
    numeric_cols = ['cc', 'seatingCapacity', 'gvw', 'NO_OF_WHEELS', 'CLASS_CODE_new']
    for col in numeric_cols:
        if col in merged_updates.columns:
            merged_updates[col] = pd.to_numeric(merged_updates[col], errors='coerce')
    
    updated_rows = apply_update_logic(merged_updates)

    # Handle Additions
    rows_to_add = new_master[new_master['_id'].isin(ids_to_add)].copy()
    rows_to_add = rows_to_add.rename(columns={
        'make_new': 'make', 'model_new': 'model', 'variant_new': 'variant',
        'fuel_new': 'fuel', 'cc_new': 'cc', 'seatingCapacity_new': 'seatingCapacity',
        'NO_OF_WHEELS_new': 'NO_OF_WHEELS', 'gvw_new': 'gvw', 'CLASS_CODE_new': 'CLASS_CODE'
    })
    rows_to_add['vehicleType'] = None
    apply_class_code_rules(
        rows_to_add,
        class_col='CLASS_CODE',
        wheels_col='NO_OF_WHEELS',
    )

    # Untouched rows
    untouched_rows = master_after_deletions[~master_after_deletions['_id'].isin(ids_to_update)]
    
    return untouched_rows, updated_rows, rows_to_add

def add_placeholder_ids(df):
    """Adds the make_id / model_id columns with a constant 'NA' placeholder."""
    df = df.copy()
    df['make_id'] = "NA"
    df['model_id'] = "NA"
    return df

def assemble_and_save(untouched_rows, updated_rows, new_rows, final_cols, output_path, report_path):
    """Assembles the final master DataFrame and saves it."""
    untouched_rows = add_placeholder_ids(untouched_rows)
    updated_rows = add_placeholder_ids(updated_rows)
    new_rows = add_placeholder_ids(new_rows)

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

    # Save the gvw and vehicleType report
    gvw_report = final_master[['_id', 'gvw', 'vehicleType']]
    gvw_report.to_csv(report_path, index=False)
    print(f"Successfully saved gvw/vehicleType report to '{report_path}'")
    return final_master

def main():
    """Main function to run the data processing pipeline."""
    # Configuration
    new_master_path = "C:\\mapper\\Comapring-Client-sheets\\icic_lombard_changes\\compare_changes\\output_new_25th_June.csv"
    current_master_path = "C:\\Users\\Mansi\\Downloads\\631878a24ea5f1001e2eb0cd - 631878a24ea5f1001e2eb0cd.csv (1).csv"
    output_path = 'icic sheet updated_version2_25th_June.csv'
    report_path = 'gvw_vehicleType_updates_25th_June.csv'
    final_cols = [
        '_id', 'make', 'make_id', 'model', 'model_id', 'variant', 'cc', 'fuel',
        'seatingCapacity', 'NO_OF_WHEELS', 'gvw', 'vehicleType', 'CLASS_CODE'
    ]

    #  Data Loading 
    new_master_raw, current_master = load_data(new_master_path, current_master_path)

    # Standardization
    new_master = standardize_new_master(new_master_raw)

    # Change Identification
    ids_to_add, ids_to_delete, ids_to_update = identify_changes(current_master, new_master)

    # Process Changes
    untouched, updated, additions = process_changes(current_master, new_master, ids_to_add, ids_to_delete, ids_to_update)

    # Assemble and Save
    final_clean_data = assemble_and_save(untouched, updated, additions, final_cols, output_path, report_path)

    # Generate Excel Diff Report
    REPORT_XLSX = '25th_June_diff_report.xlsx'

    deleted_rows = current_master[current_master['_id'].isin(ids_to_delete)]
    new_only_final = new_master[new_master['_id'].isin(ids_to_add)]

    # Create merged dataframe for updated rows to compare old and new values
    update_ids_df = pd.DataFrame(list(ids_to_update), columns=['_id'])
    
    # Rename columns in current_master for correct _old suffix handling
    current_master_renamed = current_master.rename(columns={
        'cc': 'cc_old', 
        'fuel': 'fuel_old', 
        'seatingCapacity': 'seatingCapacity_old',
        'NO_OF_WHEELS': 'NO_OF_WHEELS_old',
        'gvw': 'gvw_old', 
        'CLASS_CODE': 'CLASS_CODE_old',
        'make': 'make_old',
        'model': 'model_old',
        'variant': 'variant_old',
        'vehicleType': 'vehicleType_old'
    })
    
    # Merge using the renamed current_master and new_master
    merged = update_ids_df.merge(current_master_renamed, on='_id', how='left').merge(
        new_master, on='_id', how='left' # No suffixes needed here as pre-renamed
    )

    def make_mismatch_df(merged_df, old_col, new_col):
        """Creates a DataFrame for mismatches in a specific column."""
        # Ensure columns exist to avoid errors
        if old_col not in merged_df.columns or new_col not in merged_df.columns:
            return pd.DataFrame()
        
        # Comparing values after converting them to strings to handle different types
        mismatch_mask = merged_df[old_col].astype(str) != merged_df[new_col].astype(str)
        
        report_cols = ['_id', 'make_old', 'model_old', 'variant_old', old_col, new_col]
        # Ensure all columns for the report are present in the dataframe
        if not all(c in merged_df.columns for c in report_cols):
            return pd.DataFrame()

        return merged_df.loc[mismatch_mask, report_cols].copy()

    # mismatch reports
    mismatch_reports = {}
    mismatch_reports['cc'] = make_mismatch_df(merged, 'cc_old', 'cc_new')
    mismatch_reports['fuel'] = make_mismatch_df(merged, 'fuel_old', 'fuel_new')
    mismatch_reports['seatingCapacity'] = make_mismatch_df(merged, 'seatingCapacity_old', 'seatingCapacity_new')
    mismatch_reports['make'] = make_mismatch_df(merged, 'make_old', 'make_new')
    mismatch_reports['model'] = make_mismatch_df(merged, 'model_old', 'model_new')
    mismatch_reports['variant'] = make_mismatch_df(merged, 'variant_old', 'variant_new')
    
    # For vehicleType, the new value is in the 'updated' dataframe.
    merged_with_vt = merged.merge(updated[['_id', 'vehicleType']], on='_id', how='left').rename(columns={'vehicleType': 'vehicleType_new'})
    mismatch_reports['vehicleType'] = make_mismatch_df(merged_with_vt, 'vehicleType_old', 'vehicleType_new')

    gvw_changed_mask = merged['gvw_old'] != merged['gvw_new']
    gvw_update_mask = gvw_changed_mask & (merged['gvw_new'] >= 3)
    mismatch_reports['gvw_update'] = merged.loc[gvw_update_mask,
                                                ['_id', 'make_old', 'model_old',
                                                 'variant_old', 'gvw_old', 'gvw_new']].copy()
    print("Mismatch counts:", {k: len(v) for k, v in mismatch_reports.items()}) 
    
    # Save Excel with multiple sheets
    with pd.ExcelWriter(REPORT_XLSX, engine='openpyxl') as writer:
        new_only_final.to_excel(writer, sheet_name='new_rows', index=False)
        deleted_rows.to_excel(writer, sheet_name='deleted_rows', index=False)
        mismatch_reports['cc'].to_excel(writer, sheet_name='mismatch_cc', index=False)
        mismatch_reports['fuel'].to_excel(writer, sheet_name='mismatch_fuel', index=False)
        mismatch_reports['seatingCapacity'].to_excel(writer, sheet_name='mismatch_seating', index=False)
        mismatch_reports['make'].to_excel(writer, sheet_name='mismatch_make', index=False)
        mismatch_reports['model'].to_excel(writer, sheet_name='mismatch_model', index=False)
        mismatch_reports['variant'].to_excel(writer, sheet_name='mismatch_variant', index=False)
        mismatch_reports['vehicleType'].to_excel(writer, sheet_name='mismatch_vehicleType', index=False)
        mismatch_reports['gvw_update'].to_excel(writer, sheet_name='mismatch_gvw_update', index=False)
        merged.to_excel(writer, sheet_name='merged_raw', index=False)
        final_clean_data.to_excel(writer, sheet_name='final_clean_data', index=False)

    print(f"Excel diff report written to '{REPORT_XLSX}'")


if __name__ == "__main__":
    main()
