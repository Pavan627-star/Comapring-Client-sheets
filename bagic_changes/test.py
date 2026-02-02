import pandas as pd
from pathlib import Path

# 1. Define File Paths
CURRENT_MASTER = "bagic_current_master.csv"
NEW_MASTER = "bagic_new_master.xlsx" 
REPORT_XLSX = "diff_report_bagic.xlsx"
FINAL_CSV = "final_bagic_clean_data.csv"

# 2. Data Loading and Helper Functions

def load_and_normalize_new(new_path: str) -> pd.DataFrame:
    """Loads and standardizes the new master data for Bagic."""
    df = pd.read_excel(new_path, dtype=str)
    df.columns = df.columns.str.strip().str.lower()

    # Rename new master columns to the standard format
    rename_map = {
        'vehicle_make': 'make',
        'vehicle_model': 'model',
        'vehicle_subtype': 'variant',
        'cubic_capacity': 'cc',
        'carrying_capacity': 'seatingCapacity',
        'vehicle_gvw': 'gvw',
        'fuel': 'fuel',
        'vehicle_type': 'vehicleType',
        # Codes for building the ID
        'vehicle_type_code': 'vehicle_type_code',
        'vehicle_make_code': 'make_code',
        'vehicle_model_code': 'model_code',
    }
    df = df.rename(columns=rename_map)

    # Build _id from codes, similar to the reference script
    id_cols = ['vehicle_type_code', 'make_code', 'model_code']
    for col in id_cols:
        if col not in df.columns:
            raise KeyError(f"Column '{col}' not found in new master, cannot build _id.")
    df['_id'] = (
        df['vehicle_type_code'].astype(str).str.strip() + "~~" +
        df['make_code'].astype(str).str.strip() + "~~" +
        df['model_code'].astype(str).str.strip()
    )

    # Ensure all required columns exist
    keep_cols = ['_id', 'make', 'model', 'variant', 'cc', 'fuel', 'gvw', 'seatingCapacity', 'vehicleType']
    for c in keep_cols:
        if c not in df.columns:
            df[c] = pd.NA
    return df[keep_cols]


def load_current(current_path: str) -> pd.DataFrame:
    """Loads the current master CSV."""
    df = pd.read_csv(current_path, dtype=str, sep=",", engine="python", on_bad_lines="skip", encoding="utf-8")
    keep_cols = ['_id', 'make', 'model', 'variant', 'cc', 'fuel', 'gvw', 'vehicleType', 'seatingCapacity']
    for c in keep_cols:
        if c not in df.columns:
            df[c] = pd.NA
    return df[keep_cols]


def to_int_cols(df: pd.DataFrame, cols: list):
    """Converts specified columns to integer type."""
    for c in cols:
        df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0).astype(int)
    return df


def make_mismatch_df(merged: pd.DataFrame, col_old: str, col_new: str):
    """Creates a DataFrame of mismatches for a specific column."""
    mask = merged[col_old] != merged[col_new]
    df = merged.loc[mask, ['_id', 'make_old', 'model_old', 'variant_old', col_old, col_new]].copy()
    return df.rename(columns={'make_old': 'make', 'model_old': 'model', 'variant_old': 'variant'})


# 3. Main Reconciliation Logic
def main():
    """Main function to run the reconciliation process."""
    try:
        current = load_current(CURRENT_MASTER)
        new = load_and_normalize_new(NEW_MASTER)
    except FileNotFoundError as e:
        print(f"Error: {e}. Please ensure input files ('{CURRENT_MASTER}', '{NEW_MASTER}') exist.")
        return
    except KeyError as e:
        print(f"Key Error during data processing: {e}")
        return

    # Convert numeric columns to int for comparison
    numeric_cols = ['cc', 'gvw', 'seatingCapacity']
    current = to_int_cols(current, numeric_cols)
    new = to_int_cols(new, numeric_cols)

    print(f"Len of current master: {len(current)}")
    print(f"Len of new master: {len(new)}")

    # Identify new and deleted records
    new_only = new[~new['_id'].isin(current['_id'])].copy()
    deleted_rows = current[~current['_id'].isin(new['_id'])].copy()

    print("New data in new master count:", len(new_only))
    print("Deleted data from current master count:", len(deleted_rows))

    # In the reference script, this block carries over the 'vehicleType' for new rows
    # from existing data if available. This is useful if the new master is missing it.
    if not new_only.empty:
        temp = current[['_id', 'vehicleType']].drop_duplicates()
        new_only = new_only.merge(temp, on='_id', how='left', suffixes=('_new', '_old'))
        new_only['vehicleType'] = new_only['vehicleType_old'].fillna(new_only['vehicleType_new'])
        new_only.drop(columns=[c for c in new_only.columns if c.endswith('_old') or c.endswith('_new')], inplace=True)

    # Merge for comparison
    merged = pd.merge(current.add_suffix('_old'), new.add_suffix('_new'),
                      left_on='_id_old', right_on='_id_new', how='inner')
    merged['_id'] = merged['_id_old']
    print("Merged records (common _id):", len(merged))

    # Mismatch reports
    mismatch_reports = {}
    mismatch_reports['cc'] = make_mismatch_df(merged, 'cc_old', 'cc_new')
    mismatch_reports['fuel'] = make_mismatch_df(merged, 'fuel_old', 'fuel_new')
    mismatch_reports['seatingCapacity'] = make_mismatch_df(merged, 'seatingCapacity_old', 'seatingCapacity_new')
    mismatch_reports['vehicleType'] = make_mismatch_df(merged, 'vehicleType_old', 'vehicleType_new')

    gvw_changed_mask = merged['gvw_old'] != merged['gvw_new']
    # The reference script has a condition for GVW update. We'll mirror that.
    gvw_update_mask = gvw_changed_mask & (merged['gvw_new'] >= 3)
    mismatch_reports['gvw_update'] = merged.loc[gvw_update_mask,
                                                ['_id', 'make_old', 'model_old',
                                                 'variant_old', 'gvw_old', 'gvw_new']].copy()
    print("Mismatch counts:", {k: len(v) for k, v in mismatch_reports.items()})

    # Corrected old records
    corrected_old = merged[[
        '_id', 'make_old', 'model_old', 'variant_old', 'cc_old', 'fuel_old',
        'gvw_old', 'vehicleType_old', 'seatingCapacity_old', 'cc_new',
        'fuel_new', 'gvw_new', 'seatingCapacity_new'
    ]].copy()

    # Apply updates from new master
    corrected_old['cc'] = corrected_old['cc_new']
    corrected_old['fuel'] = corrected_old['fuel_new']
    corrected_old['seatingCapacity'] = corrected_old['seatingCapacity_new']
    corrected_old['gvw'] = corrected_old.apply(
        lambda r: r['gvw_new'] if int(r['gvw_new']) >= 3 else int(r['gvw_old']), axis=1)
    # Keep the old vehicleType for existing records
    corrected_old['vehicleType'] = corrected_old['vehicleType_old']

    # Finalize the corrected records
    corrected_old_final = corrected_old[[
        '_id', 'make_old', 'model_old', 'variant_old',
        'cc', 'fuel', 'gvw', 'vehicleType', 'seatingCapacity'
    ]].rename(columns={'make_old': 'make', 'model_old': 'model', 'variant_old': 'variant'})

    # Finalize the new records
    new_only_final = new_only[[
        '_id', 'make', 'model', 'variant',
        'cc', 'fuel', 'gvw', 'vehicleType', 'seatingCapacity'
    ]].copy()

    # Combine to create the final dataset
    final_clean_data = pd.concat([corrected_old_final, new_only_final], ignore_index=True)
    print("Final Clean Data Count:", len(final_clean_data))

    # Save final CSV
    final_clean_data.to_csv(FINAL_CSV, index=False)
    print(f"Final clean data exported to '{FINAL_CSV}'")

    # Save detailed Excel report
    with pd.ExcelWriter(REPORT_XLSX, engine='openpyxl') as writer:
        new_only_final.to_excel(writer, sheet_name='new_rows', index=False)
        deleted_rows.to_excel(writer, sheet_name='deleted_rows', index=False)
        mismatch_reports['cc'].to_excel(writer, sheet_name='mismatch_cc', index=False)
        mismatch_reports['fuel'].to_excel(writer, sheet_name='mismatch_fuel', index=False)
        mismatch_reports['seatingCapacity'].to_excel(writer, sheet_name='mismatch_seating', index=False)
        mismatch_reports['vehicleType'].to_excel(writer, sheet_name='mismatch_vehicleType', index=False)
        mismatch_reports['gvw_update'].to_excel(writer, sheet_name='mismatch_gvw_update', index=False)
        merged.to_excel(writer, sheet_name='merged_raw', index=False)
        final_clean_data.to_excel(writer, sheet_name='final_clean_data', index=False)

    print(f"Excel diff report written to '{REPORT_XLSX}'")


if __name__ == "__main__":
    main()
