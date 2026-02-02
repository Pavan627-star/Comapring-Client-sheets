import pandas as pd
from pathlib import Path

# loading data files and save data files
CURRENT_MASTER = "C:\\Users\\Pavan\\Desktop\\Comparison client sheets\\square_insurance\\sqaure insurance current master.csv"
NEW_MASTER = "C:\\Users\\Pavan\\Desktop\\Comparison client sheets\\square_insurance\\master_square_clean_data.csv"
REPORT_XLSX = "new_diff_report_square.xlsx"
FINAL_CSV = "final_master_square_clean_data.csv"


def load_and_normalize_new(new_path: Path) -> pd.DataFrame:
    df = pd.read_csv(new_path, dtype=str, keep_default_na=False)
    df.columns = df.columns.str.strip().str.lower()

    if "id" in df.columns:
        df = df.rename(columns={"id": "_id"})

    # Initialize vehicleType and gvw columns
    df['vehicleType'] = pd.NA
    df['gvw'] = pd.NA

    # rename columns 
    rename_map = {
        "modal": "model",
        "fule_type": "fuel",
        "cubic_capacity": "cc",
        "seating_capacity": "seatingCapacity",
        "veh_type_name": "class",
    }
    rename_applied = {k: v for k, v in rename_map.items() if k in df.columns}
    df = df.rename(columns=rename_applied)

    # Initial vehicleType and gvw assignment based on 'type' column
    if 'type' in df.columns:
        type_upper = df['type'].str.strip().str.upper()
        df.loc[type_upper == 'MISCD', 'vehicleType'] = 'M'
        df.loc[type_upper == 'PCV', 'vehicleType'] = 'T'
        df.loc[df['vehicleType'] == 'M', 'gvw'] = '2'
        df.loc[df['vehicleType'] == 'T', 'gvw'] = '0'

    # Refined logic based on 'type' and 'class' (Veh_Type_Name)
    if 'type' in df.columns and 'class' in df.columns:
        type_upper = df['type'].str.strip().str.upper()
        class_upper = df['class'].str.strip().str.upper()

        # type pcv and class TW -> vehicleType TWT, gvw 1
        mask_pcv_tw = (type_upper == 'PCV') & (class_upper == 'TW')
        df.loc[mask_pcv_tw, 'vehicleType'] = 'TWT'
        df.loc[mask_pcv_tw, 'gvw'] = '1'

        # type gcv and class 3W -> gvw 1
        mask_gcv_3w = (type_upper == 'GCV') & (class_upper == '3W')
        df.loc[mask_gcv_3w, 'gvw'] = '1'
        
    # keep required columns
    keep_cols = ['_id', 'make', 'model', 'variant', 'cc', 'fuel', 'gvw', 'seatingCapacity', 'vehicleType']
    for c in keep_cols:
        if c not in df.columns:
            df[c] = pd.NA
    return df[keep_cols]


def load_current(current_path: Path) -> pd.DataFrame:
    # current master is CSV
    df = pd.read_csv(
        current_path,
        dtype=str,
        sep=",",
        engine="python",
        on_bad_lines="skip",
        encoding="utf-8"
    )
    if "_id" not in df.columns:
        for col in ['vehicle class code', 'manufacturer code', 'vehicle model code']:
            if col not in df.columns:
                raise KeyError("Current master missing _id and no code columns to build it.")

    keep_cols = ['_id', 'make', 'model', 'variant', 'cc', 'fuel', 'gvw',
                 'vehicleType', 'seatingCapacity']
    for c in keep_cols:
        if c not in df.columns:
            df[c] = pd.NA
    return df[keep_cols]


#Helpers
def to_int_cols(df: pd.DataFrame, cols):
    for c in cols:
        df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0).astype(int)
    return df


def make_mismatch_df(merged: pd.DataFrame, col_old: str, col_new: str):
    mask = merged[col_old] != merged[col_new]
    df = merged.loc[mask, ['_id',
                           'make_old', 'model_old', 'variant_old',
                           col_old, col_new]].copy()
    return df.rename(columns={
        'make_old': 'make',
        'model_old': 'model',
        'variant_old': 'variant'
    })


#Main reconciliation
def main():
    current = load_current(CURRENT_MASTER)
    new = load_and_normalize_new(NEW_MASTER)

    # conversions
    current = to_int_cols(current, ['cc', 'gvw', 'seatingCapacity'])
    new = to_int_cols(new, ['cc', 'gvw', 'seatingCapacity'])

    print(f"len of  current master : {len(current)}")
    print(f"len of  new master : {len(new)}")

    # New and deleted
    new_only = new[~new['_id'].isin(current['_id'])].copy()
    deleted_rows = current[~current['_id'].isin(new['_id'])].copy()

    print("New data in new master count:", len(new_only))
    print("Deleted data from current master count:", len(deleted_rows))

    # Merge for comparison
    merged = pd.merge(current.add_suffix('_old'), new.add_suffix('_new'),
                      left_on='_id_old', right_on='_id_new', how='inner')
    merged['_id'] = merged['_id_old']
    print("Merged records (common _id):", len(merged))

    # Capture duplicates before dropping
    duplicates_in_merged = merged[merged.duplicated(subset=['_id'], keep=False)].copy()
    print(f"Found {len(duplicates_in_merged)} duplicate records in merged set before de-duplication.")

    # Remove duplicates from the merged set
    merged.drop_duplicates(subset=['_id'], keep='first', inplace=True)
    print("Merged records after duplicate removal:", len(merged))

    # mismatch reports
    mismatch_reports = {}
    mismatch_reports['cc'] = make_mismatch_df(merged, 'cc_old', 'cc_new')
    mismatch_reports['fuel'] = make_mismatch_df(merged, 'fuel_old', 'fuel_new')
    mismatch_reports['seatingCapacity'] = make_mismatch_df(merged, 'seatingCapacity_old', 'seatingCapacity_new')
    mismatch_reports['vehicleType'] = make_mismatch_df(merged, 'vehicleType_old', 'vehicleType_new')

    gvw_changed_mask = merged['gvw_old'] != merged['gvw_new']
    gvw_update_mask = gvw_changed_mask & (merged['gvw_new'] >= 3)
    mismatch_reports['gvw_update'] = merged.loc[gvw_update_mask,
                                                ['_id', 'make_old', 'model_old',
                                                 'variant_old', 'gvw_old', 'gvw_new']].copy()
    print("Mismatch counts:", {k: len(v) for k, v in mismatch_reports.items()})

    # Corrected old
    corrected_old = merged[[
        '_id',
        'make_old', 'model_old', 'variant_old',
        'cc_old', 'fuel_old', 'gvw_old', 'vehicleType_old', 'seatingCapacity_old',
        'cc_new', 'fuel_new', 'gvw_new', 'seatingCapacity_new', 'vehicleType_new'
    ]].copy()

    corrected_old['cc'] = corrected_old['cc_new']
    corrected_old['fuel'] = corrected_old['fuel_new']
    corrected_old['seatingCapacity'] = corrected_old['seatingCapacity_new']
    corrected_old['gvw'] = corrected_old['gvw_new']
    corrected_old['vehicleType'] = corrected_old['vehicleType_new']
    corrected_old_final = corrected_old[[
        '_id', 'make_old', 'model_old', 'variant_old',
        'cc', 'fuel', 'gvw', 'vehicleType', 'seatingCapacity'
    ]].rename(columns={
        'make_old': 'make',
        'model_old': 'model',
        'variant_old': 'variant'
    })

    new_only_final = new_only[[
        '_id', 'make', 'model', 'variant',
        'cc', 'fuel', 'gvw', 'vehicleType', 'seatingCapacity'
    ]].copy()

    final_clean_data = pd.concat([corrected_old_final, new_only_final], ignore_index=True)
    print("Final Clean Data Count:", len(final_clean_data))

    # Save CSV
    final_clean_data.to_csv(FINAL_CSV, index=False)
    print(f"Final square clean data exported to '{FINAL_CSV}'")

    # Save Excel with multiple sheets
    with pd.ExcelWriter(REPORT_XLSX, engine='openpyxl') as writer:
        new_only_final.to_excel(writer, sheet_name='new_rows', index=False)
        deleted_rows.to_excel(writer, sheet_name='deleted_rows', index=False)
        mismatch_reports['cc'].to_excel(writer, sheet_name='mismatch_cc', index=False)
        mismatch_reports['fuel'].to_excel(writer, sheet_name='mismatch_fuel', index=False)
        mismatch_reports['seatingCapacity'].to_excel(writer, sheet_name='mismatch_seating', index=False)
        mismatch_reports['vehicleType'].to_excel(writer, sheet_name='mismatch_vehicleType', index=False)
        mismatch_reports['gvw_update'].to_excel(writer, sheet_name='mismatch_gvw_update', index=False)
        merged.to_excel(writer, sheet_name='merged_raw', index=False)
        if not duplicates_in_merged.empty:
            duplicates_in_merged.to_excel(writer, sheet_name='duplicates_in_merged', index=False)
        final_clean_data.to_excel(writer, sheet_name='final_clean_data', index=False)

    print(f"Excel diff report written to '{REPORT_XLSX}'")


if __name__ == "__main__":
    main()