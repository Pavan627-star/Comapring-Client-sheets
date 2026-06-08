import pandas as pd
from pathlib import Path
import numpy as np

CURRENT_MASTER = "C:\\Users\\Mansi\\Downloads\\667e699cf1a7070028e036d9.csv"
NEW_MASTER = "C:\\Users\\Mansi\\Downloads\\zoop_data(Sheet 1).csv"
REPORT_XLSX = "diff_report_bagic.xlsx"
# FINAL_CSV = "final_bagic_clean_data.csv"
FINAL_CSV = "final_bagic_clean_data_8th_June.csv"

def load_and_normalize_new(new_path: str) -> pd.DataFrame:
    df = pd.read_csv(new_path, dtype=str, sep=",", engine="python", on_bad_lines="skip", encoding="latin1")
    df.columns = df.columns.str.strip().str.lower()
    rename_map = {
        'vehicle_code': '_id',
        'vehicle_make': 'make',
        'vehicle_make_code': 'make_id',
        'vehicle_model': 'model',
        'vehicle_model_code': 'model_id',
        'vehicle_subtype': 'variant',
        'vehicle_subtype_code': 'variant_id',
        'cubic_capacity': 'cc',
        'carrying_capacity': 'seatingCapacity',
        'vehicle_gvw': 'gvw',
        'fuel': 'fuel',
        'vehicle_type': 'CATEGORY',
        'vehicle_type_code': 'VEHICLE_TYPE_CODE',
        
    }
    df = df.rename(columns=rename_map)
    if '_id' not in df.columns:
        raise KeyError("Required column 'VEHICLE_CODE' not found in the new master file.")
    
    # --- Fuel standardization logic ---
    fuel_map = {
        'P': 'PETROL',
        'D': 'DIESEL',
        'C': 'CNG',
        'DH': 'DIESEL/HYBRID',
        'H': 'HYBRID',
        'PH': 'PETROL/HYBRID',
        'B': 'ELECTRIC',
        'L': 'LPG'

    }
    if 'fuel' in df.columns:
        df['fuel'] = df['fuel'].astype(str).str.upper().map(fuel_map).fillna(df['fuel'])


    keep_cols = [
        '_id', 'make', 'make_id','model','model_id','variant', 'variant_id','cc', 'fuel','seatingCapacity', 'gvw',  'vehicleType',
        'VEHICLE_TYPE_CODE',  'CATEGORY'
    ]
    for c in keep_cols:
        if c not in df.columns:
            df[c] = np.nan
    return df[keep_cols]

def load_current(current_path: str) -> pd.DataFrame:
    df = pd.read_csv(current_path, dtype=str, sep=",", engine="python", on_bad_lines="skip", encoding="latin1")
    if "_id" not in df.columns:
        raise KeyError("Current master is missing the '_id' column.")

    keep_cols = [
        '_id', 'make', 'make_id','model','model_id','variant', 'variant_id','cc', 'fuel','seatingCapacity', 'gvw',  'vehicleType',
        'VEHICLE_TYPE_CODE',  'CATEGORY'
    ]
    for c in keep_cols:
        if c not in df.columns:
            df[c] = np.nan
    return df[keep_cols]

def to_int_cols(df: pd.DataFrame, cols: list):
    for c in cols:
        df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0).astype(int)
    return df

def make_mismatch_df(merged: pd.DataFrame, col_old: str, col_new: str):
    mask = merged[col_old] != merged[col_new]
    df = merged.loc[mask, ['_id', 'make_old', 'model_old', 'variant_old', col_old, col_new]].copy()
    return df.rename(columns={'make_old': 'make', 'model_old': 'model', 'variant_old': 'variant'})

def apply_vehicle_rules(df: pd.DataFrame) -> pd.DataFrame:
    """Applies rules for specific vehicle types."""
    df['CATEGORY'] = df['CATEGORY'].fillna('')  # Ensure column is string-like
    df['vehicleType'] = df['vehicleType'].astype(object) # Prevent future warning on dtype
    # --- Rule for private cars ---
    private_car_mask = (df['VEHICLE_TYPE_CODE'] == '22') & (df['CATEGORY'].str.lower() == 'private car')
    df.loc[private_car_mask, 'gvw'] = 0
    df.loc[private_car_mask, 'vehicleType'] = ''

    # --- Rule for two wheelers ---
    two_wheeler_mask = (df['VEHICLE_TYPE_CODE'] == '21') & (df['CATEGORY'].str.lower() == 'two wheeler')
    df.loc[two_wheeler_mask, 'gvw'] = 0
    df.loc[two_wheeler_mask, 'vehicleType'] = ''

    # --- Rule for TWT ---
    twt_mask = (df['VEHICLE_TYPE_CODE'] == '31') & (df['CATEGORY'].str.lower() == 'passenger carrying - 2 wheeler')
    df.loc[twt_mask, 'gvw'] = 0
    df.loc[twt_mask, 'vehicleType'] = 'TWT'
    
    # --- rule for miscellaneous vehicles ---
    misc_mask = (df['VEHICLE_TYPE_CODE'] == '34') & (df['CATEGORY'].str.lower() == 'miscellaneous & special types of vehicles')
    df.loc[misc_mask, 'gvw'] = 2
    df.loc[misc_mask, 'vehicleType'] = 'MISC'

    misc_mask = (df['VEHICLE_TYPE_CODE'] == '35') & (df['CATEGORY'].str.lower() == 'tractor')
    df.loc[misc_mask, 'gvw'] = 2
    df.loc[misc_mask, 'vehicleType'] = 'MISC'

    # --- Rule for taxi class vehicles ---
    taxi_vehicle_type_codes = ['27', '29', '41']
    taxi_categories = [
        'goods carrying - public carrier',
        'other than school buses: passenger carrying - 4 wh & cc> 6',
        'passenger carrying - 4 wheel & carrying capacity <= 6',
        'school buses: passenger carrying-4 wh & cc>6'
    ]
    taxi_mask = (df['VEHICLE_TYPE_CODE'].isin(taxi_vehicle_type_codes)) & (df['CATEGORY'].str.lower().isin(taxi_categories))
    df.loc[taxi_mask, 'gvw'] = 0
    df.loc[taxi_mask, 'vehicleType'] = 'T'

    # --- Rule for quadricycle vehicles ---
    quadricycle_mask = (df['VEHICLE_TYPE_CODE'] == '44') & (df['CATEGORY'].str.lower() == 'quadricycle passenger carrying-4 wheel, cc <500 & carrying capacity <= 6')
    df.loc[quadricycle_mask, 'gvw'] = 0
    df.loc[quadricycle_mask, 'vehicleType'] = 'T'

    # --- Rule for three-wheeler class vehicles ---
    three_wheeler_vehicle_type_codes = ['28', '30', '38']
    three_wheeler_categories = [
        'e rickshaw - passenger carrying - 3 wheel & carrying capacity <= 6',
        'passenger carrying - 3 wh & carrying capacity bet 7&17',
        'passenger carrying - 3 wheel & carrying capacity <= 6'
    ]
    three_wheeler_mask = (df['VEHICLE_TYPE_CODE'].isin(three_wheeler_vehicle_type_codes)) & (df['CATEGORY'].str.lower().isin(three_wheeler_categories))
    df.loc[three_wheeler_mask, 'gvw'] = 1
    df.loc[three_wheeler_mask, 'vehicleType'] = ''

    #--- Additional rules can be added here as needed ---

    return df


def main():
    try:
        current = load_current(CURRENT_MASTER)
        new = load_and_normalize_new(NEW_MASTER)
    except (FileNotFoundError, KeyError) as e:
        print(f"Error during data loading: {e}")
        return
        
    current = to_int_cols(current, ['cc', 'gvw', 'seatingCapacity'])
    new = to_int_cols(new, ['cc', 'gvw', 'seatingCapacity'])
    
    # --- Deduplicate before processing, keeping the latest/newest entries ---
    current = current.drop_duplicates(subset=['_id'], keep='last')
    new = new.drop_duplicates(subset=['_id'], keep='last')
    
    new = apply_vehicle_rules(new)
    
    print(f"len of  current master : {len(current)}")
    print(f"len of  new master : {len(new)}")
    
    new_only = new[~new['_id'].isin(current['_id'])].copy()
    deleted_rows = current[~current['_id'].isin(new['_id'])].copy()
    
    print("New data in new master count:", len(new_only))
    print("Deleted data from current master count:", len(deleted_rows))
    
    merged = pd.merge(current.add_suffix('_old'), new.add_suffix('_new'),
                      left_on='_id_old', right_on='_id_new', how='inner')
    if not merged.empty:
        merged['_id'] = merged['_id_old']
    print("Merged records (common _id):", len(merged))
    
    mismatch_reports = {}
    mismatch_reports['cc'] = make_mismatch_df(merged, 'cc_old', 'cc_new')
    mismatch_reports['fuel'] = make_mismatch_df(merged, 'fuel_old', 'fuel_new')
    mismatch_reports['seatingCapacity'] = make_mismatch_df(merged, 'seatingCapacity_old', 'seatingCapacity_new')
    mismatch_reports['vehicleType'] = make_mismatch_df(merged, 'vehicleType_old', 'vehicleType_new')
    mismatch_reports['make_id'] = make_mismatch_df(merged, 'make_id_old', 'make_id_new')
    mismatch_reports['model_id'] = make_mismatch_df(merged, 'model_id_old', 'model_id_new')
    mismatch_reports['variant_id'] = make_mismatch_df(merged, 'variant_id_old', 'variant_id_new')
    mismatch_reports['VEHICLE_TYPE_CODE'] = make_mismatch_df(merged, 'VEHICLE_TYPE_CODE_old', 'VEHICLE_TYPE_CODE_new')

    gvw_changed_mask = merged['gvw_old'] != merged['gvw_new']
    gvw_update_mask = gvw_changed_mask & (merged['gvw_new'] >= 3)
    if not merged.empty:
        mismatch_reports['gvw_update'] = merged.loc[gvw_update_mask,
                                                    ['_id', 'make_old', 'model_old',
                                                     'variant_old', 'gvw_old', 'gvw_new']].copy()
    else:
        mismatch_reports['gvw_update'] = pd.DataFrame()
    print("Mismatch counts:", {k: len(v) for k, v in mismatch_reports.items()})

    final_cols = [
        '_id', 'make', 'make_id','model','model_id','variant', 'variant_id','cc', 'fuel','seatingCapacity', 'gvw',  'vehicleType',
        'VEHICLE_TYPE_CODE',  'CATEGORY'
    ]

    if not merged.empty:
        corrected_old = merged.copy()
        corrected_old['cc'] = corrected_old['cc_new']
        corrected_old['fuel'] = corrected_old['fuel_new']
        corrected_old['seatingCapacity'] = corrected_old['seatingCapacity_new']
        corrected_old['gvw'] = corrected_old.apply(
            lambda r: r['gvw_new'] if int(r['gvw_new']) >= 3 else int(r['gvw_old']), axis=1)
        corrected_old['vehicleType'] = corrected_old['vehicleType_old']
        corrected_old['VEHICLE_TYPE_CODE'] = corrected_old['VEHICLE_TYPE_CODE_new']
        corrected_old['make_id'] = corrected_old['make_id_new']
        corrected_old['model_id'] = corrected_old['model_id_new']
        corrected_old['variant_id'] = corrected_old['variant_id_new']
        corrected_old['CATEGORY'] = corrected_old['CATEGORY_new']
        
        corrected_old_final = corrected_old.rename(columns={
            'make_old': 'make', 'model_old': 'model', 'variant_old': 'variant'
        })
    else:
        corrected_old_final = pd.DataFrame(columns=final_cols)

    final_clean_data = pd.concat(
        [corrected_old_final[final_cols], new_only[final_cols]],
        ignore_index=True
    )
    print("Final Clean Data Count:", len(final_clean_data))


    # --- Handle Duplicates ---
    duplicate_mask = final_clean_data.duplicated(subset=['_id'], keep=False)
    duplicate_rows = final_clean_data[duplicate_mask].sort_values(by='_id')
    final_clean_data = final_clean_data.drop_duplicates(subset=['_id'], keep='first')
    print("Duplicate Rows Found:", len(duplicate_rows))
    print("Final Data Count After Removing Duplicates:", len(final_clean_data))
    
    final_clean_data.to_csv(FINAL_CSV, index=False)
    print(f"Final clean data exported to '{FINAL_CSV}'")
    
    with pd.ExcelWriter(REPORT_XLSX, engine='openpyxl') as writer:
        new_only.to_excel(writer, sheet_name='new_rows', index=False)
        deleted_rows.to_excel(writer, sheet_name='deleted_rows', index=False)
        duplicate_rows.to_excel(writer, sheet_name='duplicate_rows', index=False)
        for report_name, report_df in mismatch_reports.items():
            report_df.to_excel(writer, sheet_name=f'mismatch_{report_name}', index=False)
        merged.to_excel(writer, sheet_name='merged_raw', index=False)
        # final_clean_data.to_excel(writer, sheet_name='final_clean_data', index=False)
    print(f"Excel diff report written to '{REPORT_XLSX}'")

if __name__ == "__main__":
    main()