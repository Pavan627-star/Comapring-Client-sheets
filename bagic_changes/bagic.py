import pandas as pd
from pathlib import Path
import numpy as np

CURRENT_MASTER ="C:\\Users\\Mansi\\Downloads\\667e699cf1a7070028e036d9 - 667e699cf1a7070028e036d9.csv.csv"
NEW_MASTER = "C:\\Users\\Mansi\\Downloads\\zoop_data(Sheet 1) (1).csv"
REPORT_XLSX = "diff_report_bagic_15th_Sep.xlsx"
# FINAL_CSV = "final_bagic_clean_data.csv"
FINAL_CSV = "final_bagic_clean_data_15th_Sep.csv"

def clean_text_cells(df: pd.DataFrame) -> pd.DataFrame:
    """Strip Unicode replacement characters (U+FFFD, shown as '�') left behind
    by upstream encoding corruption, and trim surrounding whitespace. These
    characters are unrecoverable garbage in the source data, so we remove them.
    Called right after read_csv(dtype=str), so every column is string-typed;
    NaN values are preserved by the .str accessor."""
    for c in df.columns:
        df[c] = df[c].str.replace('�', '', regex=False).str.strip()
    return df

def load_and_normalize_new(new_path: str) -> pd.DataFrame:
    df = pd.read_csv(new_path, dtype=str, sep=",", engine="python",
                     on_bad_lines="skip", encoding="utf-8", encoding_errors="replace")
    df = clean_text_cells(df)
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
        'vehicle_type': 'vehicleType',
        'vehicle_type_code': 'VEHICLE_TYPE_CODE',
    }
    df = df.rename(columns=rename_map)
    if '_id' not in df.columns:
        raise KeyError("Required column 'VEHICLE_CODE' not found in the new master file.")

    # Preserve the raw vehicle type from the new master as a separate column.
    # (A rename can't copy one source column into two, so we copy it here.)
    if 'vehicleType' in df.columns:
        df['vehicle_type'] = df['vehicleType']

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
        'VEHICLE_TYPE_CODE',"vehicle_type"
    ]
    for c in keep_cols:
        if c not in df.columns:
            df[c] = np.nan
    return df[keep_cols]

def load_current(current_path: str) -> pd.DataFrame:
    df = pd.read_csv(current_path, dtype=str, sep=",", engine="python",
                     on_bad_lines="skip", encoding="utf-8", encoding_errors="replace")
    df = clean_text_cells(df)
    if "_id" not in df.columns:
        raise KeyError("Current master is missing the '_id' column.")

    keep_cols = [
        '_id', 'make', 'make_id','model','model_id','variant', 'variant_id','cc', 'fuel','seatingCapacity', 'gvw',  'vehicleType',
        'VEHICLE_TYPE_CODE','vehicle_type'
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

def norm_category(value) -> str:
    """Normalize a raw vehicle-type category for matching: lowercase, with
    surrounding and repeated internal whitespace collapsed to single spaces.
    The insurer's categories are not spaced consistently, so exact-string
    matching against hand-typed literals silently misses rows."""
    if pd.isna(value):
        return ''
    return ' '.join(str(value).lower().split())

def apply_vehicle_rules(df: pd.DataFrame) -> pd.DataFrame:
    """Applies rules for specific vehicle types.

    Matching is driven by the *raw* category in `input_vehicleType` (not
    `vehicleType`), so this can be re-applied to any dataframe — including the
    final merged output where `vehicleType` may already hold a rule result
    (T/M/TWT/blank) that would no longer match a category name."""

    source = df['vehicle_type'] if 'vehicle_type' in df.columns else df['vehicleType']
    df['vehicle_type'] = source.fillna('')  # raw category, string-like
    df['vehicleType'] = df['vehicleType'].astype(object) # Prevent future warning on dtype
    # --- Rule for private cars ---
    private_car_mask = (df['VEHICLE_TYPE_CODE'] == '22') & (df['vehicle_type'].str.lower() == 'private car')
    df.loc[private_car_mask, 'gvw'] = 0
    df.loc[private_car_mask, 'vehicleType'] = ''

    # --- Rule for two wheelers ---
    two_wheeler_mask = (df['VEHICLE_TYPE_CODE'] == '21') & (df['vehicle_type'].str.lower() == 'two wheeler')
    df.loc[two_wheeler_mask, 'gvw'] = 0
    df.loc[two_wheeler_mask, 'vehicleType'] = ''

    #rule for goods carrying vehicles
    # Matched on a normalized form (lowercased, internal whitespace collapsed)
    # because the source categories carry inconsistent spacing - e.g.
    # 'Goods Carrying  - 3 Wheel - Public Carrier' has a double space.
    gcv_vehicle_type_codes = ['23', '24', '25','26','33','40','39']
    gcv_categories = [
        'Goods Carrying - Public Carrier',
        'Goods Carrying - Private Carrier',
        'Goods Carrying  - 3 Wheel - Public Carrier',
        'Goods Carrying  - 3 Wheel - Private Carrier',
        "Trailer (others)",
        'E Cart - Goods Carrying  - 3 Wheel - Private Carrier',
        "E Cart - Goods Carrying  - 3 Wheel - Public Carrier"
    ]
    gcv_categories_norm = {norm_category(c) for c in gcv_categories}
    gcv_mask = (df['VEHICLE_TYPE_CODE'].isin(gcv_vehicle_type_codes)) & (
        df['vehicle_type'].map(norm_category).isin(gcv_categories_norm))
    df.loc[gcv_mask, 'vehicleType'] = ''


    # --- Rule for TWT ---
    twt_mask = (df['VEHICLE_TYPE_CODE'] == '31') & (df['vehicle_type'].str.lower() == 'passenger carrying - 2 wheeler')
    df.loc[twt_mask, 'gvw'] = 0
    df.loc[twt_mask, 'vehicleType'] = 'TWT'
    
    # --- rule for miscellaneous vehicles ---
    misc_mask = (df['VEHICLE_TYPE_CODE'] == '34') & (df['vehicle_type'].str.lower() == 'miscellaneous & special types of vehicles')
    df.loc[misc_mask, 'gvw'] = 2
    df.loc[misc_mask, 'vehicleType'] = 'M'

    misc_mask = (df['VEHICLE_TYPE_CODE'] == '35') & (df['vehicle_type'].str.lower() == 'tractor')
    df.loc[misc_mask, 'gvw'] = 2
    df.loc[misc_mask, 'vehicleType'] = 'M'

    misc_mask = (df['VEHICLE_TYPE_CODE'] == '36') & (df['vehicle_type'].str.lower() == 'tractor goods carrying - public carrier')
    df.loc[misc_mask, 'gvw'] = 2
    df.loc[misc_mask, 'vehicleType'] = 'M'

    misc_mask = (df['VEHICLE_TYPE_CODE'] == '37') & (df['vehicle_type'].str.lower() == 'tractor goods carrying - private carrier')
    df.loc[misc_mask, 'gvw'] = 2
    df.loc[misc_mask, 'vehicleType'] = 'M'


    # --- Rule for taxi class vehicles ---
    taxi_vehicle_type_codes = ['27', '29', '41','44']
    taxi_categories = [
        # 'goods carrying - public carrier',
        'other than school buses: passenger carrying - 4 wh & cc> 6',
        'passenger carrying - 4 wheel & carrying capacity <= 6',
        'school buses: passenger carrying-4 wh & cc>6',
        'quadricycle passenger carrying-4 wheel, cc <500 & carrying capacity <= 6'
    ]
    taxi_mask = (df['VEHICLE_TYPE_CODE'].isin(taxi_vehicle_type_codes)) & (df['vehicle_type'].str.lower().isin(taxi_categories))
    df.loc[taxi_mask, 'gvw'] = 0
    df.loc[taxi_mask, 'vehicleType'] = 'T'

    # # --- Rule for quadricycle vehicles ---
    # quadricycle_mask = (df['VEHICLE_TYPE_CODE'] == '44') & (df['vehicle_type'].str.lower() == 'quadricycle passenger carrying-4 wheel, cc <500 & carrying capacity <= 6')
    # df.loc[quadricycle_mask, 'gvw'] = 0
    # df.loc[quadricycle_mask, 'vehicleType'] = 'T'

    # --- Rule for three-wheeler class vehicles ---
    three_wheeler_vehicle_type_codes = ['28', '30', '38']
    three_wheeler_categories = [
        'e rickshaw - passenger carrying - 3 wheel & carrying capacity <= 6',
        'passenger carrying - 3 wh & carrying capacity bet 7&17',
        'passenger carrying - 3 wheel & carrying capacity <= 6'
    ]
    three_wheeler_mask = (df['VEHICLE_TYPE_CODE'].isin(three_wheeler_vehicle_type_codes)) & (df['vehicle_type'].str.lower().isin(three_wheeler_categories))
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
        'VEHICLE_TYPE_CODE', 'vehicle_type'
    ]

    if not merged.empty:
        corrected_old = merged.copy()
        corrected_old['cc'] = corrected_old['cc_new']
        corrected_old['fuel'] = corrected_old['fuel_new']
        corrected_old['seatingCapacity'] = corrected_old['seatingCapacity_new']
        # Vehicle-type codes handled by apply_vehicle_rules(). For these, the
        # rule-applied new value (gvw 0/1/2, and vehicleType) is authoritative.
        RULE_CODES = {'21', '22', '27', '28', '29', '30', '31', '34', '35',
                      '36', '37', '38', '39', '40', '41', '44','23', '24', '25','26','33','40','39'}
        corrected_old['gvw'] = corrected_old.apply(
            lambda r: int(r['gvw_new'])
            if (r['VEHICLE_TYPE_CODE_new'] in RULE_CODES or int(r['gvw_new']) >= 3)
            else int(r['gvw_old']), axis=1)
        corrected_old['vehicleType'] = corrected_old['vehicleType_new']
        corrected_old['VEHICLE_TYPE_CODE'] = corrected_old['VEHICLE_TYPE_CODE_new']
        corrected_old['make_id'] = corrected_old['make_id_new']
        corrected_old['model_id'] = corrected_old['model_id_new']
        corrected_old['variant_id'] = corrected_old['variant_id_new']
        corrected_old['vehicle_type'] = corrected_old['vehicle_type_new']
        # corrected_old['input_vehicleType'] = corrected_old['input_vehicleType_new']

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

    # --- Apply gvw / vehicleType rules to ALL records ---
    # Runs over the full combined dataset (merged + new-only) so every row gets
    # consistent rule treatment, regardless of how its gvw/vehicleType was set
    # during the merge. Matching uses the raw input_vehicleType category.
    final_clean_data = apply_vehicle_rules(final_clean_data)
    final_clean_data = final_clean_data[final_cols]


    # --- Handle Duplicates ---
    duplicate_mask = final_clean_data.duplicated(subset=['_id'], keep=False)
    duplicate_rows = final_clean_data[duplicate_mask].sort_values(by='_id')
    final_clean_data = final_clean_data.drop_duplicates(subset=['_id'], keep='first')
    print("Duplicate Rows Found:", len(duplicate_rows))
    print("Final Data Count After Removing Duplicates:", len(final_clean_data))
    
    # Expose the raw vehicle_type category in the final master as 'input_VT'.
    final_clean_data = final_clean_data.rename(columns={'vehicle_type': 'input_VT'})
    final_clean_data.to_csv(FINAL_CSV, index=False, encoding="utf-8-sig")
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