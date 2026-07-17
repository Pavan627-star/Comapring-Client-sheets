import pandas as pd
import numpy as np

NEW_MASTER_FILE = r"C:\Users\Mansi\Downloads\SIBL_14_JUL_2026_MMV.csv"
CURRENT_MASTER_FILE = r"C:\Users\Mansi\Downloads\65cc848f99ff97002923cbc0 - 65cc848f99ff97002923cbc0.csv.csv"

def main():
    new_master = pd.read_csv(NEW_MASTER_FILE)
    current_master = pd.read_csv(CURRENT_MASTER_FILE)

    print('Rows in New Master:', len(new_master))
    print('Rows in Current Master:', len(current_master))

    column_mapping = {
        'InternalCode': '_id',
        'MakeName': 'make',
        'ModelName': 'model',
        'VariantName': 'variant',
        'fuel_type': 'fuel',
        'CC': 'cc',
        'SeatingCapacity': 'seatingCapacity',
        'Gross Vehicle Weight': 'gvw',
        'No Of Wheels': 'NO_OF_WHEELS',
        'VehicleType': 'vehicleType'
    }

    new_master = new_master.rename(columns=column_mapping)

    required_cols = list(column_mapping.values())
    new_master = new_master[required_cols]

    print('Columns aligned successfully')

    # --- APPLY REQUESTED STANDARDIZATION ON NEW MASTER ---

    # 1. Convert specific columns to numeric data type
    numeric_cols = ['cc', 'seatingCapacity', 'No Of Wheels', 'gvw']
    for col in numeric_cols:
        new_master[col] = pd.to_numeric(new_master[col], errors='coerce')
        current_master[col] = pd.to_numeric(current_master[col], errors='coerce')

    # 2. Standardization on the 'fuel' column
    # If fuel in new_master is battery -> electric, hyebrid -> hybrid
    new_master['fuel'] = new_master['fuel'].apply(
        lambda x: 'electric' if str(x).strip().lower() == 'battery' 
                  else ('hybrid' if str(x).strip().lower() == 'hyebrid' else x)
    )

    # 3. Standardization for vehicleType and gvw
    # if vehicleType is MSD -> vehicleType = "M" and gvw = 2
    msd_mask = new_master['vehicleType'].astype(str).str.strip().str.upper() == 'MSD'
    new_master.loc[msd_mask, 'vehicleType'] = 'M'
    new_master.loc[msd_mask, 'gvw'] = 2

    # if vehicleType is gcv -> vehicleType = "" and gvw as it is
    gcv_mask = new_master['vehicleType'].astype(str).str.strip().str.lower() == 'gcv'
    new_master.loc[gcv_mask, 'vehicleType'] = ''

    # if vehicleType is tlr -> vehicleType = "" and gvw as it is
    tlr_mask = new_master['vehicleType'].astype(str).str.strip().str.lower() == 'tlr'
    new_master.loc[tlr_mask, 'vehicleType'] = ''

    # if vehicleType is 2W -> vehicleType = "" and gvw as 0
    mask_2W = new_master['vehicleType'].astype(str).str.strip() == '2W'
    new_master.loc[mask_2W, 'vehicleType'] = ''
    new_master.loc[mask_2W, 'gvw'] = 0

    # if vehicleType is 4W -> vehicleType = "" and gvw as 0
    mask_4W = new_master['vehicleType'].astype(str).str.strip() == '4W'
    new_master.loc[mask_4W, 'vehicleType'] = ''
    new_master.loc[mask_4W, 'gvw'] = 0

    # if vehicleType is PCV -> derive vehicleType and gvw from No Of Wheels
    pcv_mask = new_master['vehicleType'].astype(str).str.strip().str.upper() == 'PCV'

    # PCV with 3 wheels -> vehicleType = "" and gvw = 1
    pcv_3w = pcv_mask & (new_master['No Of Wheels'] == 3)
    new_master.loc[pcv_3w, 'vehicleType'] = ''
    new_master.loc[pcv_3w, 'gvw'] = 1

    # PCV with 2 wheels -> vehicleType = "TWT" and gvw = 0
    pcv_2w = pcv_mask & (new_master['No Of Wheels'] == 2)
    new_master.loc[pcv_2w, 'vehicleType'] = 'TWT'
    new_master.loc[pcv_2w, 'gvw'] = 0

    # PCV with 4 or more wheels -> vehicleType = "T" and gvw = 0
    pcv_4w = pcv_mask & (new_master['No Of Wheels'] >= 4)
    new_master.loc[pcv_4w, 'vehicleType'] = 'T'
    new_master.loc[pcv_4w, 'gvw'] = 0


    # -------- END STANDARDIZATION --------

    # Detect Added and Deleted Records
    new_ids = set(new_master['_id'])
    current_ids = set(current_master['_id'])

    added_ids = new_ids - current_ids
    deleted_ids = current_ids - new_ids

    added_rows = new_master[new_master['_id'].isin(added_ids)]
    deleted_rows = current_master[current_master['_id'].isin(deleted_ids)]

    print('Added rows:', len(added_rows))
    print('Deleted rows:', len(deleted_rows))

    # Compare Existing IDs
    common_ids = new_ids.intersection(current_ids)

    new_common = new_master[new_master['_id'].isin(common_ids)]
    current_common = current_master[current_master['_id'].isin(common_ids)]

    merged = current_common.merge(new_common, on='_id', suffixes=('_old','_new'))

    # Column Difference Report
    compare_cols = ['make','model','variant','fuel','cc','seatingCapacity','gvw','No Of Wheels','vehicleType']

    diff_list = []

    for col in compare_cols:
        mask = merged[f'{col}_old'] != merged[f'{col}_new']
        temp = merged.loc[mask, ['_id', f'{col}_old', f'{col}_new']]
        temp['column_name'] = col
        diff_list.append(temp)

    difference_report = pd.concat(diff_list) if diff_list else pd.DataFrame()

    print('Total column differences:', len(difference_report))

    # Full Mismatch Report (Row Level)
    mismatch_rows = []

    for col in compare_cols:
        mask = merged[f'{col}_old'] != merged[f'{col}_new']
        mismatch_rows.append(mask)

    row_mismatch_mask = pd.concat(mismatch_rows, axis=1).any(axis=1)

    mismatch_report = merged.loc[row_mismatch_mask]

    print('Rows with any mismatch:', len(mismatch_report))

    # Create Updated Master
    # remove deleted ids
    updated_master = current_master[~current_master['_id'].isin(deleted_ids)]

    # remove rows that will be updated
    updated_master = updated_master[~updated_master['_id'].isin(common_ids)]

    # add latest rows
    updated_master = pd.concat([updated_master, new_common, added_rows], ignore_index=True)

    # Ensure numeric types in final updated master for specified columns
    for col in numeric_cols:
        if col in updated_master.columns:
            updated_master[col] = pd.to_numeric(updated_master[col], errors='coerce')

    print('Final updated master rows:', len(updated_master))

    # Save Reports
    added_rows.to_csv('added_rows_17th_July.csv', index=False)
    deleted_rows.to_csv('deleted_rows_17th_July.csv', index=False)
    difference_report.to_csv('column_difference_report_17th_July.csv', index=False)
    mismatch_report.to_csv('full_mismatch_report_17th_July.csv', index=False)
    updated_master.to_csv('FINAL_updated_master_17th_July.csv', index=False)

    print('All reports saved successfully')

if __name__ == "__main__":
    main()
