import pandas as pd
import re

def clean_illegal_chars(val):
    if isinstance(val, str):
        # Regex to remove ASCII control characters
        return re.sub(r'[\x00-\x1F\x7F]', '', val)
    return val

def highlight_mismatches(row, cols_to_check):
    """Highlights cells that have different values between their _old and _new versions."""
    style = [''] * len(row)
    for col in cols_to_check:
        old_col = f'{col}_old'
        new_col = f'{col}_new'
        if old_col in row.index and new_col in row.index and row[old_col] != row[new_col]:
            old_idx = row.index.get_loc(old_col)
            new_idx = row.index.get_loc(new_col)
            style[old_idx] = 'background-color: red'
            style[new_idx] = 'background-color: red'
    return style

def run_comparison(current_master_path, new_master_path, report_excel_path, final_csv_path):
    """
    Compares current and new master files, generates a consolidated report with highlighting, 
    and creates a clean final master file.
    """
    try:
        print("Loading data...")
        current_master = pd.read_csv(current_master_path)
        new_master = pd.read_excel(new_master_path)

        print("Cleaning data...")
        current_master.dropna(subset=['_id'], inplace=True)
        new_master.dropna(subset=['NUM_MODEL_VARIANT_CODE'], inplace=True)
        current_master.drop_duplicates(subset=["_id"], keep="first", inplace=True)
        new_master.drop_duplicates(subset=["NUM_MODEL_VARIANT_CODE"], keep="first", inplace=True)

        print("Mapping columns for new master...")
        try:
            new_rows_filtered = pd.DataFrame({
                '_id': new_master['NUM_MODEL_VARIANT_CODE'], 'make': new_master['TXT_MANUFACTURER'],
                'model': new_master['TXT_MODEL'], 'variant': new_master['TXT_MODEL_VARIANT'],
                'cc': new_master['NUM_CUBIC_CAPACITY'], 'fuel': new_master['TXT_FUEL_TYPE'],
                'seatingCapacity': new_master['NUM_SEATING_CAPACITY'], 'gvw': new_master['NUM_GROSS_VEHICLE_WEIGHT'],
                'make_id': new_master['NUM_MANUFACTURE_CD'], 'model_id': new_master['NUM_MODEL_CODE'],
                'classCode': new_master['NUM_VEHICLE_CLASS'], 'productType': new_master['PRODUCT_NAME'],
                "noOfWheels": new_master['NUM_NO_OF_WHEELS']
            })
        except KeyError as e:
            print(f"Error: A required column was not found in new_master.xlsx: {e}")
            return
        new_rows_filtered['_id'] = new_rows_filtered['_id'].astype(str)
        current_master['_id'] = current_master['_id'].astype(str)

        print("Identifying new, deleted, and common records...")
        new_only = new_rows_filtered[~new_rows_filtered["_id"].isin(current_master["_id"])].copy()
        deleted_rows = current_master[~current_master["_id"].isin(new_rows_filtered["_id"])].copy()
        merged_df = current_master.merge(new_rows_filtered, on="_id", how="inner", suffixes=('_old', '_new'))

        print("Applying update logic for the final CSV...")
        final_master_base = merged_df.copy()
        
        for col in ["cc", "fuel", "seatingCapacity"]:
            final_master_base[col] = final_master_base.apply(lambda row: row[f"{col}_new"] if pd.notna(row[f"{col}_new"]) and row[f"{col}_old"] != row[f"{col}_new"] else row[f"{col}_old"], axis=1)
        
        final_master_base["gvw"] = final_master_base.apply(lambda row: row["gvw_new"] if pd.notna(row["gvw_new"]) and pd.notna(row["gvw_old"]) and float(str(row["gvw_old"]).replace(',','').strip() or 0) > 3 and row["gvw_old"] != row["gvw_new"] else row["gvw_old"], axis=1)

        for col in ["make", "model", "variant", "make_id", "model_id"]:
             final_master_base[col] = final_master_base[f'{col}_old']

        # Note: classCode, productType, and noOfWheels are carried over from the merge without action.

        print("Constructing the final master dataframe...")
        final_columns = ["_id", "make", "model", "variant", "cc", "fuel", "seatingCapacity", "gvw", "make_id", "model_id", "classCode", "productType", "noOfWheels"]
        final_master = final_master_base[final_columns].copy()
        final_master = pd.concat([final_master, new_only], ignore_index=True)

        final_master = final_master.merge(current_master[["_id", "vehicleType"]], on="_id", how="left")
        
        final_column_order = [
            '_id', 'make', 'model', 'variant', 'cc', 'fuel', 
            'seatingCapacity', 'gvw', 'make_id', 'model_id', 'vehicleType',
            'classCode', 'productType', 'noOfWheels'
        ]
        final_master = final_master[final_column_order]

        print("Saving final CSV and Excel report...")
        final_master = final_master.map(clean_illegal_chars)
        new_only = new_only.map(clean_illegal_chars)
        deleted_rows = deleted_rows.map(clean_illegal_chars)

        final_master.to_csv(final_csv_path, index=False)
        
        cols_to_check_report = [ 'make', 'model', 'variant','cc', 'fuel', 'gvw', 'seatingCapacity']
        report_cols = ['_id'] + [f'{col}_{s}' for col in cols_to_check_report for s in ['old', 'new']]
        mismatch_report_df = merged_df[report_cols]

        if not mismatch_report_df.empty:
            mismatch_report_df = mismatch_report_df.map(clean_illegal_chars)
            styled_mismatches = mismatch_report_df.style.apply(highlight_mismatches, cols_to_check=cols_to_check_report, axis=1)

        with pd.ExcelWriter(report_excel_path, engine='openpyxl') as writer:
            new_only.to_excel(writer, sheet_name='new_rows', index=False)
            deleted_rows.to_excel(writer, sheet_name='deleted_rows', index=False)
            if not mismatch_report_df.empty:
                styled_mismatches.to_excel(writer, sheet_name='mismatches', index=False)
        
        print(f"Final CSV saved to: {final_csv_path}")
        print(f"Report saved to: {report_excel_path}")

        expected_len = len(current_master) - len(deleted_rows) + len(new_only)
        print("\n--- Final Counts ---")
        print("Final Master Records:", len(final_master))
        print("Expected Final Records:", expected_len)
        print("\nScript finished successfully.")

    except FileNotFoundError as e:
        print(f"Error: File not found - {e}. Please check file paths.")
    except Exception as e:
        print(f"An error occurred: {e}")

if __name__ == '__main__':
    CURRENT_MASTER = r'C:\Users\Mansi\Downloads\61555d800552cf001eb05165 - 61555d800552cf001eb05165.csv (4).csv'
    NEW_MASTER = r'C:\Users\Mansi\Downloads\Tagic  BRE Master.xlsx'
    FINAL_CSV = 'clean_tata_aig_master_17th_Nov.csv'
    REPORT_EXCEL = 'tata_aig_comparison_report_17th_Nov.xlsx'

    run_comparison(CURRENT_MASTER, NEW_MASTER, REPORT_EXCEL, FINAL_CSV)
