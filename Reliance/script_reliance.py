import pandas as pd
import os
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# --- CONFIGURATION ---

# This dictionary defines the input files and their specific column mappings.
# Add or remove entries as needed.
# 'id_col' is the name of the column to be used as the unique identifier ('_id').
# 'sub_category_col' is the column to be used for 'vehicleSubCategory'.
NEW_MASTER_FILES_CONFIG = {
    'misc_d': {
        'path': 'MISC D MASTER_01122025.xlsx',
        'id_col': 'Model_ID_PK',
        'sub_category_col': 'Vehicle_Segment_Name',
    },
    'cv': {
        'path': 'CV MASTER_01122025_1.xlsx',
        'id_col': 'Model_ID_PK/ variant_id',
        'sub_category_col': None, # No sub-category in this file
    },
    'pvt_car': {
        'path': '4W 2W MASTER_01122025 1.xlsx',
        'id_col': 'Model_ID_PK/ variant_id',
        'sub_category_col': None,
    }
    # 'pcv_tw': {
    #     'path': 'PCV TW MMV Master.xlsx',
    #     'id_col': 'Model_ID_PK',
    #     'sub_category_col': None,
    # },
}

CURRENT_MASTER_FILE = 'current master reliance.csv'
FINAL_MASTER_OUTPUT = 'final_updated_reliance_master.csv'
HIGHLIGHTED_OUTPUT_FILE = 'reliance_comparison_highlighted.xlsx'


# --- MAIN SCRIPT ---

def process_master_files():
    """
    Main function to process all configured master files, update the main master,
    and generate a highlighted comparison report.
    """

    if not os.path.exists(CURRENT_MASTER_FILE):
        print(f"Error: Current master file not found at '{CURRENT_MASTER_FILE}'")
        return

    current_master = pd.read_csv(CURRENT_MASTER_FILE)
    print(f"Loaded current master with {len(current_master)} records.")

    all_new_rows = []

    for key, config in NEW_MASTER_FILES_CONFIG.items():
        file_path = config['path']
        if not os.path.exists(file_path):
            print(f"Warning: File not found for '{key}': {file_path}. Skipping.")
            continue

        print(f"\nProcessing '{key}' file: {file_path}")
        new_master_df = pd.read_excel(file_path)

        # --- Column Mapping and Filtering ---
        new_rows_filtered = pd.DataFrame({
            '_id': new_master_df[config['id_col']],
            'make': new_master_df.get('Make_Name'),
            'make_id': new_master_df.get('Make_ID_FK', new_master_df.get('Make_ID_PK')),
            'model': new_master_df.get('Model_Name'),
            'model_id': new_master_df.get('Model_Tac_Code'),
            'variant': new_master_df.get('Variance'),
            'fuel': new_master_df.get('Operated_By'),
            'cc': new_master_df.get('CC'),
            'gvw': new_master_df.get('Gross_Weight'),
            'seatingCapacity': new_master_df.get('Seating_Capacity'),
            'min_seatingCapacity': new_master_df.get('Min_Seating_Capacity'),
            'max_seatingCapacity': new_master_df.get('Max_Seating_Capacity'),
            'vehicleType': new_master_df.get('Veh_Type_Name'),
            'vehicleSubCategory': new_master_df.get(config['sub_category_col']) if config['sub_category_col'] else None,
        })
        all_new_rows.append(new_rows_filtered)

    if not all_new_rows:
        print("No new master files were processed. Exiting.")
        return

    # --- Combine all new rows and remove duplicates ---
    combined_new_rows = pd.concat(all_new_rows, ignore_index=True).drop_duplicates(subset=['_id'])
    print(f"\nCombined all new master files into {len(combined_new_rows)} unique records.")

    # --- Merge and Update ---
    merged_update = pd.merge(
        current_master,
        combined_new_rows,
        on="_id",
        how="outer",
        suffixes=("_old", "_new")
    )

    # --- Update Logic ---
    for col in ['cc', 'gvw', 'seatingCapacity', 'min_seatingCapacity', 'max_seatingCapacity', 'fuel', 'make', 'make_id', 'model', 'model_id', 'variant']:
        merged_update[col] = merged_update.apply(
            lambda row: row[f'{col}_new'] if pd.notna(row[f'{col}_new']) else row[f'{col}_old'],
            axis=1
        )

    # Special GVW logic
    merged_update["gvw"] = merged_update.apply(
        lambda r: (
            r.get("gvw_new")
            if pd.notna(r.get("gvw_new")) and pd.notna(r.get("gvw_old")) and float(r.get("gvw_old", 0)) > 3 and r.get("gvw_old") != r.get("gvw_new")
            else r.get("gvw_old")
        ),
        axis=1
    )

    merged_update["is_new"] = merged_update["make_old"].isna()
    for col in ["vehicleType", "vehicleSubCategory"]:
        merged_update[col] = merged_update.apply(
            lambda r: r[f"{col}_new"] if r["is_new"] else r[f"{col}_old"],
            axis=1
        )

    # --- Final Cleanup ---
    final_cols = [
        '_id', 'make', 'make_id', 'model', 'model_id', 'variant', 'fuel', 'cc',
        'gvw', 'seatingCapacity', 'min_seatingCapacity', 'max_seatingCapacity',
        'vehicleType', 'vehicleSubCategory'
    ]
    final_master = merged_update[final_cols].drop_duplicates("_id", keep="first").reset_index(drop=True)

    # Vehicle Type transformation
    final_master.loc[final_master["vehicleType"].str.upper() == "GCV", "vehicleType"] = ""
    final_master.loc[final_master["vehicleType"].str.strip() == "Misc-D", "vehicleType"] = "M"
    final_master.loc[final_master["vehicleType"].str.strip() == "Pvt. Car", "vehicleType"] = ""
    final_master.loc[final_master["vehicleType"].str.strip() == "PCV", "vehicleType"] = "T"
    final_master.loc[final_master["vehicleType"].str.strip() == "Two-Wheeler", "vehicleType"] = ""


    # --- Save final master file ---
    final_master.to_csv(FINAL_MASTER_OUTPUT, index=False)
    print(f"\nSaved final updated master file to '{FINAL_MASTER_OUTPUT}' with {len(final_master)} records.")

    # --- Generate Highlighted Excel Report ---
    generate_highlighted_report(merged_update, final_cols)


def generate_highlighted_report(merged_df, base_cols):
    """
    Generates an Excel report highlighting new and modified records.
    """
    print(f"Generating highlighted comparison report to '{HIGHLIGHTED_OUTPUT_FILE}'...")
    
    # Prepare dataframe for excel output
    excel_df_rows = []
    for _, r in merged_df.iterrows():
        row = {}
        for c in base_cols:
            row[f'{c}_old'] = r.get(f'{c}_old')
            row[f'{c}_new'] = r.get(f'{c}_new')
        excel_df_rows.append(row)
    
    excel_df = pd.DataFrame(excel_df_rows)

    with pd.ExcelWriter(HIGHLIGHTED_OUTPUT_FILE, engine='openpyxl') as writer:
        excel_df.to_excel(writer, sheet_name='Comparison', index=False)

        # Load workbook and worksheet to apply formatting
        workbook  = writer.book
        worksheet = writer.sheets['Comparison']
        
        # Define fill colors
        new_row_fill = PatternFill(start_color="FFC0CB", end_color="FFC0CB", fill_type="solid") # Pink
        mismatch_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid") # Yellow

        header = [cell.value for cell in worksheet[1]]

        for i, row in merged_df.iterrows():
            excel_row_idx = i + 2 # Excel is 1-based, plus header

            if row['is_new']:
                for col_idx in range(1, len(header) + 1):
                    worksheet.cell(row=excel_row_idx, column=col_idx).fill = new_row_fill
            else:
                for col_name in base_cols:
                    if col_name == '_id': continue
                    old_val = row.get(f'{col_name}_old')
                    new_val = row.get(f'{col_name}_new')
                    if pd.notna(old_val) and pd.notna(new_val) and str(old_val) != str(new_val):
                        try:
                            old_col_idx = header.index(f'{col_name}_old') + 1
                            new_col_idx = header.index(f'{col_name}_new') + 1
                            worksheet.cell(row=excel_row_idx, column=old_col_idx).fill = mismatch_fill
                            worksheet.cell(row=excel_row_idx, column=new_col_idx).fill = mismatch_fill
                        except ValueError:
                            # Column might not be in the final excel sheet
                            pass
                            
    print("Highlighted report saved successfully.")


if __name__ == '__main__':
    # Note: This script requires 'pandas' and 'openpyxl'.
    # You can install them with: pip install pandas openpyxl
    process_master_files()