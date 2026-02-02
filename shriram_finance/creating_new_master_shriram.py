import pandas as pd
import numpy as np
from pathlib import Path


#load master
NEW_MASTER = "C:\\Users\\Pavan\\Desktop\\Comparison client sheets\\shriram_finance\\new_master shriram fiannace.xlsx"
OUTPUT_CSV = "C:\\Users\\Pavan\\Desktop\\Comparison client sheets\\shriram_finance\\new_shriram_master_clean_data.csv"



def load_all_sheets(file_path: str) -> pd.DataFrame:
    """Reads all sheets from an Excel file and concatenates them."""
    xls = pd.ExcelFile(file_path)
    df = pd.concat([xls.parse(sheet_name) for sheet_name in xls.sheet_names], ignore_index=True)
    return df


def prepare_new_master_data(new_path: str) -> pd.DataFrame:
    """Loads, maps, and prepares the new master data from all Excel sheets
    using the user-defined logic.
    """
    new_master_raw = load_all_sheets(new_path)
    new_master_raw.columns = new_master_raw.columns.str.strip() # Clean column names

    # Remove duplicates based on VEHICLE_CODE before further processing
    if 'VEHICLE_CODE' in new_master_raw.columns:
        print(f"Original rows: {len(new_master_raw)}")
        new_master_raw.drop_duplicates(subset=['VEHICLE_CODE'], inplace=True)
        print(f"Rows after removing duplicates by VEHICLE_CODE: {len(new_master_raw)}")
    else:
        raise KeyError("Cannot remove duplicates: 'VEHICLE_CODE' column not found in the Excel data.")

    
    # Define required columns, 'BODY_DESC' is now optional
    required_raw_cols = [
        'VEHICLE_CODE', 'MANUFACTURER', 'MODEL_DESCRIPTION', 'FUEL_DESC',
        'SC_EXC_DRIVER', 'DRIVER', 'VEH_CC', 'VEH_GVW', 'PROD_CLASS', 'VEHICLE_TYPE'
    ]
    for col in required_raw_cols:
        if col not in new_master_raw.columns:
            raise KeyError(f"Required raw column '{col}' not found in the new master Excel data.")
        
    # Convert 'SC_EXC_DRIVER' and 'DRIVER' to numeric, coercing errors and filling NaNs with 0
    sc_exc_driver_numeric = pd.to_numeric(new_master_raw['SC_EXC_DRIVER'], errors='coerce').fillna(0)
    driver_numeric = pd.to_numeric(new_master_raw['DRIVER'], errors='coerce').fillna(0)

    # Perform numeric addition
    new_master_raw['temp_seatingCapacity'] = sc_exc_driver_numeric + driver_numeric

    # Handle optional 'BODY_DESC' column
    if 'BODY_DESC' in new_master_raw.columns:
        body_desc_series = new_master_raw['BODY_DESC']
    else:
        print("Warning: 'BODY_DESC' column not found. Using empty string as fallback.")
        body_desc_series = ""

    new_master = pd.DataFrame({
        '_id': new_master_raw['VEHICLE_CODE'],
        'make': new_master_raw['MANUFACTURER'],
        'model': new_master_raw['MODEL_DESCRIPTION'],
        'variant': new_master_raw['MODEL_DESCRIPTION'], # As per user's snippet
        'fuel': new_master_raw['FUEL_DESC'],
        'cc': new_master_raw['VEH_CC'],
        'seatingCapacity': new_master_raw['temp_seatingCapacity'],
        'gvw': new_master_raw['VEH_GVW'],
        'vehicleType': new_master_raw['VEHICLE_TYPE'],
        'carSegment': new_master_raw['PROD_CLASS'],
        'bodyDesc': body_desc_series,
    })

    # Convert numeric columns to numeric types, coercing errors
    for col in ['cc', 'seatingCapacity', 'gvw']:
        if col in new_master.columns:
            new_master[col] = pd.to_numeric(new_master[col], errors='coerce')
    
    # --- Optimized logic to update gvw and vehicleType using np.select ---
    if 'carSegment' in new_master.columns:
        print("Applying optimized vehicleType and gvw updates based on carSegment...")
        
        conditions = [
            new_master['carSegment'] == 'MISC-D',
            new_master['carSegment'] == 'Private Car',
            new_master['carSegment'] == 'Two Wheeler',
            new_master['carSegment'] == 'PCCV',
            new_master['carSegment'] == 'Trailer'
        ]

        # Define choices for vehicleType
        vt_choices = [
            'M',  # For 'MISC-D'
            '',   # For 'Private Car'
            '',   # For 'Two Wheeler'
            'T',  # For 'PCCV'
            new_master['bodyDesc'] # For 'Trailer'
        ]
        
        # Define choices for gvw
        gvw_choices = [
            2, # For 'MISC-D'
            0, # For 'Private Car'
            0, # For 'Two Wheeler'
            0  # For 'PCCV'
        ]

        # Apply updates using np.select
        new_master['vehicleType'] = np.select(conditions, vt_choices, default=new_master['vehicleType'])
        
        # For gvw, we only apply for the conditions that have a new value
        gvw_conditions = conditions[:-1] # Exclude 'Trailer' as it doesn't change gvw
        new_master['gvw'] = np.select(gvw_conditions, gvw_choices, default=new_master['gvw'])

        print("Updates applied.")

    return new_master

def main():
    """Main function to run the data preparation process."""
    try:
        print("--- Data Standardization ---")
        prepared_data = prepare_new_master_data(NEW_MASTER)
        print(f"Standardized new master has {len(prepared_data)} records.")
        prepared_data.to_csv(OUTPUT_CSV, index=False)
        print(f"Successfully prepared data and saved to '{OUTPUT_CSV}'")
    except FileNotFoundError as e:
        print(f"Error: {e}. Please update the 'NEW_MASTER' file path at the top of the script.")
    except KeyError as e:
        print(f"Error: A required column is missing. {e}")
    except Exception as e:
        print(f"An unexpected error occurred: {e}")


if __name__ == "__main__":
    main()
