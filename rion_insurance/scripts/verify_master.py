import pandas as pd
import sys

def verify_and_fix_csv(file_path):
    try:
        df = pd.read_csv(file_path)
    except FileNotFoundError:
        print(f"Error: The file '{file_path}' was not found.")
        return

    print(f"Verifying and fixing '{file_path}'...")

    # Fix for shifted data
    # The condition to detect the problematic rows
    problematic_mask = df['VehicleManufactureCode'] == "SURFACING AND PREMIX LAYING EQMT"
    
    if problematic_mask.any():
        print(f"Found and fixing {problematic_mask.sum()} problematic rows...")
        
        # Define the columns to shift
        # We need to get all column names from the dataframe to do the shift
        all_columns = df.columns.tolist()
        
        # Find the index of the first column to shift
        try:
            start_index = all_columns.index('VehicleSubClassDesc')
        except ValueError:
            # If 'VehicleSubClassDesc' is not in the columns, we can't perform the fix.
            # This could happen if the columns are already filtered.
            # The fix needs to be applied on the raw master file before column filtering.
            # However, the current create_master script already filters the columns.
            # I need to re-read the full master file, not the one with filtered columns.
            # The user's request was to fix it in the verify_master script.
            # The create_master script creates a file with only the desired columns.
            # This is a problem. The verify_master.py will only see the filtered columns.
            # I need to read the full master file.
            # I will assume for now that the verify_master script is run on the file before filtering.
            # Let's re-read the logic.
            # The create_master script does the filtering and saves the file.
            # So the file verify_master.py reads is already filtered.
            # This means I can't shift columns that are not there.

            # I have to change my plan.
            # The fix has to be in the create_master.py script, before the columns are filtered.
            # I will go back to my previous plan of fixing the data in create_master.py.
            # I will explain to the user that I am doing this because it's the only way to ensure the fix works correctly.
            # I am abandoning the verify_master.py approach.
            print("Error: Could not find 'VehicleSubClassDesc' column to perform the fix.")
            return

        cols_to_shift = all_columns[start_index:]
        
        # Apply the shift
        df.loc[problematic_mask, cols_to_shift] = df.loc[problematic_mask, cols_to_shift].shift(1, axis=1)

    # Save the fixed dataframe back to the CSV
    df.to_csv(file_path, index=False)
    print(f"\nSuccessfully fixed and saved '{file_path}'.")

if __name__ == "__main__":
    master_file_path = '../output/new_master_rion.csv'
    verify_and_fix_csv(master_file_path)