import os
import pandas as pd
import sys

def get_file_paths(folder_path):
    file_paths = [os.path.join(folder_path, file) for file in os.listdir(folder_path) if file.endswith('.csv') and 'Make_Model_Master' in file]
    return file_paths

def get_headers(file_path):
    try:
        df = pd.read_csv(file_path, nrows=0, on_bad_lines='warn')
        return list(df.columns)
    except Exception as e:
        print(f"Error reading headers from {file_path}: {e}")
        return []

def print_all_headers(file_paths):
    for file_path in file_paths:
        headers = get_headers(file_path)
        print(f"Headers for {os.path.basename(file_path)}:")
        print(headers)
        print()

def get_lengths(file_path):
    try:
        df = pd.read_csv(file_path, on_bad_lines='warn')
        return len(df)
    except Exception as e:
        print(f"Error reading {file_path}: {e}")
        return 0

def main():
    desired_columns = sys.argv[1:]
    data_folder = '../data'
    file_paths = get_file_paths(data_folder)
    
    if not file_paths:
        print("No CSV files found in the 'data' directory.")
        return

    print("--- Column Headers ---")
    print_all_headers(file_paths)

    # Get lengths
    lengths = {file: get_lengths(file) for file in file_paths}

    # Print lengths
    print("--- File Lengths ---")
    for file, length in lengths.items():
        print(f"Length of {os.path.basename(file)}: {length}")

    all_dfs = []
    for file in file_paths:
        try:
            df = pd.read_csv(file, on_bad_lines='warn', low_memory=False)
            
            # This is a targeted fix for the data issue in this specific file.
            if os.path.basename(file) == 'MISCELLANEOUS VEHICLE PACKAGE POLICY_Make_Model_Master.csv':
                if 'VehicleManufactureCode' in df.columns:
                    print("\nChecking for problematic rows in MISCELLANEOUS VEHICLE PACKAGE POLICY_Make_Model_Master.csv...")
                    # Print some values from the column to see what they look like
                    # print(df['VehicleManufactureCode'].unique())
                
                problematic_mask = df['VehicleManufactureCode'] == "SURFACING AND PREMIX LAYING EQMT"
                if problematic_mask.any():
                    print(f"Found and fixing {problematic_mask.sum()} problematic rows in {os.path.basename(file)}...")
                    
                    # Get all columns from the dataframe
                    all_columns = df.columns.tolist()
                    try:
                        # Find the index of the first column to shift
                        start_index = all_columns.index('VehicleSubClassDesc')
                        cols_to_shift = all_columns[start_index:]
                        
                        # Apply the shift to the right
                        df.loc[problematic_mask, cols_to_shift] = df.loc[problematic_mask, cols_to_shift].shift(1, axis=1)
                    except ValueError:
                        print("Warning: Could not find 'VehicleSubClassDesc' column to perform the fix.")

            # Drop unnamed columns
            df = df.loc[:, ~df.columns.str.contains('^Unnamed')]
            
            all_dfs.append(df)
        except Exception as e:
            print(f"Error processing {file}: {e}")

    if not all_dfs:
        print("No dataframes to concatenate.")
        return
        
    master_df = pd.concat(all_dfs, ignore_index=True)
    
    # Drop duplicates based on VehicleModelCode
    initial_rows = len(master_df)
    master_df.drop_duplicates(subset=['VehicleModelCode'], keep='first', inplace=True)
    print(f"Removed {initial_rows - len(master_df)} duplicate rows based on 'VehicleModelCode'.")

    if desired_columns:
        print(f"\nFiltering dataframe to keep only the following columns: {desired_columns}")
        
        # Check for missing columns
        missing_columns = [col for col in desired_columns if col not in master_df.columns]
        if missing_columns:
            print(f"Warning: The following requested columns are not in the master dataframe and will be ignored: {missing_columns}")
            
        # Filter the DataFrame
        existing_desired_columns = [col for col in desired_columns if col in master_df.columns]
        if not existing_desired_columns:
            print("Error: None of the desired columns were found in the master dataframe. The script will not generate an output file.")
            return
            
        master_df = master_df[existing_desired_columns]

    # Save to new csv
    master_file_path = os.path.join('..', 'output', 'new_master_rion.csv') # Save to output folder
    master_df.to_csv(master_file_path, index=False)
    print(f"\nSuccessfully created '{master_file_path}' with {len(master_df)} rows.")

if __name__ == "__main__":
    main()