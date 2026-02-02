
import pandas as pd

def check_duplicates(file_path, id_column='_id'):
    try:
        df = pd.read_csv(file_path, encoding='latin-1', dtype=str)
        df.columns = df.columns.str.strip() # Clean column names
        
        if id_column not in df.columns:
            print(f"Error: '{id_column}' column not found in '{file_path}'.")
            return
            
        duplicates = df[df.duplicated(subset=[id_column], keep=False)]
        
        if not duplicates.empty:
            print(f"--- Duplicate '{id_column}' found in '{file_path}': ---")
            for _id in duplicates[id_column].unique():
                print(f"ID: {_id}, Occurrences: {len(duplicates[duplicates[id_column] == _id])}")
            print("-" * 50)
        else:
            print(f"No duplicate '{id_column}' found in '{file_path}'.")
        
    except FileNotFoundError:
        print(f"Error: File not found at '{file_path}'.")
    except Exception as e:
        print(f"An error occurred while processing '{file_path}': {e}")

print("Checking for duplicates in new_shriram_master_clean_data.csv:")
check_duplicates("new_shriram_master_clean_data.csv")

print("\nChecking for duplicates in shriram finance cureent master.csv:")
check_duplicates("shriram finance cureent master.csv")
