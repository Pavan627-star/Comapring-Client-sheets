import pandas as pd

# --- CONFIGURATION ---
FILE_PATH = "magma/magma current master.csv"

def check_and_clean_duplicates():
    print(f"Loading {FILE_PATH}...")
    try:
        df = pd.read_csv(FILE_PATH, dtype=str, sep=",", engine="python", on_bad_lines="skip", encoding="latin1")
        # Normalize column names
        df.columns = df.columns.str.strip().str.lower()
        
        # Check for required columns
        if '_id' not in df.columns or 'vehicletype' not in df.columns:
            print("Error: Required columns '_id' or 'vehicletype' not found.")
            return
            
        initial_count = len(df)
        
        # --- Define Priority Logic ---
        # 1. 'M' takes precedence over null/others.
        # 2. 'Taxi' (T) takes precedence over 'Private' (null).
        # We'll map these to numeric priorities where lower = better.
        
        # Standardize vehicletype for comparison
        df['vehicletype_clean'] = df['vehicletype'].fillna('').str.strip().str.upper()
        
        priority_map = {
            'M': 1,
            'T': 2,   # Mapping 'T' as Taxi
            'TWT': 3,
            '': 4     # Mapping empty/null as Private
        }
        
        df['priority'] = df['vehicletype_clean'].map(priority_map).fillna(5)

        # --- Sort and Deduplicate ---
        # Sort by _id and then by priority (best record first)
        df_sorted = df.sort_values(by=['_id', 'priority'])
        
        # Keep the highest priority record for each _id
        df_cleaned = df_sorted.drop_duplicates(subset=['_id'], keep='first').copy()
        
        # Remove helper columns
        df_cleaned = df_cleaned.drop(columns=['priority', 'vehicletype_clean'])
        
        final_count = len(df_cleaned)
        removed_count = initial_count - final_count
        
        print(f"\n--- Results ---")
        print(f"Total rows in original file: {initial_count}")
        print(f"Unique _id count (rows kept): {final_count}")
        print(f"Total duplicates removed: {removed_count}")
        
        # Save the result
        output_path = "magma/magma_cleaned_master.csv"
        df_cleaned.to_csv(output_path, index=False)
        print(f"\nCleaned CSV exported to: {output_path}")

    except Exception as e:
        print(f"An error occurred: {e}")

if __name__ == "__main__":
    check_and_clean_duplicates()
