import pandas as pd
from pathlib import Path
import numpy as np

# --- CONFIGURATION ---
# Update these paths with your actual filenames
CURRENT_MASTER = "D:\\Comapring-Client-sheets\\magma\\magma current master.csv"
NEW_MASTER = "magma/magma_new_data.csv"
REPORT_XLSX = "magma/magma_diff_report.xlsx"
FINAL_CSV = "magma/magma_final_clean_data.csv"

def load_data(path: str, encoding: str = "latin1") -> pd.DataFrame:
    """Loads CSV data with specified encoding."""
    try:
        df = pd.read_csv(path, dtype=str, sep=",", engine="python", on_bad_lines="skip", encoding=encoding)
        # Normalize column names
        df.columns = df.columns.str.strip().str.lower()
        return df
    except FileNotFoundError:
        print(f"Warning: File not found at {path}")
        return pd.DataFrame()

def apply_magma_rules(df: pd.DataFrame) -> pd.DataFrame:
    """Applies Magma specific rules."""
    if df.empty:
        return df
        
    # Example: If a certain condition is met, set vehicleType to 'M'
    # You can update the condition (mask) below based on Magma's specific criteria
    # For now, I'll add a placeholder for where you might identify 'M' types
    if 'vehicletype' in df.columns:
        # If the user wants to force certain rows to 'M' based on another column:
        # mask = df['some_column'] == 'some_value'
        # df.loc[mask, 'vehicletype'] = 'M'
        pass
    else:
        # Ensuring the column exists
        df['vehicletype'] = np.nan
        
    return df

def main():
    print("Loading Magma data...")
    current = load_data(CURRENT_MASTER)
    new = load_data(NEW_MASTER)
    
    if new.empty:
        print("Error: New master data is empty or file not found. Exiting.")
        return

    # --- 1. Handle Duplicates (Check first) ---
    # Prioritize 'new' data by dropping duplicates and keeping the last (most recent) entries
    if not current.empty and '_id' in current.columns:
        initial_count = len(current)
        current = current.drop_duplicates(subset=['_id'], keep='last')
        print(f"Removed {initial_count - len(current)} duplicates from current master.")

    if '_id' in new.columns:
        initial_count = len(new)
        new = new.drop_duplicates(subset=['_id'], keep='last')
        print(f"Removed {initial_count - len(new)} duplicates from new data.")

    # --- 2. Apply 'vehicleType = M' and other rules ---
    new = apply_magma_rules(new)
    print("Applied Magma-specific rules.")

    # --- 3. Comparison Logic ---
    # (Similar to BAGIC, identifying new, deleted, and changed rows)
    if not current.empty and '_id' in current.columns and '_id' in new.columns:
        new_only = new[~new['_id'].isin(current['_id'])].copy()
        deleted_rows = current[~current['_id'].isin(new['_id'])].copy()
        
        merged = pd.merge(current.add_suffix('_old'), new.add_suffix('_new'),
                          left_on='_id_old', right_on='_id_new', how='inner')
        
        print(f"New rows: {len(new_only)}")
        print(f"Deleted rows: {len(deleted_rows)}")
        print(f"Merged records: {len(merged)}")
        
        # Save results
        final_clean_data = pd.concat([current[current['_id'].isin(new['_id'])], new_only], ignore_index=True)
        final_clean_data.to_csv(FINAL_CSV, index=False)
        
        with pd.ExcelWriter(REPORT_XLSX, engine='openpyxl') as writer:
            new_only.to_excel(writer, sheet_name='new_rows', index=False)
            deleted_rows.to_excel(writer, sheet_name='deleted_rows', index=False)
            if not merged.empty:
                merged.to_excel(writer, sheet_name='merged_raw', index=False)
        
        print(f"Results exported to {FINAL_CSV} and {REPORT_XLSX}")
    else:
        # If current is empty, just save the cleaned new data
        new.to_csv(FINAL_CSV, index=False)
        print(f"Current master not found or empty. Exported new data to {FINAL_CSV}")

if __name__ == "__main__":
    main()
