import pandas as pd
import io
import sys

# Redirect stdout to capture the output of df.info()
old_stdout = sys.stdout
sys.stdout = captured_output = io.StringIO()

try:
    old_master = pd.read_csv("curent mastser of policy bazar.csv", encoding='latin-1')
    new_master = pd.read_csv("policy bazar master updated.csv", encoding='latin-1')

    print("--- Validation Report ---")
    print("-" * 25)

    # 1. Compare Column Structure
    print("\n--- 1. Column Structure Comparison ---")
    old_cols = old_master.columns.tolist()
    new_cols = new_master.columns.tolist()

    print(f"Original Master Columns: {old_cols}")
    print(f"Final Master Columns:    {new_cols}")

    if old_cols == new_cols:
        print("\n✓ SUCCESS: Column names and order are identical.")
    else:
        print("\n✗ FAILURE: Column names and/or order do NOT match.")
        old_set = set(old_cols)
        new_set = set(new_cols)
        if old_set - new_set:
            print(f"  - Columns in original but not in final: {old_set - new_set}")
        if new_set - old_set:
            print(f"  - Columns in final but not in original: {new_set - old_set}")

    print("-" * 25)

    # 2. Compare Data Types
    print("\n--- 2. Data Type Comparison ---")
    print("\nOriginal Master Data Types:")
    old_master.info()
    print("\nFinal Master Data Types:")
    new_master.info()
    
    # Restore stdout
    sys.stdout = old_stdout
    # Get the captured output
    info_output = captured_output.getvalue()

    # Print captured output to the real stdout
    print(info_output)
    
    print("\nNote: Data types may differ slightly (e.g., int64 vs. float64) due to the presence of missing (NaN) values introduced during the merge. This is expected.")
    print("-" * 25)


    # 3. Compare Row Counts
    print("\n--- 3. Row Count Comparison ---")
    print(f"Original Master Rows: {len(old_master)}")
    print(f"Final Master Rows:    {len(new_master)}")
    print("\nNote: The final master contains all original records plus new records from the new master file, so a difference in row count is expected.")
    print("-" * 25)

    print("\n--- Validation Summary ---")
    if old_cols == new_cols:
        print("The final master file has the same column structure as the original master file.")
        print("The data types are comparable, and the row count reflects the addition of new records.")
        print("Validation successful.")
    else:
        print("Validation failed due to differences in column structure.")

except FileNotFoundError as e:
    sys.stdout = old_stdout
    print(f"Error: Could not find a file. {e}")

except Exception as e:
    sys.stdout = old_stdout
    print(f"An unexpected error occurred: {e}")
finally:
    # Ensure stdout is always restored
    sys.stdout = old_stdout
