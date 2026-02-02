'''
import pandas as pd
import sys

print("Script started.")
print(f"Python version: {sys.version}")
print(f"Pandas version: {pd.__version__}")

try:
    print("Reading excel file: Make Model Variant Master 01.09.2025 (1).xlsx")
    df = pd.read_excel("Make Model Variant Master 01.09.2025 (1).xlsx")
    print("File read successfully.")
    print("Columns:")
    print(df.columns)
    print("Script finished.")
except Exception as e:
    print(f"An error occurred: {e}")
'''