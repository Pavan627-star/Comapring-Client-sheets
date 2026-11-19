"""
ids_update.py

Reads Policy_Master.csv and prefixes the `_id` column with the row's
vehicleType value:
    vehicleType == "4w"  ->  _id "1"    becomes "4w_1"
    vehicleType == "2w"  ->  _id "7556" becomes "2w_7556"

Writes the result to Policy_Master_updated.csv
"""

import os

import pandas as pd

# Save the output next to this script, regardless of where it's run from.
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

INPUT_FILE = r"C:\Users\Mansi\Downloads\Policy_Master.csv"
OUTPUT_FILE = os.path.join(SCRIPT_DIR, "Policy_Master_updated.csv")

# Read the CSV. dtype=str keeps _id as-is (no float/NaN conversion) and
# preserves quoting for fields like `variant` that contain commas.
df = pd.read_csv(INPUT_FILE, dtype=str, keep_default_na=False)

# Build the new id: "<vehicleType>_<_id>" (e.g. "4w_1", "2w_7556").
# Normalise vehicleType so "4W"/" 4w " etc. still match.
vt = df["vehicleType"].str.strip().str.lower()
df["_id"] = vt + "_" + df["_id"].str.strip()

df.to_csv(OUTPUT_FILE, index=False)

print(f"Done. {len(df)} rows written to:\n{OUTPUT_FILE}")
print(df[["_id", "vehicleType"]].head().to_string(index=False))
