"""
Transform MMV new-records export:
  - rename columns to the target schema
  - add make_id / model_id columns (value "NA")
  - derive gvw and vehicleType from ProductType / VehicleClassName / SubClassName
"""

import os

import pandas as pd

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

INPUT_FILE = r"D:\Comapring-Client-sheets\Policy Bazar Partner\MMV_New_Records_20260719_060015.xlsx"
OUTPUT_FILE = os.path.join(SCRIPT_DIR, "new_add_on_26th_June.csv")

# source column name -> target column name
COLUMN_MAP = {
    "_id": "Id",
    "make": "MakeName",
    "model": "ModelName",
    "variant": "VariantName",
    "cc": "CubicCapacity",
    "fuel": "Fuel",
    "seatingCapacity": "SeatingCapacity",
    "gvw": "GVW",
    "VehicleClassName": "VehicleClassName",
    "SubClassName": "SubClassName",
    "ProductType": "ProductType",
}

# final output columns we want to keep (in order)
TARGET_COLUMNS = [
    "_id", "make", "model", "variant", "cc",
    "fuel", "seatingCapacity", "gvw", "VehicleClassName",
    "SubClassName", "ProductType",
    "make_id", "model_id", "vehicleType",
]


def derive_gvw_vehicletype(row):
    """Return (gvw, vehicleType) based on the business rules."""
    product = str(row.get("ProductType", "")).strip()
    vclass = str(row.get("VehicleClassName", "")).strip()
    subclass = str(row.get("SubClassName", "")).strip()

    if product == "Car":
        return 0, ""
    if product == "TwoWheeler":
        return 0, ""

    if product == "CV":
        if vclass == "Bus":
            return 0, "T"
        if vclass == "MISC":
            return 2, "M"
        if vclass == "PCV" and subclass in ("E Rickshaw", "Auto Rickshaw"):
            return 1, ""
        # No rule provided (e.g. GCV, or other PCV subclasses):
        # keep original GVW, leave vehicleType empty.
        return row.get("GVW"), ""

    # Any other ProductType: leave as-is.
    return row.get("GVW"), ""


def main():
    df = pd.read_excel(INPUT_FILE)

    # New id columns (placeholder values).
    df["make_id"] = "NA"
    df["model_id"] = "NA"

    # Derive GVW + vehicleType (uses the original file column names).
    derived = df.apply(derive_gvw_vehicletype, axis=1, result_type="expand")
    df["GVW"] = derived[0]
    df["vehicleType"] = derived[1]

    # Uppercase the fuel values (e.g. Petrol -> PETROL).
    df["Fuel"] = df["Fuel"].astype(str).str.upper()

    # Rename the file's columns (right side of the map) to the desired
    # names (left side of the map).
    rename = {tgt: src for src, tgt in COLUMN_MAP.items() if tgt in df.columns}
    df = df.rename(columns=rename)

    # Keep only the final output columns, in order.
    keep = [c for c in TARGET_COLUMNS if c in df.columns]
    df = df[keep]

    df.to_csv(OUTPUT_FILE, index=False)
    print(f"Total records in file: {len(df)}")
    print(f"Saved: {OUTPUT_FILE}")
    # print(f"Columns: {list(df.columns)}")


if __name__ == "__main__":
    main()
