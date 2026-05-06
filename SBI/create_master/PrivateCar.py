from pathlib import Path

import pandas as pd

# MAKE_FILE = r"C:\Users\Mansi\Downloads\CMVGC01_GCV\PMCAR001_Private Car\SBI_T_Make_4W.xlsx"
# MODEL_FILE = r"C:\Users\Mansi\Downloads\CMVGC01_GCV\PMCAR001_Private Car\SBI_T_Model_4W.xlsx"
# VARIANT_FILE = r"C:\Users\Mansi\Downloads\CMVGC01_GCV\PMCAR001_Private Car\SBI_T_Variant_4W.xlsx"

MAKE_FILE = r"C:\Users\Mansi\Downloads\SBI\SBI\PVT CAR_SBI_T_Make_4W (13).xlsx"
MODEL_FILE = r"C:\Users\Mansi\Downloads\SBI\SBI\PVT CAR_SBI_T_Model_4W (14).xlsx"
VARIANT_FILE = r"C:\Users\Mansi\Downloads\SBI\SBI\PVT CAR_SBI_T_Variant_4W (24).xlsx"

# MAKE_SHEET = "SBI_T_Make_4W"
# MODEL_SHEET = "SBI_T_Model_4W"
# VARIANT_SHEET = "SBI_T_Variant_4W"

MAKE_SHEET = "TableRecordSheet1"
MODEL_SHEET = "TableRecordSheet1"
VARIANT_SHEET = "TableRecordSheet1"

SOURCE_TAG = "PrivateCar"
# OUTPUT_FILE = Path(__file__).resolve().parent.parent / "output" / "PrivateCar_master.csv"

OUTPUT_FILE = Path(__file__).resolve().parent.parent / "output" / "PrivateCar_master_5th_May.csv"

MAKE_COLS = {
    "Make_Name": "make",
    "Make_ID": "make_id",
}

MODEL_COLS = {
    "Make_ID": "make_id",
    "Model_Name": "model",
    "Model_ID": "model_id",
    # "Vehicle_Segment": "body_type",
}

VARIANT_COLS = {
    "BodyStytle": "body_type",
    "CC": "cc",
    "Fuel_Type": "fuel",
    "Model_ID": "model_id",
    "Seating": "seatingCapacity",
    "Variant_ID": "variant_id",
    "Variant_Name": "variant",
    "Wheels": "NO_OF_WHEELS",
}

FINAL_COLS = [
    "make",
    "make_id",
    "model",
    "model_id",
    "variant",
    "variant_id",
    "body_type",
    "cc",
    "NO_OF_WHEELS",
    "seatingCapacity",
    "gvw",
    "fuel",
    "source_file",
]


def load_sheet(path, sheet, col_map):
    df = pd.read_excel(path, sheet_name=sheet)
    missing = [c for c in col_map if c not in df.columns]
    if missing:
        raise ValueError(f"Missing columns {missing} in sheet '{sheet}' of {path}")
    return df[list(col_map.keys())].rename(columns=col_map)


def build_master():
    make_df = load_sheet(MAKE_FILE, MAKE_SHEET, MAKE_COLS)
    model_df = load_sheet(MODEL_FILE, MODEL_SHEET, MODEL_COLS)
    variant_df = load_sheet(VARIANT_FILE, VARIANT_SHEET, VARIANT_COLS)

    print(f"Make rows: {len(make_df)}")
    print(f"Model rows: {len(model_df)}")
    print(f"Variant rows: {len(variant_df)}")

    model_make = model_df.merge(make_df, on="make_id", how="left")
    master = variant_df.merge(
        model_make, on="model_id", how="left", suffixes=("", "_model")
    )

    if "body_type_model" in master.columns:
        master["body_type"] = master["body_type"].combine_first(master["body_type_model"])
        master = master.drop(columns=["body_type_model"])

    master["gvw"] = 0
    master["source_file"] = SOURCE_TAG

    master = master.reindex(columns=FINAL_COLS)

    print(f"Master rows: {len(master)}")
    return master


def main():
    master = build_master()
    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    master.to_csv(OUTPUT_FILE, index=False)
    print(f"Saved master to {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
