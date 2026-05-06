from pathlib import Path

import pandas as pd

# MAKE_FILE = r"C:\Users\Mansi\Downloads\CMVGC01_GCV\CMVMI01_MISD\SBI_T_MM_MAKE.xlsx"
# MODEL_FILE = r"C:\Users\Mansi\Downloads\CMVGC01_GCV\CMVMI01_MISD\SBI_T_MM_MOD.xlsx"
# VARIANT_FILE = r"C:\Users\Mansi\Downloads\CMVGC01_GCV\CMVMI01_MISD\SBI_T_MM_VARIANT.xlsx"

MAKE_FILE = r"C:\Users\Mansi\Downloads\SBI\SBI\MISD_SBI_T_MM_MAKE (8).xlsx"
MODEL_FILE = r"C:\Users\Mansi\Downloads\SBI\SBI\MISD_SBI_T_MM_MOD (7).xlsx"
VARIANT_FILE = r"C:\Users\Mansi\Downloads\SBI\SBI\MISD_SBI_T_MM_VARIANT (8).xlsx"

# MAKE_SHEET = "SBI_T_MM_MAKE"
# MODEL_SHEET = "SBI_T_MM_MOD"
# VARIANT_SHEET = "SBI_T_MM_VARIANT"

MAKE_SHEET = "TableRecordSheet1"
MODEL_SHEET = "TableRecordSheet1"
VARIANT_SHEET = "TableRecordSheet1"

SOURCE_TAG = "MISC"
# OUTPUT_FILE = Path(__file__).resolve().parent.parent / "output" / "MISC_master.csv"
OUTPUT_FILE = Path(__file__).resolve().parent.parent / "output" / "MISC_master_5th_May.csv"

MAKE_COLS = {
    "DESCRIPTION": "make",
    "ID": "make_id",
}

MODEL_COLS = {
    "MK_ID": "make_id",
    "DESCRIPTION": "model",
    "ID": "model_id",
}

VARIANT_COLS = {
    "MOD_ID": "model_id",
    "VARIANT": "variant",
    "VAR_ID": "variant_id",
    "NO_OF_WHEELS": "NO_OF_WHEELS",
    "CUBIC_CAPACITY": "cc",
    "GVW": "gvw",
    "SEAT_CAPACITY": "seatingCapacity",
    "FUEL_TYPE": "fuel",
    "BODYSTYLE": "body_type",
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
    master = variant_df.merge(model_make, on="model_id", how="left")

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
