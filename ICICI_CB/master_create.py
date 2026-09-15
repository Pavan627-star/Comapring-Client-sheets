import pandas as pd
import numpy as np
from pathlib import Path

# --- Paths ---
CURRENT_MASTER = r"C:\Users\Mansi\Downloads\CB_Asset master_Zoop_V1 (1).xlsx"
OUTPUT_DIR = Path(__file__).resolve().parent / "output"
# OUTPUT_FILE = OUTPUT_DIR / "new_master_CB_Asset.csv"
OUTPUT_FILE = OUTPUT_DIR / "updated_ICICI_CB.csv"


# --- Column mapping: output_col -> source_col ---
COLUMN_MAP = {
    "make_id": "MANUFACTURER_ID_Bank",
    "make": "MANUFACTURER_DESC_Bank",
    "model_id": "MODEL_ID_Bank",
    "model": "MODEL_DESC_Bank",
    "variant_id": "SUB_MODEL_ID_Bank",
    "variant": "SUB_MODEL_DESC_Bank",
    "fuel": "Fuel Type",
    "veh_description": "Product Description",
    "veh_class_desc": "Asset Type Description",
    "registrable": "Registrable/Non Registrable",
}


def load_all_sheets(file_path: str) -> pd.DataFrame:
    """Reads all sheets from an Excel file and concatenates them."""
    xls = pd.ExcelFile(file_path)
    df = pd.concat([xls.parse(s) for s in xls.sheet_names], ignore_index=True)
    df.columns = df.columns.str.strip()
    return df


def build_master(src_path: str) -> pd.DataFrame:
    raw = load_all_sheets(src_path)

    # Validate required source columns
    needed = set(COLUMN_MAP.values()) | {"Tonnage(in Tonnes)", "MANUFACTURER_ID_Bank",
                                         "MODEL_ID_Bank", "SUB_MODEL_DESC_Bank"}
    missing = [c for c in needed if c not in raw.columns]
    if missing:
        raise KeyError(f"Missing required source column(s): {missing}")

    out = pd.DataFrame()

    # id = MANUFACTURER_ID_Bank _ MODEL_ID_Bank _ SUB_MODEL_ID_Bank
    out["id"] = (
        raw["MANUFACTURER_ID_Bank"].astype("Int64").astype(str)
        + "_"
        + raw["MODEL_ID_Bank"].astype("Int64").astype(str)
        + "_"
        + raw["SUB_MODEL_ID_Bank"].astype(str).str.strip()
    )

    # Straight column mappings
    for out_col, src_col in COLUMN_MAP.items():
        out[out_col] = raw[src_col]

    # fuel -> uppercase
    out["fuel"] = out["fuel"].astype(str).str.strip().str.upper()

    # --- gvw logic ---
    desc = raw["Product Description"].astype(str).str.strip()
    tonnage = pd.to_numeric(raw["Tonnage(in Tonnes)"], errors="coerce")

    gvw_conditions = [
        desc == "New Construction Equipment",
        desc == "Commercial Vehicle",
    ]
    gvw_choices = [
        2,                # New Construction Equipment -> fixed 2
        tonnage * 1000,   # Commercial Vehicle -> tonnage * 1000
    ]
    out["gvw"] = np.select(gvw_conditions, gvw_choices, default=tonnage)

    # --- vehicleType logic ---
    asset_type = raw["Asset Type Description"].astype(str).str.strip()

    vt_conditions = [
        asset_type.str.upper() == "BUS",          # Asset Type Description = BUS/bus -> T (takes precedence)
        desc == "New Construction Equipment",
        desc == "Commercial Vehicle",
    ]
    vt_choices = [
        "T",   # BUS
        "M",   # New Construction Equipment
        "",    # Commercial Vehicle -> blank
    ]
    out["vehicleType"] = np.select(vt_conditions, vt_choices, default="")

    # gvw = 0 where vehicleType = T (BUS)
    out.loc[out["vehicleType"] == "T", "gvw"] = 0

    # --- Keep only Registrable rows ---
    reg = out["registrable"].astype(str).str.strip().str.lower()
    total_rows = len(out)
    registrable_rows = int((reg == "registrable").sum())
    non_registrable_rows = int((reg == "non registrable").sum())

    out = out[reg == "registrable"].reset_index(drop=True)

    stats = {
        "total_rows": total_rows,
        "registrable_rows": registrable_rows,
        "non_registrable_rows": non_registrable_rows,
        "final_rows": len(out),
    }
    return out, stats


def main():
    print("--- Building new master ---")
    master, stats = build_master(CURRENT_MASTER)
    print(f"Built master with {len(master)} rows and {len(master.columns)} columns.")
    print("Columns:", list(master.columns))

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    master.to_csv(OUTPUT_FILE, index=False)
    print(f"Saved -> {OUTPUT_FILE}")

    print("\n--- Summary ---")
    print(f"Total rows in the master : {stats['total_rows']}")
    print(f"Registrable rows         : {stats['registrable_rows']}")
    print(f"Non Registrable rows     : {stats['non_registrable_rows']}")
    print(f"Total count in the final master : {stats['final_rows']}")


if __name__ == "__main__":
    main()
