import numpy as np
import pandas as pd
from pathlib import Path

SCRIPTS_DIR = Path(__file__).parent
DATA_DIR = SCRIPTS_DIR.parent / "data"

# Both files are T_VEHICLE_DESC format.
# Swap NEW_MASTER to the next T_VEHICLE_DESC export when you get it.
CURRENT_MASTER = Path(r"C:\Users\Mansi\Downloads\64635143de632b001e2b6df5_Current.csv")
NEW_MASTER     = Path(r"C:\Users\Mansi\Downloads\VEHICLE MASTER_ZOOP CATEGORY_UPDATED_Active models.xlsx")
OUTPUT_DIR     = Path(r"C:\mapper\Comapring-Client-sheets\future_generalli\output")
REPORT_XLSX    = OUTPUT_DIR / "1st_July_diff_report_fg.xlsx"
FINAL_CSV      = OUTPUT_DIR / "1st_July_final_fg_master.csv"

FINAL_COLS = [
    "_id", "make", "make_id", "model", "model_id", "variant", "variant_id",
    "seatingCapacity", "cc", "fuel", "gvw", "vehicleType", "zoopCategory",
]

FUEL_MAP = {
    "BATTERY(B)": "ELECTRIC",
    "BATTEY(B)":  "ELECTRIC",       # typo in source data
    "PH":         "PETROL/HYBRID",
    "DH":         "DIESEL/HYBRID",
}

# Maps classCode prefix → (vehicleType, gvw)
# gvw=None means keep the actual gvw value from the data
VEHICLE_RULES = {
    "PV": ("",  0),
    "PE": ("",  0),
    "HY": ("",  0),
    "TW": ("",  0),
    "3W": ("",  1),   # Private Cars - 3 Wheelers
    "CA": ("T", 0),
    "C2": ("T", 0),
    "C3": ("T", 0),   # Passenger 3-Wh carrying 7-17
    "C4": ("TWT", 0),   # Passenger Carrying - 2 Wheeler
    "QP": ("T", 0),   # Quadricycle
    "A1": ("",  None),
    "A2": ("",  None),
    "A3": ("",  None), # Goods 3-Wheel Public Carrier
    "M1": ("M", 2),
    "M2": ("M", 2),
    "B":  ("M", 2),   # Trailer
    "CC": ("",  1),
    "CB": ("",  1),
    "AA": ("",  1),
}

# Column mapping from T_VEHICLE_DESC format → internal names
TVEHICLE_RENAME = {
    "VEHICLE_CODE":         "_id",
    "MAKE_CODE":            "make_id",
    "MAKE":                 "make",
    "MODEL_CODE":           "model_id",
    "MODEL":                "model",
    "VEHICLE_SUBTYPE_CODE":         "variant_id",
    "VEHICLE_SUBTYPE":              "variant",
    "FUEL":                 "fuel",
    "CUBIC_CAPACITY":       "cc",
    "VEHICLE_GVW": "gvw",
    "SEATS":     "seatingCapacity",
    "VEHICLE_TYPE":         "vehicleType",
    "ZOOP CATEGORY":        "zoopCategory",
}


def apply_vehicle_rules(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    prefix = df["vehicleType"].astype(str).str.strip().str.extract(r"^([A-Z0-9]+)", expand=False)
    for pfx, (vtype, gvw) in VEHICLE_RULES.items():
        mask = prefix == pfx
        df.loc[mask, "vehicleType"] = vtype
        if gvw is not None:
            df.loc[mask, "gvw"] = str(gvw)
    return df


def load_tvehicle(path: Path) -> tuple[pd.DataFrame, set]:
    """Load a T_VEHICLE_DESC-format CSV/XLSX. Returns (active_df, inactive_ids)."""
    path = Path(path)
    if path.suffix.lower() in (".xlsx", ".xls"):
        df = pd.read_excel(path, dtype=str)
    else:
        df = pd.read_csv(path, dtype=str, encoding="latin1", on_bad_lines="skip")
    df.columns = df.columns.str.strip()

    df = df.rename(columns=TVEHICLE_RENAME)

    if "_id" not in df.columns:
        raise KeyError(f"'{path.name}' missing vehicle code column.")

    inactive_ids = set()
    status_col = next((c for c in df.columns if c.strip().lower() == "status"), None)
    if status_col:
        status = df[status_col].astype(str).str.strip().str.lower()
        inactive_ids = set(df.loc[status == "inactive", "_id"].tolist())
        df = df[status == "active"].copy()

    df["fuel"] = df["fuel"].astype(str).str.strip().str.upper()
    df["fuel"] = df["fuel"].replace(FUEL_MAP)

    df = apply_vehicle_rules(df)

    for col in FINAL_COLS:
        if col not in df.columns:
            df[col] = np.nan
    return df[FINAL_COLS], inactive_ids


def to_int(df: pd.DataFrame, cols: list) -> pd.DataFrame:
    for c in cols:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0).astype(int)
    return df


def mismatch_df(merged: pd.DataFrame, col_old: str, col_new: str) -> pd.DataFrame:
    old_vals = merged[col_old].fillna("").astype(str)
    new_vals = merged[col_new].fillna("").astype(str)
    mask = old_vals != new_vals
    out = merged.loc[mask, ["_id", "make_old", "model_old", "variant_old", col_old, col_new]].copy()
    return out.rename(columns={"make_old": "make", "model_old": "model", "variant_old": "variant"})


def main():
    try:
        current, _            = load_tvehicle(CURRENT_MASTER)
        new,     inactive_ids = load_tvehicle(NEW_MASTER)
    except (FileNotFoundError, KeyError) as e:
        print(f"Error: {e}")
        return

    current = to_int(current, ["cc", "gvw", "seatingCapacity", "make_id", "model_id"])
    new     = to_int(new,     ["cc", "gvw", "seatingCapacity", "make_id", "model_id"])

    current = current.drop_duplicates(subset=["_id"], keep="last")
    new     = new.drop_duplicates(subset=["_id"], keep="last")

    inactive_removed = current[current["_id"].isin(inactive_ids)].copy()
    current = current[~current["_id"].isin(inactive_ids)].copy()

    print(f"Current master  : {len(current):,} records (after removing {len(inactive_removed):,} inactive)")
    print(f"New master      : {len(new):,} active records")

    new_only   = new[~new["_id"].isin(current["_id"])].copy()
    not_in_new = current[~current["_id"].isin(new["_id"])].copy()
    common_ids = current["_id"].isin(new["_id"])

    print(f"New vehicles    : {len(new_only):,}")
    print(f"Not in new pull : {len(not_in_new):,}  (dropped, not in new master)")
    print(f"To update       : {common_ids.sum():,}")

    merged = pd.merge(
        current[common_ids].add_suffix("_old"),
        new[new["_id"].isin(current["_id"])].add_suffix("_new"),
        left_on="_id_old", right_on="_id_new",
        how="inner",
    )
    merged["_id"] = merged["_id_old"]

    mismatches = {}
    for col in ["cc", "fuel", "seatingCapacity", "gvw", "vehicleType", "make_id", "model_id", "variant_id"]:
        mismatches[col] = mismatch_df(merged, f"{col}_old", f"{col}_new")
    print("Mismatches      :", {k: len(v) for k, v in mismatches.items()})

    upd = merged.copy()
    upd["cc"]              = upd["cc_new"]
    upd["fuel"]            = upd["fuel_new"]
    upd["seatingCapacity"] = upd["seatingCapacity_new"]
    upd["gvw"]             = upd["gvw_new"]
    upd["vehicleType"]     = upd["vehicleType_new"]
    upd["zoopCategory"]    = upd["zoopCategory_new"]
    upd["make_id"]         = upd["make_id_new"]
    upd["model_id"]        = upd["model_id_new"]
    upd["variant_id"]      = upd["variant_id_new"]
    upd = upd.rename(columns={"make_old": "make", "model_old": "model", "variant_old": "variant"})
    updated_rows = upd[FINAL_COLS]

    # Final master keeps ONLY records present in the new master
    # (updated common records + brand-new vehicles). Records not in the
    # new pull are dropped, not carried over.
    final = pd.concat([updated_rows, new_only[FINAL_COLS]], ignore_index=True)

    dup_mask = final.duplicated(subset=["_id"], keep=False)
    dup_rows = final[dup_mask].sort_values("_id")
    final    = final.drop_duplicates(subset=["_id"], keep="first")

    print(f"Duplicates found: {len(dup_rows):,} rows -> removed from final master")
    print(f"Final master    : {len(final):,} records")

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    final.to_csv(FINAL_CSV, index=False)
    print(f"Saved           : {FINAL_CSV}")

    with pd.ExcelWriter(REPORT_XLSX, engine="openpyxl") as writer:
        new_only.to_excel(writer,        sheet_name="new_vehicles",    index=False)
        not_in_new.to_excel(writer,      sheet_name="not_in_new_pull", index=False)
        inactive_removed.to_excel(writer,sheet_name="inactive_removed",index=False)
        dup_rows.to_excel(writer,        sheet_name="duplicates",      index=False)
        for name, df in mismatches.items():
            df.to_excel(writer, sheet_name=f"mismatch_{name}",         index=False)
        merged.to_excel(writer,          sheet_name="merged_raw",      index=False)
    print(f"Diff report     : {REPORT_XLSX}")


if __name__ == "__main__":
    main()
