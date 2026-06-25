import numpy as np
import pandas as pd
from pathlib import Path

SCRIPTS_DIR = Path(__file__).parent
DATA_DIR = SCRIPTS_DIR.parent / "data"

CURRENT_MASTER = DATA_DIR / "64635143de632b001e2b6df5 - 64635143de632b001e2b6df5.csv (1).csv"
NEW_MASTER     = DATA_DIR / "T_VEHICLE_DESC (7).csv"
REPORT_XLSX    = DATA_DIR / "diff_report_fg.xlsx"
FINAL_CSV      = DATA_DIR / "final_fg_master.csv"

FINAL_COLS = [
    "_id", "make", "make_id", "model", "model_id", "variant", "variant_id",
    "seatingCapacity", "cc", "fuel", "gvw", "vehicleType",
]

FUEL_MAP = {
    "BATTERY(B)": "ELECTRIC",
    "BATTEY(B)":  "ELECTRIC",       # typo in source data
    "PH":         "PETROL/HYBRID",
    "DH":         "DIESEL/HYBRID",
}

# Maps classCode prefix → (vehicleType, gvw)
# gvw=None means keep the actual gvw value from the API data
VEHICLE_RULES = {
    # blank vehicleType, gvw = 0
    "PV": ("",  0),   # Private Car
    "PE": ("",  0),   # Private Car - Electric
    "HY": ("",  0),   # Hybrid
    "TW": ("",  0),   # Two Wheeler (standard + electric)
    "3W": ("",  0),   # Private Cars - 3 Wheelers
    # T, gvw = 0
    "CA": ("T", 0),   # Passenger 4-wheel ≤6 (standard / electric / hybrid)
    "C2": ("T", 0),   # School Buses + Other Than School Buses
    "C3": ("T", 0),   # Passenger 3-Wh carrying 7-17
    "C4": ("T", 0),   # Passenger Carrying - 2 Wheeler
    "QP": ("T", 0),   # Quadricycle
    # blank vehicleType, keep actual gvw from data
    "A1": ("",  None),  # Goods - Public Carrier (standard + electric)
    "A2": ("",  None),  # Goods - Private Carrier (standard + electric)
    "A3": ("",  None),  # Goods 3-Wheel - Public Carrier
    # M, gvw = 2
    "M1": ("M", 2),   # Agricultural tractors / special equipment
    "M2": ("M", 2),   # Miscellaneous & special types
    "B":  ("M", 2),   # Trailer
    # blank vehicleType, gvw = 1
    "CC": ("",  1),   # E-Rickshaw - 3 wheel passenger
    "CB": ("",  1),   # 3-wheel passenger ≤6
    "AA": ("",  1),   # E-Cart - 3 wheel goods
}


def apply_vehicle_rules(df: pd.DataFrame) -> pd.DataFrame:
    """Derive vehicleType short code and gvw from the FG API vehicleType description."""
    df = df.copy()
    # Extract leading prefix code e.g. "CA", "C2", "A1" from "CA-Passenger Carrying..."
    prefix = df["vehicleType"].astype(str).str.strip().str.extract(r"^([A-Z0-9]+)", expand=False)

    for pfx, (vtype, gvw) in VEHICLE_RULES.items():
        mask = prefix == pfx
        df.loc[mask, "vehicleType"] = vtype
        if gvw is not None:
            df.loc[mask, "gvw"] = str(gvw)
        # gvw=None → keep actual gvw value from API data

    return df


def load_current() -> pd.DataFrame:
    df = pd.read_csv(CURRENT_MASTER, dtype=str, encoding="latin1", on_bad_lines="skip")
    df.columns = df.columns.str.strip()
    if "_id" not in df.columns:
        raise KeyError("Current master missing '_id' column.")
    df["fuel"] = df["fuel"].astype(str).str.strip()
    for col in FINAL_COLS:
        if col not in df.columns:
            df[col] = np.nan
    return df[FINAL_COLS]


def load_new() -> tuple[pd.DataFrame, set]:
    """Returns (active_df, inactive_ids).
    inactive_ids = IDs marked Inactive in the new master — must be removed from current master.
    Handles T_VEHICLE_DESC column format.
    """
    df = pd.read_csv(NEW_MASTER, dtype=str, encoding="latin1", on_bad_lines="skip")
    df.columns = df.columns.str.strip()

    df = df.rename(columns={
        "Vehicle Code":         "_id",
        "Make Code":            "make_id",
        "Make":                 "make",
        "Model Code":           "model_id",
        "Model":                "model",
        "Subtype Code":         "variant_id",
        "Subtype":              "variant",
        "Fuel":                 "fuel",
        "Cubic Capacity":       "cc",
        "Gross Vehicle Weight": "gvw",
        "Seating Capacity":     "seatingCapacity",
        "Vehicle Type":         "vehicleType",
    })
    if "_id" not in df.columns:
        raise KeyError("New master missing 'Vehicle Code' column.")

    # collect inactive IDs before filtering them out
    inactive_ids = set()
    if "Status" in df.columns:
        status = df["Status"].str.strip().str.lower()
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
        current      = load_current()
        new, inactive_ids = load_new()
    except (FileNotFoundError, KeyError) as e:
        print(f"Error: {e}")
        return

    current = to_int(current, ["cc", "gvw", "seatingCapacity", "make_id", "model_id"])
    new     = to_int(new,     ["cc", "gvw", "seatingCapacity", "make_id", "model_id"])

    current = current.drop_duplicates(subset=["_id"], keep="last")
    new     = new.drop_duplicates(subset=["_id"], keep="last")

    # remove inactive vehicles from current master
    inactive_removed = current[current["_id"].isin(inactive_ids)].copy()
    current = current[~current["_id"].isin(inactive_ids)].copy()

    print(f"Current master  : {len(current):,} records (after removing {len(inactive_removed):,} inactive)")
    print(f"New (API) data  : {len(new):,} active records")

    new_only   = new[~new["_id"].isin(current["_id"])].copy()
    not_in_new = current[~current["_id"].isin(new["_id"])].copy()
    common_ids = current["_id"].isin(new["_id"])

    print(f"New vehicles    : {len(new_only):,}")
    print(f"Not in API pull : {len(not_in_new):,}  (kept as-is)")
    print(f"To update       : {common_ids.sum():,}")

    merged = pd.merge(
        current[common_ids].add_suffix("_old"),
        new[new["_id"].isin(current["_id"])].add_suffix("_new"),
        left_on="_id_old", right_on="_id_new",
        how="inner",
    )
    merged["_id"] = merged["_id_old"]

    # ── mismatch reports ──────────────────────────────────────────────────────
    mismatches = {}
    for col in ["cc", "fuel", "seatingCapacity", "gvw", "vehicleType", "make_id", "model_id", "variant_id"]:
        mismatches[col] = mismatch_df(merged, f"{col}_old", f"{col}_new")
    print("Mismatches      :", {k: len(v) for k, v in mismatches.items()})

    # ── build updated rows ────────────────────────────────────────────────────
    upd = merged.copy()
    upd["cc"]              = upd["cc_new"]
    upd["fuel"]            = upd["fuel_new"]
    upd["seatingCapacity"] = upd["seatingCapacity_new"]
    upd["gvw"]             = upd["gvw_new"]        # rule-derived (or actual for goods)
    upd["vehicleType"]     = upd["vehicleType_new"] # rule-derived from classCode
    upd["make_id"]         = upd["make_id_new"]
    upd["model_id"]        = upd["model_id_new"]
    upd["variant_id"]      = upd["variant_id_new"]
    # preserve make/model/variant names from current master
    upd = upd.rename(columns={"make_old": "make", "model_old": "model", "variant_old": "variant"})
    updated_rows = upd[FINAL_COLS]

    # ── assemble final master ─────────────────────────────────────────────────
    final = pd.concat([updated_rows, not_in_new[FINAL_COLS], new_only[FINAL_COLS]], ignore_index=True)

    dup_mask = final.duplicated(subset=["_id"], keep=False)
    dup_rows = final[dup_mask].sort_values("_id")
    final    = final.drop_duplicates(subset=["_id"], keep="first")

    print(f"Duplicates found: {len(dup_rows):,} rows → removed from final master")
    print(f"Final master    : {len(final):,} records")

    DATA_DIR.mkdir(parents=True, exist_ok=True)
    final.to_csv(FINAL_CSV, index=False)
    print(f"Saved           : {FINAL_CSV}")

    with pd.ExcelWriter(REPORT_XLSX, engine="openpyxl") as writer:
        new_only.to_excel(writer,        sheet_name="new_vehicles",    index=False)
        not_in_new.to_excel(writer,      sheet_name="not_in_api_pull", index=False)
        inactive_removed.to_excel(writer,sheet_name="inactive_removed",index=False)
        dup_rows.to_excel(writer,        sheet_name="duplicates",      index=False)
        for name, df in mismatches.items():
            df.to_excel(writer, sheet_name=f"mismatch_{name}",         index=False)
        merged.to_excel(writer,          sheet_name="merged_raw",      index=False)
    print(f"Diff report     : {REPORT_XLSX}")


if __name__ == "__main__":
    main()
