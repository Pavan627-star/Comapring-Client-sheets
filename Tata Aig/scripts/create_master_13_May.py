import pandas as pd
import re
import os
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter


NEW_MASTER = r"C:\Users\Mansi\Downloads\MMV Master_11May2026.xlsx"
CURRENT_MASTER = r"C:\Users\Mansi\Downloads\61555d800552cf001eb05165 - 61555d800552cf001eb05165.csv (1).csv"

OUTPUT_DIR = r"c:\mapper\Comapring-Client-sheets\Tata Aig\output"
os.makedirs(OUTPUT_DIR, exist_ok=True)
FINAL_CSV = os.path.join(OUTPUT_DIR, "tata_aig_updated_master_13_May.csv")
REPORT_XLSX = os.path.join(OUTPUT_DIR, "tata_aig_comparison_report_13_May.xlsx")
NEW_ROWS_CSV = os.path.join(OUTPUT_DIR, "tata_aig_new_rows_13_May.csv")
DELETED_ROWS_CSV = os.path.join(OUTPUT_DIR, "tata_aig_deleted_rows_13_May.csv")

# Mapping: final master column -> column in the new master file
NEW_MASTER_MAP = {
    "_id": "NUM_MODEL_VARIANT_CODE",
    "make": "TXT_MANUFACTURER",
    "make_id": "NUM_MANUFACTURE_CD",
    "model": "TXT_MODEL",
    "model_id": "NUM_MODEL_CODE",
    "variant": "TXT_MODEL_VARIANT",
    "cc": "NUM_CUBIC_CAPACITY",
    "fuel": "TXT_FUEL_TYPE",
    "seatingCapacity": "NUM_SEATING_CAPACITY",
    "gvw": "NUM_GROSS_VEHICLE_WEIGHT",
    "vehicleType": "NUM_VEHICLE_SUB_CLASS",
    "VehType": "NUM_VEHICLE_SUB_CLASS",
}

MASTER_COLUMNS = list(NEW_MASTER_MAP.keys())

# vehicleType in the current master uses short codes (T / M / TWT) while the new
# master carries a numeric NUM_VEHICLE_SUB_CLASS. They are not directly comparable,
# so vehicleType is excluded from the field-level mismatch check. For common rows
# we keep the current master's vehicleType; for brand-new rows we take whatever the
# new master provides.
COMPARE_COLUMNS = ["make", "make_id", "model", "model_id", "variant",
                   "cc", "fuel", "seatingCapacity", "gvw"]



def clean_illegal_chars(val):
    if isinstance(val, str):
        return re.sub(r"[\x00-\x1F\x7F]", "", val)
    return val


def load_new_master(path):
    df = pd.read_excel(path)
    print(f"  Raw new master: {len(df)} rows")

    # Keep only Active rows
    df = df[df["TXT_VARIANT_STATUS"].astype(str).str.strip().str.upper() == "A"].copy()
    print(f"  After TXT_VARIANT_STATUS == 'A': {len(df)} rows")

    # Exclude rows where DAT_END_DATE year <= 2026 (i.e. variant is expiring/expired)
    df["DAT_END_DATE"] = pd.to_datetime(df["DAT_END_DATE"], errors="coerce")
    df = df[df["DAT_END_DATE"].dt.year > 2026].copy()
    print(f"  After DAT_END_DATE year > 2026: {len(df)} rows")

    # Project to the final schema using the mapping
    out = pd.DataFrame()
    for final_col, src_col in NEW_MASTER_MAP.items():
        out[final_col] = df[src_col]
    return out


def normalize_for_compare(series):
    """Normalize values so '5' vs 5 vs '5.0' don't show up as mismatches."""
    def _norm(v):
        if pd.isna(v):
            return ""
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        if isinstance(v, str):
            return v.strip()
        return str(v)
    return series.map(_norm)


def color_mismatch_sheet(worksheet, df, cols_to_check):
    fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
    col_index = {name: i + 1 for i, name in enumerate(df.columns)}
    for col in cols_to_check:
        old_col = f"{col}_old"
        new_col = f"{col}_new"
        if old_col not in col_index or new_col not in col_index:
            continue
        old_letter = get_column_letter(col_index[old_col])
        new_letter = get_column_letter(col_index[new_col])
        for r in range(len(df)):
            o = df.iloc[r][old_col]
            n = df.iloc[r][new_col]
            o_s = "" if pd.isna(o) else str(o).strip()
            n_s = "" if pd.isna(n) else str(n).strip()
            if o_s != n_s:
                worksheet[f"{old_letter}{r + 2}"].fill = fill
                worksheet[f"{new_letter}{r + 2}"].fill = fill


def run():
    print("Loading current master...")
    current = pd.read_csv(CURRENT_MASTER)
    print(f"  Current master: {len(current)} rows")

    print("Loading new master...")
    new_master = load_new_master(NEW_MASTER)

    print("Cleaning data...")
    current = current.dropna(subset=["_id"]).copy()
    new_master = new_master.dropna(subset=["_id"]).copy()

    current["_id"] = current["_id"].astype(str).str.strip()
    new_master["_id"] = new_master["_id"].astype(str).str.strip()
    # NUM_MODEL_VARIANT_CODE comes through as a float (e.g. "103997.0") — strip the .0
    new_master["_id"] = new_master["_id"].str.replace(r"\.0$", "", regex=True)

    current = current.drop_duplicates(subset=["_id"], keep="first")
    new_master = new_master.drop_duplicates(subset=["_id"], keep="first")

    for col in MASTER_COLUMNS:
        if col not in current.columns:
            current[col] = pd.NA
    current = current[MASTER_COLUMNS]
    new_master = new_master[MASTER_COLUMNS]

    print("Identifying new, deleted, and common records...")
    new_only = new_master[~new_master["_id"].isin(current["_id"])].copy()
    deleted_rows = current[~current["_id"].isin(new_master["_id"])].copy()
    common_ids = current[current["_id"].isin(new_master["_id"])]["_id"]
    print(f"  New rows: {len(new_only)}")
    print(f"  Deleted rows: {len(deleted_rows)}")
    print(f"  Common rows: {len(common_ids)}")

    merged = current.merge(new_master, on="_id", how="inner", suffixes=("_old", "_new"))

    print("Detecting mismatches on common records...")
    mismatch_mask = pd.Series(False, index=merged.index)
    for col in COMPARE_COLUMNS:
        old = normalize_for_compare(merged[f"{col}_old"])
        new = normalize_for_compare(merged[f"{col}_new"])
        mismatch_mask = mismatch_mask | (old != new)
    mismatches = merged[mismatch_mask].copy()
    print(f"  Mismatched rows: {len(mismatches)}")

    print("Building updated master (new values win for common rows)...")
    updated_common = pd.DataFrame({"_id": merged["_id"]})
    for col in COMPARE_COLUMNS:
        new_vals = merged[f"{col}_new"]
        old_vals = merged[f"{col}_old"]
        updated_common[col] = new_vals.where(
            new_vals.notna() & (new_vals.astype(str).str.strip() != ""),
            old_vals,
        )
    # Preserve current master's vehicleType for common rows (codes vs numeric — not comparable)
    updated_common["vehicleType"] = merged["vehicleType_old"]
    # VehType always comes from the new master's NUM_VEHICLE_SUB_CLASS
    updated_common["VehType"] = merged["VehType_new"]

    updated_master = pd.concat(
        [updated_common[MASTER_COLUMNS], new_only[MASTER_COLUMNS]],
        ignore_index=True,
    )

    print("Writing outputs...")
    updated_master = updated_master.map(clean_illegal_chars)
    new_only_out = new_only.map(clean_illegal_chars)
    deleted_out = deleted_rows.map(clean_illegal_chars)

    updated_master.to_csv(FINAL_CSV, index=False)
    new_only_out.to_csv(NEW_ROWS_CSV, index=False)
    deleted_out.to_csv(DELETED_ROWS_CSV, index=False)

    report_cols = ["_id"] + [f"{c}_{s}" for c in COMPARE_COLUMNS for s in ("old", "new")]
    mismatch_report = (
        mismatches[report_cols].map(clean_illegal_chars)
        if not mismatches.empty
        else pd.DataFrame(columns=report_cols)
    )

    with pd.ExcelWriter(REPORT_XLSX, engine="openpyxl") as writer:
        new_only_out.to_excel(writer, sheet_name="new_rows", index=False)
        deleted_out.to_excel(writer, sheet_name="deleted_rows", index=False)
        mismatch_report.to_excel(writer, sheet_name="mismatches", index=False)
        if not mismatch_report.empty:
            color_mismatch_sheet(writer.sheets["mismatches"], mismatch_report, COMPARE_COLUMNS)

    print("\n--- Summary ---")
    print(f"Current master rows : {len(current)}")
    print(f"New master rows     : {len(new_master)}")
    print(f"New (added)         : {len(new_only)}")
    print(f"Deleted             : {len(deleted_rows)}")
    print(f"Mismatched (common) : {len(mismatches)}")
    print(f"Updated master rows : {len(updated_master)}  (expected {len(current) - len(deleted_rows) + len(new_only)})")
    print(f"\nUpdated master CSV : {FINAL_CSV}")
    print(f"New rows CSV       : {NEW_ROWS_CSV}")
    print(f"Deleted rows CSV   : {DELETED_ROWS_CSV}")
    print(f"Comparison report  : {REPORT_XLSX}")


if __name__ == "__main__":
    run()
