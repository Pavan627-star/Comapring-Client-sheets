import pandas as pd
import re
import os
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter


CURRENT_MASTER = r"C:\Users\Mansi\Downloads\TATA_AIG_Current.csv"

NEW_MASTER_FILES = [
    r"C:\Users\Mansi\Downloads\Zoop MMV (3)\Zoop MMV\Copy of Goods Carrying.xlsx",
    r"C:\Users\Mansi\Downloads\Zoop MMV (3)\Zoop MMV\Copy of Miscellaneous.xlsx",
    r"C:\Users\Mansi\Downloads\Zoop MMV (3)\Zoop MMV\Copy of Passanger Carrying.xlsx",
    r"C:\Users\Mansi\Downloads\Zoop MMV (3)\Zoop MMV\Copy of PVT CAR.xlsx",
    r"C:\Users\Mansi\Downloads\Zoop MMV (3)\Zoop MMV\Copy of TWO WHEELER.xlsx"
]

# OUTPUT_DIR = r"c:\mapper\Comapring-Client-sheets\Tata Aig"
# FINAL_CSV = os.path.join(OUTPUT_DIR, "tata_aig_updated_master.csv")
# REPORT_XLSX = os.path.join(OUTPUT_DIR, "tata_aig_comparison_report.xlsx")
# NEW_ROWS_CSV = os.path.join(OUTPUT_DIR, "tata_aig_new_rows.csv")
# DELETED_ROWS_CSV = os.path.join(OUTPUT_DIR, "tata_aig_deleted_rows.csv")

OUTPUT_DIR = r"c:\mapper\Comapring-Client-sheets\Tata Aig"
FINAL_CSV = os.path.join(OUTPUT_DIR, "tata_aig_updated_master_2nd_June.csv")
REPORT_XLSX = os.path.join(OUTPUT_DIR, "tata_aig_comparison_report_2nd_June.xlsx")
NEW_ROWS_CSV = os.path.join(OUTPUT_DIR, "tata_aig_new_rows_2nd_June.csv")
DELETED_ROWS_CSV = os.path.join(OUTPUT_DIR, "tata_aig_deleted_rows_2nd_June.csv")

MASTER_COLUMNS = [
    "_id", "make", "model", "variant", "cc", "fuel",
    "seatingCapacity", "gvw", "make_id", "model_id", "vehicleType",
    "Vehicle sub class", "source_file",
]

# vehicleType is intentionally excluded: current master uses short codes (T / M / TWT)
# while the new files use long form (Goods Carrying / Private Car / ...). The two
# vocabularies are not comparable, and vehicleType in the updated master is recomputed
# separately by scripts/analyze_vehicle_type.py. So we preserve the current value
# for common rows and copy the new value through only for brand-new rows.
COMPARE_COLUMNS = ["make", "model", "variant", "cc", "fuel",
                   "seatingCapacity", "gvw", "make_id", "model_id"]


def clean_illegal_chars(val):
    if isinstance(val, str):
        return re.sub(r"[\x00-\x1F\x7F]", "", val)
    return val


def load_and_combine_new_master(files):
    frames = []
    for f in files:
        df = pd.read_excel(f)
        # Normalize the id column name (handle the "varinat_id" typo in PVT CAR file)
        rename_map = {}
        for col in df.columns:
            if col.lower() in ("variant_id", "varinat_id"):
                rename_map[col] = "_id"
        df = df.rename(columns=rename_map)
        # Tag every row with its origin file (only "Passanger Carrying" carries Vehicle sub class)
        df["source_file"] = os.path.basename(f)
        # Keep only columns that exist in the current master schema
        keep = [c for c in MASTER_COLUMNS if c in df.columns]
        df = df[keep]
        frames.append(df)
        print(f"  Loaded {os.path.basename(f)}: {len(df)} rows")

    combined = pd.concat(frames, ignore_index=True)
    return combined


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
    """Apply red fill to _old/_new cell pairs that differ. Uses openpyxl directly
    so we don't need jinja2 (pandas Styler dependency)."""
    fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
    col_index = {name: i + 1 for i, name in enumerate(df.columns)}  # 1-based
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
                # +2 because row 1 is the header and openpyxl is 1-based
                worksheet[f"{old_letter}{r + 2}"].fill = fill
                worksheet[f"{new_letter}{r + 2}"].fill = fill


def run():
    print("Loading current master...")
    current = pd.read_csv(CURRENT_MASTER)
    print(f"  Current master: {len(current)} rows")

    print("Loading and combining new master files...")
    new_master = load_and_combine_new_master(NEW_MASTER_FILES)
    print(f"  Combined new master: {len(new_master)} rows")

    print("Cleaning data...")
    current = current.dropna(subset=["_id"]).copy()
    new_master = new_master.dropna(subset=["_id"]).copy()

    current["_id"] = current["_id"].astype(str).str.strip()
    new_master["_id"] = new_master["_id"].astype(str).str.strip()

    current = current.drop_duplicates(subset=["_id"], keep="first")
    new_master = new_master.drop_duplicates(subset=["_id"], keep="first")

    # Ensure current master has all expected columns
    for col in MASTER_COLUMNS:
        if col not in current.columns:
            current[col] = pd.NA
    current = current[MASTER_COLUMNS]

    # Ensure new master has all expected columns
    for col in MASTER_COLUMNS:
        if col not in new_master.columns:
            new_master[col] = pd.NA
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
        # Take new value when present; fall back to old when new is NaN/empty
        updated_common[col] = new_vals.where(new_vals.notna() & (new_vals.astype(str).str.strip() != ""), old_vals)
    # Preserve current master's vehicleType for common rows (codes T/M/TWT — see note above)
    updated_common["vehicleType"] = merged["vehicleType_old"]
    # Vehicle sub class and source_file are populated only on the new side
    # (the current master has them as NA from the reindex above), so take the _new value.
    updated_common["Vehicle sub class"] = merged["Vehicle sub class_new"]
    updated_common["source_file"] = merged["source_file_new"]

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

    # Build mismatch report (only the columns the user cares about, with _old/_new pairs)
    report_cols = ["_id"] + [f"{c}_{s}" for c in COMPARE_COLUMNS for s in ("old", "new")]
    mismatch_report = mismatches[report_cols].map(clean_illegal_chars) if not mismatches.empty else pd.DataFrame(columns=report_cols)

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
