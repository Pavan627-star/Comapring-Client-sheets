import pandas as pd
import re
import os
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter


CURRENT_MASTER = r"C:\Users\Mansi\Downloads\632e91e103edbd001d8e7d47 - 632e91e103edbd001d8e7d47.csv.csv"
NEW_MASTER = r"C:\Users\Mansi\Downloads\variant_master_2026_05_14_18_39_59.xlsx"

OUTPUT_DIR = r"C:\mapper\Comapring-Client-sheets\Enirmaan Management\output"
FINAL_CSV = os.path.join(OUTPUT_DIR, "updated_master_15th_May.csv")
REPORT_XLSX = os.path.join(OUTPUT_DIR, "updated_master_15th_May_comparison_report.xlsx")
NEW_ROWS_CSV = os.path.join(OUTPUT_DIR, "updated_master_15th_May_new_rows.csv")
DELETED_ROWS_CSV = os.path.join(OUTPUT_DIR, "updated_master_15th_May_deleted_rows.csv")
MISMATCH_CSV = os.path.join(OUTPUT_DIR, "updated_master_15th_May_mismatch_rows.csv")

# Master schema (current master columns)
MASTER_COLUMNS = ["_id", "make", "model", "variant", "fuel", "cc", "seatingCapacity"]

# New master -> current master column mapping
NEW_TO_OLD = {
    "Variant Id": "_id",
    "Make": "make",
    "Model": "model",
    "Variant Name": "variant",
    "Fuel Type": "fuel",
    "Cc": "cc",
    "Seating Capacity": "seatingCapacity",
}

COMPARE_COLUMNS = ["make", "model", "variant", "fuel", "cc", "seatingCapacity"]


def clean_illegal_chars(val):
    if isinstance(val, str):
        return re.sub(r"[\x00-\x1F\x7F]", "", val)
    return val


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
    """Apply red fill to _old/_new cell pairs that differ."""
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
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    print("Loading current master (CSV)...")
    current = pd.read_csv(CURRENT_MASTER)
    print(f"  Current master: {len(current)} rows, columns: {list(current.columns)}")

    print("Loading new master (XLSX)...")
    new_raw = pd.read_excel(NEW_MASTER)
    print(f"  New master raw: {len(new_raw)} rows, columns: {list(new_raw.columns)}")

    # Rename new master columns to match current master schema
    new_master = new_raw.rename(columns=NEW_TO_OLD)
    keep_cols = [c for c in MASTER_COLUMNS if c in new_master.columns]
    new_master = new_master[keep_cols]

    print("Cleaning data...")
    current = current.dropna(subset=["_id"]).copy()
    new_master = new_master.dropna(subset=["_id"]).copy()

    current["_id"] = current["_id"].astype(str).str.strip()
    new_master["_id"] = new_master["_id"].astype(str).str.strip()

    current = current.drop_duplicates(subset=["_id"], keep="first")
    new_master = new_master.drop_duplicates(subset=["_id"], keep="first")

    # Ensure both frames have all expected columns in the same order
    for col in MASTER_COLUMNS:
        if col not in current.columns:
            current[col] = pd.NA
        if col not in new_master.columns:
            new_master[col] = pd.NA
    current = current[MASTER_COLUMNS]
    new_master = new_master[MASTER_COLUMNS]

    print("Identifying new, deleted, and common records...")
    new_only = new_master[~new_master["_id"].isin(current["_id"])].copy()
    deleted_rows = current[~current["_id"].isin(new_master["_id"])].copy()
    common_ids = current[current["_id"].isin(new_master["_id"])]["_id"]
    print(f"  New rows    : {len(new_only)}")
    print(f"  Deleted rows: {len(deleted_rows)}")
    print(f"  Common rows : {len(common_ids)}")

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

    # Build mismatch report with _old/_new pairs
    report_cols = ["_id"] + [f"{c}_{s}" for c in COMPARE_COLUMNS for s in ("old", "new")]
    mismatch_report = (
        mismatches[report_cols].map(clean_illegal_chars)
        if not mismatches.empty
        else pd.DataFrame(columns=report_cols)
    )
    mismatch_report.to_csv(MISMATCH_CSV, index=False)

    with pd.ExcelWriter(REPORT_XLSX, engine="openpyxl") as writer:
        new_only_out.to_excel(writer, sheet_name="new_rows", index=False)
        deleted_out.to_excel(writer, sheet_name="deleted_rows", index=False)
        mismatch_report.to_excel(writer, sheet_name="mismatches", index=False)
        if not mismatch_report.empty:
            color_mismatch_sheet(writer.sheets["mismatches"], mismatch_report, COMPARE_COLUMNS)

    expected_rows = len(current) - len(deleted_rows) + len(new_only)
    print("\n--- Summary ---")
    print(f"Current master rows : {len(current)}")
    print(f"New master rows     : {len(new_master)}")
    print(f"New (added)         : {len(new_only)}")
    print(f"Deleted             : {len(deleted_rows)}")
    print(f"Mismatched (common) : {len(mismatches)}")
    print(f"Updated master rows : {len(updated_master)}  (expected {expected_rows})")
    print(f"\nUpdated master CSV : {FINAL_CSV}")
    print(f"New rows CSV       : {NEW_ROWS_CSV}")
    print(f"Deleted rows CSV   : {DELETED_ROWS_CSV}")
    print(f"Mismatch rows CSV  : {MISMATCH_CSV}")
    print(f"Comparison report  : {REPORT_XLSX}")


if __name__ == "__main__":
    run()
