


import pandas as pd
import os
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# --- CONFIGURATION ---
CURRENT_MASTER_FILE = r"C:\Users\Mansi\Downloads\64004eaa880c92001d10de09 - 64004eaa880c92001d10de09.csv.csv"
NEW_MASTER_FILE = r"C:\Users\Mansi\Downloads\Reliance_new_master.xlsx"

FINAL_MASTER_OUTPUT = "reliance_updated_master_29_april.csv"
DELETED_RECORDS_FILE = "reliance_deleted_records_29_april.csv"
NEW_RECORDS_FILE = "reliance_new_records_29_april.csv"
MISMATCH_REPORT_FILE = "reliance_mismatch_report_29_april.xlsx"

# Mapping: current_master_column -> new_master_column
COLUMN_MAPPING = {
    "_id": "Model_ID_PK",
    "make": "Make_Name",
    "make_id": "Make_id_pk",
    "model": "Model_Name",
    "model_id": "Model_Tac_Code",
    "variant": "Variance",
    "fuel": "Operated_By",
    "cc": "CC",
    "gvw": "Gross_Weight",
    "seatingCapacity": "Seating_Capacity",
    "min_seatingCapacity": "Min_Seating_Capacity",
    "max_seatingCapacity": "Max_Seating_Capacity",
    "vehicleType": "Veh_Type_Name",
    "wheels": "Wheels",
    # vehicleSubCategory is intentionally NOT taken from the new master.
    # It is always sourced from the current master via _id lookup (see process()).
}


def normalize(val):
    """Normalize a value for comparison so 1 == 1.0 and trailing whitespace doesn't matter."""
    if pd.isna(val):
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def process():
    if not os.path.exists(CURRENT_MASTER_FILE):
        print(f"Error: current master not found at {CURRENT_MASTER_FILE}")
        return
    if not os.path.exists(NEW_MASTER_FILE):
        print(f"Error: new master not found at {NEW_MASTER_FILE}")
        return

    current_master = pd.read_csv(CURRENT_MASTER_FILE, dtype=str, keep_default_na=False, na_values=[""])
    new_master = pd.read_excel(NEW_MASTER_FILE, dtype=str)

    print(f"Loaded current master: {len(current_master)} records")
    print(f"Loaded new master:     {len(new_master)} records")

    current_cols = list(current_master.columns)
    print(f"Current master columns: {current_cols}")

    # Ensure 'wheels' is part of the output schema (sourced from new master).
    # Insert after vehicleType if present, else append.
    if "wheels" not in current_cols:
        if "vehicleType" in current_cols:
            current_cols.insert(current_cols.index("vehicleType") + 1, "wheels")
        else:
            current_cols.append("wheels")

    # Build the new master subset, renamed to current-master column names
    rename_map = {v: k for k, v in COLUMN_MAPPING.items()}
    new_master_subset_cols = [c for c in COLUMN_MAPPING.values() if c in new_master.columns]
    missing_in_new = [c for c in COLUMN_MAPPING.values() if c not in new_master.columns]
    if missing_in_new:
        print(f"Warning: these mapped columns are missing in new master: {missing_in_new}")

    new_master_subset = new_master[new_master_subset_cols].rename(columns=rename_map).copy()
    # Attach source_file from the new master (if present)
    if "source_file" in new_master.columns:
        new_master_subset["source_file"] = new_master["source_file"].values
    else:
        new_master_subset["source_file"] = ""

    # Drop duplicate IDs in new master (keep first)
    before_dedup = len(new_master_subset)
    new_master_subset = new_master_subset.drop_duplicates(subset=["_id"], keep="first")
    if before_dedup != len(new_master_subset):
        print(f"Note: dropped {before_dedup - len(new_master_subset)} duplicate _id rows from new master")

    # --- Identify deleted, new, and matched ids ---
    current_ids = set(current_master["_id"].dropna().astype(str))
    new_ids = set(new_master_subset["_id"].dropna().astype(str))

    deleted_ids = current_ids - new_ids
    added_ids = new_ids - current_ids
    common_ids = current_ids & new_ids

    print(f"Deleted records (in current, not in new): {len(deleted_ids)}")
    print(f"New records     (in new, not in current): {len(added_ids)}")
    print(f"Common records:                            {len(common_ids)}")

    # --- Save deleted records (rows from current master) ---
    deleted_df = current_master[current_master["_id"].astype(str).isin(deleted_ids)].copy()
    deleted_df.to_csv(DELETED_RECORDS_FILE, index=False)
    print(f"Saved deleted records -> {DELETED_RECORDS_FILE}")

    # --- Save new records (rows from new master, mapped) ---
    new_records_df = new_master_subset[new_master_subset["_id"].astype(str).isin(added_ids)].copy()
    # Order columns: all current master columns + source_file. Missing cols (e.g.
    # vehicleSubCategory, which we don't take from the new master) are blank.
    output_cols = list(current_cols) + ["source_file"]
    new_records_df = new_records_df.reindex(columns=output_cols)
    new_records_df.to_csv(NEW_RECORDS_FILE, index=False)
    print(f"Saved new records     -> {NEW_RECORDS_FILE}")

    # --- Build the final updated master ---
    # Values come from the new master for all mapped columns.
    # vehicleSubCategory is NEVER taken from the new master — it is always looked up
    # from the current master by _id. New records (not in current master) get empty.
    final_master = new_master_subset.copy()

    if "vehicleSubCategory" in current_master.columns:
        current_sub_lookup = current_master.drop_duplicates("_id").set_index("_id")["vehicleSubCategory"]
        final_master["vehicleSubCategory"] = final_master["_id"].astype(str).map(current_sub_lookup)
    else:
        final_master["vehicleSubCategory"] = pd.NA

    # Where new master's seatingCapacity is 0, use the current master's value (matched on _id).
    if "seatingCapacity" in current_master.columns:
        current_seat_lookup = current_master.drop_duplicates("_id").set_index("_id")["seatingCapacity"]

        def _is_zero(v):
            if pd.isna(v):
                return False
            try:
                return float(v) == 0
            except (TypeError, ValueError):
                return False

        zero_mask = final_master["seatingCapacity"].apply(_is_zero) & final_master["_id"].astype(str).isin(current_ids)
        final_master.loc[zero_mask, "seatingCapacity"] = (
            final_master.loc[zero_mask, "_id"].map(current_seat_lookup)
        )
        print(f"Replaced seatingCapacity from current master for {int(zero_mask.sum())} records where new master had 0.")

    # Final column order: same as current master + source_file
    final_cols = list(current_cols)
    if "source_file" not in final_cols:
        final_cols = final_cols + ["source_file"]

    # Ensure all final cols exist
    for c in final_cols:
        if c not in final_master.columns:
            final_master[c] = ""

    final_master = final_master[final_cols]
    final_master.to_csv(FINAL_MASTER_OUTPUT, index=False)
    print(f"Saved updated master  -> {FINAL_MASTER_OUTPUT} ({len(final_master)} records)")

    # --- Build mismatch report (records in both but with at least one differing value) ---
    generate_mismatch_report(current_master, new_master_subset, common_ids, current_cols)


def generate_mismatch_report(current_master, new_master_subset, common_ids, current_cols):
    print(f"Building mismatch report -> {MISMATCH_REPORT_FILE}")

    cur = current_master[current_master["_id"].astype(str).isin(common_ids)].copy()
    new = new_master_subset[new_master_subset["_id"].astype(str).isin(common_ids)].copy()

    cur = cur.set_index("_id")
    new = new.set_index("_id")

    # Columns to compare = mapped columns present in both, excluding _id
    compare_cols = [
        c for c in COLUMN_MAPPING.keys()
        if c != "_id" and c in cur.columns and c in new.columns
    ]

    rows = []
    mismatch_flags = []  # parallel list of dicts marking which side differs per col
    for _id in cur.index.intersection(new.index):
        cur_row = cur.loc[_id]
        new_row = new.loc[_id]
        # If duplicate _id in either side, .loc returns DataFrame — take first
        if isinstance(cur_row, pd.DataFrame):
            cur_row = cur_row.iloc[0]
        if isinstance(new_row, pd.DataFrame):
            new_row = new_row.iloc[0]

        diffs = {}
        for col in compare_cols:
            old_val = cur_row.get(col)
            new_val = new_row.get(col)
            if normalize(old_val) != normalize(new_val):
                diffs[col] = (old_val, new_val)

        if diffs:
            row = {"_id": _id}
            for col in compare_cols:
                row[f"{col}_old"] = cur_row.get(col)
                row[f"{col}_new"] = new_row.get(col)
            row["source_file"] = new_row.get("source_file", "")
            rows.append(row)
            mismatch_flags.append({col: (col in diffs) for col in compare_cols})

    if not rows:
        print("No mismatches found between common records.")
        # Still write an empty file with headers for consistency
        empty_cols = ["_id"] + [f"{c}_{s}" for c in compare_cols for s in ("old", "new")] + ["source_file"]
        pd.DataFrame(columns=empty_cols).to_excel(MISMATCH_REPORT_FILE, sheet_name="Mismatch", index=False)
        return

    df = pd.DataFrame(rows)
    # Order columns: _id, then col_old/col_new pairs in mapping order, then source_file
    ordered = ["_id"]
    for col in compare_cols:
        ordered += [f"{col}_old", f"{col}_new"]
    ordered += ["source_file"]
    df = df.reindex(columns=ordered)

    with pd.ExcelWriter(MISMATCH_REPORT_FILE, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Mismatch", index=False)
        ws = writer.sheets["Mismatch"]

        yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        header = [cell.value for cell in ws[1]]

        for i, flags in enumerate(mismatch_flags):
            excel_row = i + 2  # 1-based + header
            for col, is_diff in flags.items():
                if not is_diff:
                    continue
                for suffix in ("old", "new"):
                    name = f"{col}_{suffix}"
                    if name in header:
                        ws.cell(row=excel_row, column=header.index(name) + 1).fill = yellow

    print(f"Mismatch report saved with {len(df)} differing records.")


if __name__ == "__main__":
    process()
