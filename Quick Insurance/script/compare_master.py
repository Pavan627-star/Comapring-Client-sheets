"""Quick Insurance master comparison.

Compares the current Quick Insurance master against the monthly report files
(Jun / Jul), keyed on _id, and produces:

  * new rows        - _ids present in the reports but not in the current master
  * deleted rows    - _ids dropped from the master (see NEW_MASTERS_ARE_DELTA)
  * mismatch rows   - _ids present in both whose field values differ
  * updated master  - current master + new rows, with new values winning on
                      common rows, plus a "vehicleSubType" column carried over
                      from the report files
  * an xlsx comparison report with a summary sheet
"""

import os
import re

import pandas as pd
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter


CURRENT_MASTER = r"C:\Users\Mansi\Downloads\6294793c6c7454001eabb239 - 6294793c6c7454001eabb239.csv (4).csv"

NEW_MASTER_FILES = [
    r"C:\Users\Mansi\Downloads\Report October  (9).csv",
    r"C:\Users\Mansi\Downloads\Report (8) (1).csv",
]

OUTPUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "output")
SUFFIX = "2nd_Nov"

FINAL_CSV = os.path.join(OUTPUT_DIR, f"quick_insurance_updated_master_{SUFFIX}.csv")
NEW_ROWS_CSV = os.path.join(OUTPUT_DIR, f"quick_insurance_new_rows_{SUFFIX}.csv")
DELETED_ROWS_CSV = os.path.join(OUTPUT_DIR, f"quick_insurance_deleted_rows_{SUFFIX}.csv")
MISMATCH_CSV = os.path.join(OUTPUT_DIR, f"quick_insurance_mismatch_rows_{SUFFIX}.csv")
REPORT_XLSX = os.path.join(OUTPUT_DIR, f"quick_insurance_comparison_report_{SUFFIX}.xlsx")

# The Jun / Jul files are monthly *addition* reports, not full master dumps
# (302 rows vs 17,875 in the master, with zero _id overlap). Treating them as a
# full master would report every master row as deleted, so in delta mode rows
# missing from the reports are left untouched and deleted_rows stays empty.
# Flip to False when the new files really are complete master replacements.
NEW_MASTERS_ARE_DELTA = True

# Final master schema. "vehicleSubType" is new - it only exists in the report
# files and is blank for rows that were already in the current master.
# "source_file" records which input file each row's values came from.
MASTER_COLUMNS = [
    "_id", "make", "model", "variant", "cc", "fuel",
    "seatingCapacity", "gvw", "vehicleType", "vehicleSubType", "source_file",
]

COMPARE_COLUMNS = ["make", "model", "variant", "cc", "fuel",
                   "seatingCapacity", "gvw", "vehicleType"]

# Report header -> master column. Headers are matched case-insensitively after
# collapsing whitespace, so "Vehicle Type" / "vehicle type" both resolve.
COLUMN_MAP = {
    "_id": "_id",
    "make": "make",
    "model": "model",
    "variant": "variant",
    "cc": "cc",
    "fuel": "fuel",
    "fuel type": "fuel",
    "seatingcapacity": "seatingCapacity",
    "seating capacity": "seatingCapacity",
    "gvw": "gvw",
    "vehicletype": "vehicleType",
    "vehicle type": "vehicleType",
    "vehiclesubtype": "vehicleSubType",
    "vehicle sub-type": "vehicleSubType",
    "vehicle subtype": "vehicleSubType",
    "vehicle sub type": "vehicleSubType",
}


def canonicalize_columns(df, source_name):
    """Rename report headers onto the master schema via COLUMN_MAP."""
    rename_map = {}
    for col in df.columns:
        key = re.sub(r"\s+", " ", str(col)).strip().lower()
        if key in COLUMN_MAP:
            rename_map[col] = COLUMN_MAP[key]
        else:
            print(f"  [{source_name}] unmapped column ignored: {col!r}")
    return df.rename(columns=rename_map)


def clean_illegal_chars(val):
    """Strip control characters openpyxl refuses to write."""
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
            return re.sub(r"\s+", " ", v).strip().upper()
        return str(v)
    return series.map(_norm)


def content_key(df):
    """make|model|variant key, used to spot report rows that duplicate an
    existing master vehicle under a brand-new _id."""
    cols = ["make", "model", "variant"]
    return df[cols].apply(
        lambda r: "|".join(
            re.sub(r"\s+", " ", str(v)).strip().upper() if pd.notna(v) else "" for v in r
        ),
        axis=1,
    )


def load_and_combine_new_master(files):
    frames = []
    for f in files:
        name = os.path.basename(f)
        df = pd.read_csv(f, dtype=str) if f.lower().endswith(".csv") else pd.read_excel(f, dtype=str)
        df = canonicalize_columns(df, name)
        df["source_file"] = name
        # Drop columns that mapped onto the same target (e.g. both "fuel" and
        # "Fuel Type" present), keeping the first occurrence.
        df = df.loc[:, ~df.columns.duplicated()]
        keep = [c for c in MASTER_COLUMNS if c in df.columns]
        frames.append(df[keep])
        print(f"  Loaded {name}: {len(df)} rows")
    return pd.concat(frames, ignore_index=True)


def reindex_to_schema(df):
    """Ensure every master column exists, in order."""
    for col in MASTER_COLUMNS:
        if col not in df.columns:
            df[col] = pd.NA
    return df[MASTER_COLUMNS]


def color_mismatch_sheet(worksheet, df, cols_to_check):
    """Red-fill the _old/_new cell pairs that differ."""
    fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
    col_index = {name: i + 1 for i, name in enumerate(df.columns)}  # 1-based
    for col in cols_to_check:
        old_col, new_col = f"{col}_old", f"{col}_new"
        if old_col not in col_index or new_col not in col_index:
            continue
        old_letter = get_column_letter(col_index[old_col])
        new_letter = get_column_letter(col_index[new_col])
        old_norm = normalize_for_compare(df[old_col])
        new_norm = normalize_for_compare(df[new_col])
        for r in range(len(df)):
            if old_norm.iloc[r] != new_norm.iloc[r]:
                # +2 because row 1 is the header and openpyxl is 1-based
                worksheet[f"{old_letter}{r + 2}"].fill = fill
                worksheet[f"{new_letter}{r + 2}"].fill = fill


def run():
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    print("Loading current master...")
    current = pd.read_csv(CURRENT_MASTER, dtype=str)
    print(f"  Current master: {len(current)} rows")

    print("Loading and combining new master files...")
    new_master = load_and_combine_new_master(NEW_MASTER_FILES)
    print(f"  Combined new master: {len(new_master)} rows")

    print("Cleaning data...")
    current = canonicalize_columns(current, "current master")
    current = current.dropna(subset=["_id"]).copy()
    new_master = new_master.dropna(subset=["_id"]).copy()

    current["_id"] = current["_id"].astype(str).str.strip()
    new_master["_id"] = new_master["_id"].astype(str).str.strip()

    cur_dupes = int(current["_id"].duplicated().sum())
    new_dupes = int(new_master["_id"].duplicated().sum())
    if cur_dupes or new_dupes:
        print(f"  Dropping duplicate _ids - current: {cur_dupes}, reports: {new_dupes}")
    current = current.drop_duplicates(subset=["_id"], keep="first")
    # Files are listed oldest-first, so keep="last" lets the newest report win.
    new_master = new_master.drop_duplicates(subset=["_id"], keep="last")

    # Tag current-master rows with their origin too, so every row in the final
    # master says where its values came from.
    current["source_file"] = os.path.basename(CURRENT_MASTER)

    current = reindex_to_schema(current)
    new_master = reindex_to_schema(new_master)

    print("Identifying new, deleted, and common records...")
    new_only = new_master[~new_master["_id"].isin(current["_id"])].copy()
    missing_from_new = current[~current["_id"].isin(new_master["_id"])].copy()
    common_ids = current[current["_id"].isin(new_master["_id"])]["_id"]

    if NEW_MASTERS_ARE_DELTA:
        deleted_rows = missing_from_new.iloc[0:0].copy()  # empty, same schema
    else:
        deleted_rows = missing_from_new

    print(f"  New rows: {len(new_only)}")
    print(f"  Common rows: {len(common_ids)}")
    print(f"  Master _ids absent from the new files: {len(missing_from_new)}")
    print(f"  Deleted rows (delta mode={NEW_MASTERS_ARE_DELTA}): {len(deleted_rows)}")

    merged = current.merge(new_master, on="_id", how="inner", suffixes=("_old", "_new"))

    print("Detecting mismatches on common records...")
    mismatch_mask = pd.Series(False, index=merged.index)
    for col in COMPARE_COLUMNS:
        differs = normalize_for_compare(merged[f"{col}_old"]) != normalize_for_compare(merged[f"{col}_new"])
        mismatch_mask = mismatch_mask | differs
    mismatches = merged[mismatch_mask].copy()
    print(f"  Mismatched rows: {len(mismatches)}")

    print("Building updated master (new values win for common rows)...")
    updated_common = pd.DataFrame({"_id": merged["_id"]})
    for col in MASTER_COLUMNS:
        if col == "_id":
            continue
        new_vals = merged[f"{col}_new"]
        old_vals = merged[f"{col}_old"]
        # Take the new value when it is present; fall back to the old one when
        # the report leaves the field blank.
        has_new = new_vals.notna() & (new_vals.astype(str).str.strip() != "")
        updated_common[col] = new_vals.where(has_new, old_vals)

    # Rows only in the current master are carried through unchanged. Under
    # delta mode this includes everything the reports did not mention.
    kept_current = current if NEW_MASTERS_ARE_DELTA else current[current["_id"].isin(new_master["_id"])]
    kept_current = kept_current[~kept_current["_id"].isin(merged["_id"])]

    updated_master = pd.concat(
        [kept_current[MASTER_COLUMNS], updated_common[MASTER_COLUMNS], new_only[MASTER_COLUMNS]],
        ignore_index=True,
    )
    # Placeholder id columns required in the final master.
    updated_master["make_id"] = "NA"
    updated_master["model_id"] = "NA"

    print("Checking for report rows that duplicate an existing master vehicle...")
    master_keys = set(content_key(current))
    if new_only.empty:
        dup_content = new_only.copy()
    else:
        dup_content = new_only[content_key(new_only).isin(master_keys)].copy()
    print(f"  New _ids whose make|model|variant already exists in the master: {len(dup_content)}")

    print("Writing outputs...")
    updated_master = updated_master.map(clean_illegal_chars)
    new_only_out = new_only.map(clean_illegal_chars)
    deleted_out = deleted_rows.map(clean_illegal_chars)
    dup_content_out = dup_content.map(clean_illegal_chars)

    report_cols = ["_id"] + [f"{c}_{s}" for c in COMPARE_COLUMNS for s in ("old", "new")]
    if mismatches.empty:
        mismatch_report = pd.DataFrame(columns=report_cols)
    else:
        mismatch_report = mismatches[report_cols].map(clean_illegal_chars)

    updated_master.to_csv(FINAL_CSV, index=False)
    new_only_out.to_csv(NEW_ROWS_CSV, index=False)
    deleted_out.to_csv(DELETED_ROWS_CSV, index=False)
    mismatch_report.to_csv(MISMATCH_CSV, index=False)

    summary = pd.DataFrame(
        [
            ("Total rows in current master", len(current)),
            ("Total rows in new master", len(new_master)),
            ("New rows added", len(new_only)),
            ("Deleted rows", len(deleted_rows)),
            ("Common rows", len(common_ids)),
            ("Total rows in final master", len(updated_master)),
        ],
        columns=["metric", "value"],
    )

    with pd.ExcelWriter(REPORT_XLSX, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="summary", index=False)
        new_only_out.to_excel(writer, sheet_name="new_rows", index=False)
        deleted_out.to_excel(writer, sheet_name="deleted_rows", index=False)
        mismatch_report.to_excel(writer, sheet_name="mismatches", index=False)
        dup_content_out.to_excel(writer, sheet_name="possible_duplicates", index=False)
        if not mismatch_report.empty:
            color_mismatch_sheet(writer.sheets["mismatches"], mismatch_report, COMPARE_COLUMNS)

    print("\n--- Summary ---")
    for _, row in summary.iterrows():
        print(f"{row['metric']:<30}: {row['value']}")

    expected = len(current) - len(deleted_rows) + len(new_only)
    if len(updated_master) != expected:
        print(f"\n  !! updated master has {len(updated_master)} rows, expected {expected}"
              " - please investigate")

    print(f"\nUpdated master CSV : {FINAL_CSV}")
    print(f"New rows CSV       : {NEW_ROWS_CSV}")
    print(f"Deleted rows CSV   : {DELETED_ROWS_CSV}")
    print(f"Mismatch rows CSV  : {MISMATCH_CSV}")
    print(f"Comparison report  : {REPORT_XLSX}")


if __name__ == "__main__":
    run()
