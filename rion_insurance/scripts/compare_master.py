"""
compare_master.py
=================
Compares the CURRENT mapper master (CSV) against a NEW vehicle master (Excel),
matching on the vehicle id:

    current_master._id   <-->   new_master["Vehicle Code"]

It produces:
  1. new_rows.csv        - ids present in NEW but missing from CURRENT (additions)
  2. deleted_rows.csv    - ids present in CURRENT but missing from NEW (deletions)
  3. mismatch_rows.csv   - ids present in BOTH whose mapped values differ
  4. mismatch_report.txt - human readable summary of the comparison
  5. updated_master.csv  - the new, fully-updated master (mapped columns + ProductGroup)

Column mapping (final master column : new master column):
    _id             : Vehicle Code
    make            : Make
    model           : Model
    variant         : Variant
    fuel            : Fuel Type
    cc              : Cubic Capacity
    seatingcapacity : Seating Capacity
    gvw             : Gross Vehicle Weight
    no_of_wheels    : No Of Wheels
    ProductGroup    : ProductGroup   (new column added to the final master)
"""

import os
import pandas as pd
import numpy as np

# --------------------------------------------------------------------------- #
# Configuration
# --------------------------------------------------------------------------- #
CURRENT_MASTER_PATH = r"C:\Users\Mansi\Downloads\68a2cbdd4f9aa70028eae271 - 68a2cbdd4f9aa70028eae271.csv.csv"
NEW_MASTER_PATH = r"C:\Users\Mansi\Downloads\Rion-Vehicle-Masters-Zoop-Mapping_03Jul2026.xlsx"

OUTPUT_DIR = "output"

# final master column  ->  new master column
COLUMN_MAP = {
    "_id": "Vehicle Code",
    "make": "Make",
    "model": "Model",
    "variant": "Variant",
    "fuel": "Fuel Type",
    "cc": "Cubic Capacity",
    "seatingcapacity": "Seating Capacity",
    "gvw": "Gross Vehicle Weight",
    "no_of_wheels": "No Of Wheels",
    "ProductGroup": "ProductGroup",
}

# Fields that are compared to decide whether a common id is a "mismatch".
# (id and ProductGroup are excluded: id is the key, ProductGroup only exists
#  in the new master so there is nothing to compare it against.)
COMPARE_FIELDS = ["make", "model", "variant", "fuel", "cc", "seatingcapacity", "gvw", "no_of_wheels"]

# Fields that should be compared as numbers rather than strings.
NUMERIC_FIELDS = {"cc", "seatingcapacity", "gvw", "no_of_wheels"}


# --------------------------------------------------------------------------- #
# Loading
# --------------------------------------------------------------------------- #
def load_current(path):
    df = pd.read_csv(path)
    print(f"Current master loaded : {len(df):>6} rows  ({os.path.basename(path)})")
    return df


def load_new(path):
    df = pd.read_excel(path)
    print(f"New master loaded     : {len(df):>6} rows  ({os.path.basename(path)})")
    return df


def map_new_master(new_df):
    """Rename the new master columns to the final master schema."""
    rename_map = {src: dst for dst, src in COLUMN_MAP.items() if src in new_df.columns}
    mapped = new_df.rename(columns=rename_map)
    # keep only the columns we care about (in the desired order)
    keep = [c for c in COLUMN_MAP.keys() if c in mapped.columns]
    return mapped[keep].copy()


# --------------------------------------------------------------------------- #
# Normalisation helpers (used only for comparison, not for output)
# --------------------------------------------------------------------------- #
def norm_string(series):
    """Normalise a text column for tolerant comparison."""
    return (
        series.astype("string")
        .str.strip()
        .str.upper()
        .str.replace(r"\s+", " ", regex=True)
        .fillna("")
    )


def norm_numeric(series):
    """Normalise a numeric column for comparison (NaN -> sentinel)."""
    return pd.to_numeric(series, errors="coerce")


def values_differ(field, cur_val, new_val):
    """Return True if the two values for a field are meaningfully different."""
    if field in NUMERIC_FIELDS:
        a = pd.to_numeric(cur_val, errors="coerce")
        b = pd.to_numeric(new_val, errors="coerce")
        if pd.isna(a) and pd.isna(b):
            return False
        return a != b
    # string comparison
    a = "" if pd.isna(cur_val) else str(cur_val).strip().upper()
    b = "" if pd.isna(new_val) else str(new_val).strip().upper()
    a = " ".join(a.split())
    b = " ".join(b.split())
    return a != b


# --------------------------------------------------------------------------- #
# Comparison
# --------------------------------------------------------------------------- #
def compare(current_df, new_mapped):
    current_ids = set(current_df["_id"])
    new_ids = set(new_mapped["_id"])

    ids_added = new_ids - current_ids       # in new only  -> new rows
    ids_deleted = current_ids - new_ids     # in current only -> deleted rows
    ids_common = current_ids & new_ids       # in both -> candidates for mismatch

    # ---- new rows (full new-master record for the added ids) ----------------
    new_rows = new_mapped[new_mapped["_id"].isin(ids_added)].copy()

    # ---- deleted rows (full current-master record for removed ids) ----------
    deleted_rows = current_df[current_df["_id"].isin(ids_deleted)].copy()

    # ---- mismatches (field-by-field over common ids) ------------------------
    cur_common = (
        current_df[current_df["_id"].isin(ids_common)]
        .drop_duplicates(subset=["_id"])
        .set_index("_id")
    )
    new_common = (
        new_mapped[new_mapped["_id"].isin(ids_common)]
        .drop_duplicates(subset=["_id"])
        .set_index("_id")
    )
    new_common = new_common.reindex(cur_common.index)

    mismatch_records = []
    for field in COMPARE_FIELDS:
        if field not in cur_common.columns or field not in new_common.columns:
            continue
        if field in NUMERIC_FIELDS:
            a = norm_numeric(cur_common[field])
            b = norm_numeric(new_common[field])
            diff_mask = ~((a == b) | (a.isna() & b.isna()))
        else:
            a = norm_string(cur_common[field])
            b = norm_string(new_common[field])
            diff_mask = a != b
        for vid in cur_common.index[diff_mask]:
            mismatch_records.append(
                {
                    "_id": vid,
                    "field": field,
                    "current_value": cur_common.at[vid, field],
                    "new_value": new_common.at[vid, field],
                }
            )

    mismatch_long = pd.DataFrame(
        mismatch_records, columns=["_id", "field", "current_value", "new_value"]
    )

    # A wide, side-by-side view of every id that has at least one mismatch.
    mismatch_ids = sorted(mismatch_long["_id"].unique()) if not mismatch_long.empty else []
    mismatch_wide_rows = []
    for vid in mismatch_ids:
        row = {"_id": vid}
        changed = mismatch_long.loc[mismatch_long["_id"] == vid, "field"].tolist()
        row["changed_fields"] = ", ".join(changed)
        for field in COMPARE_FIELDS:
            row[f"current_{field}"] = cur_common.at[vid, field] if field in cur_common.columns else np.nan
            row[f"new_{field}"] = new_common.at[vid, field] if field in new_common.columns else np.nan
        mismatch_wide_rows.append(row)
    mismatch_wide = pd.DataFrame(mismatch_wide_rows)

    stats = {
        "current_total": len(current_df),
        "new_total": len(new_mapped),
        "added": len(ids_added),
        "deleted": len(ids_deleted),
        "common": len(ids_common),
        "mismatched_ids": len(mismatch_ids),
        "mismatched_fields": len(mismatch_long),
        "field_breakdown": mismatch_long["field"].value_counts().to_dict()
        if not mismatch_long.empty
        else {},
    }

    return new_rows, deleted_rows, mismatch_long, mismatch_wide, stats


# --------------------------------------------------------------------------- #
# Reporting / output
# --------------------------------------------------------------------------- #
def write_report(stats, path):
    lines = []
    lines.append("=" * 60)
    lines.append("           MASTER COMPARISON — MISMATCH REPORT")
    lines.append("=" * 60)
    lines.append("")
    lines.append(f"Current master rows        : {stats['current_total']}")
    lines.append(f"New master rows            : {stats['new_total']}")
    lines.append("-" * 60)
    lines.append(f"New rows (added)           : {stats['added']}")
    lines.append(f"Deleted rows (removed)     : {stats['deleted']}")
    lines.append(f"Common ids (in both)       : {stats['common']}")
    lines.append(f"Mismatched ids             : {stats['mismatched_ids']}")
    lines.append(f"Total field mismatches     : {stats['mismatched_fields']}")
    lines.append("-" * 60)
    lines.append("Field-level mismatch breakdown:")
    if stats["field_breakdown"]:
        for field, count in sorted(
            stats["field_breakdown"].items(), key=lambda x: x[1], reverse=True
        ):
            lines.append(f"    {field:<18}: {count}")
    else:
        lines.append("    (no field mismatches)")
    lines.append("=" * 60)
    report = "\n".join(lines)

    with open(path, "w", encoding="utf-8") as fh:
        fh.write(report + "\n")
    print("\n" + report)


def build_updated_master(new_mapped):
    """The updated master = the new master mapped to the final schema."""
    final_cols = [c for c in COLUMN_MAP.keys()]  # includes ProductGroup
    updated = new_mapped.copy()
    for col in final_cols:
        if col not in updated.columns:
            updated[col] = np.nan
    return updated[final_cols]


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #
def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    print("--- Loading ---")
    current_df = load_current(CURRENT_MASTER_PATH)
    new_df = load_new(NEW_MASTER_PATH)
    new_mapped = map_new_master(new_df)

    print("\n--- Comparing ---")
    new_rows, deleted_rows, mismatch_long, mismatch_wide, stats = compare(
        current_df, new_mapped
    )

    # ---- write CSV outputs --------------------------------------------------
    new_rows_path = os.path.join(OUTPUT_DIR, "new_rows_06_July.csv")
    deleted_rows_path = os.path.join(OUTPUT_DIR, "deleted_rows_06_July.csv")
    mismatch_long_path = os.path.join(OUTPUT_DIR, "mismatch_rows_06_July.csv")
    mismatch_wide_path = os.path.join(OUTPUT_DIR, "mismatch_rows_wide_06_July.csv")
    report_path = os.path.join(OUTPUT_DIR, "mismatch_report_06_July.txt")
    updated_master_path = os.path.join(OUTPUT_DIR, "updated_master_06_July.csv")

    new_rows.to_csv(new_rows_path, index=False)
    deleted_rows.to_csv(deleted_rows_path, index=False)
    mismatch_long.to_csv(mismatch_long_path, index=False)
    mismatch_wide.to_csv(mismatch_wide_path, index=False)

    updated_master = build_updated_master(new_mapped)
    updated_master.to_csv(updated_master_path, index=False)

    write_report(stats, report_path)

    print("\n--- Files written ---")
    for p in [
        new_rows_path,
        deleted_rows_path,
        mismatch_long_path,
        mismatch_wide_path,
        report_path,
        updated_master_path,
    ]:
        print(f"    {p}")
    print(f"\nUpdated master rows        : {len(updated_master)}")


if __name__ == "__main__":
    main()
