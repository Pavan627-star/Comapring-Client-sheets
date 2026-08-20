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

Derived column (not present in the new master):
    vehicleType     : derived from ProductGroup / no_of_wheels (see
                      VEHICLE_TYPE_RULES below).  The same rules also
                      overwrite `gvw` for some product groups.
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

# Column derived by the ProductGroup rules (does not exist in the new master).
VEHICLE_TYPE_COL = "vehicleType"

# Final master column order (mapped columns + the derived vehicleType).
FINAL_COLUMNS = [
    "_id",
    "make",
    "model",
    "variant",
    "fuel",
    "cc",
    "seatingcapacity",
    "gvw",
    "no_of_wheels",
    VEHICLE_TYPE_COL,
    "ProductGroup",
]

# ProductGroup driven rules for vehicleType / gvw.
#   vehicleType : None  -> blank
#   gvw         : None  -> keep the value coming from the new master
VEHICLE_TYPE_RULES = {
    "PVT":     {"vehicleType": None,  "gvw": 0},
    "GCV":     {"vehicleType": None,  "gvw": None},
    "MISCD":   {"vehicleType": "M",   "gvw": 2},
    "TRAILER": {"vehicleType": None,  "gvw": None},
    "TW":      {"vehicleType": None,  "gvw": 0},
}

# PCV is split further on the number of wheels.
#   (predicate on no_of_wheels)            -> vehicleType, gvw
PCV_WHEEL_RULES = [
    (lambda wheels: wheels == 2,  {"vehicleType": "TWT", "gvw": 0}),
    (lambda wheels: wheels == 3,  {"vehicleType": None,  "gvw": 1}),
    (lambda wheels: wheels >= 4,  {"vehicleType": "T",   "gvw": 0}),
]


# Fields that are compared to decide whether a common id is a "mismatch".
# (id and ProductGroup are excluded: id is the key, ProductGroup only exists
#  in the new master so there is nothing to compare it against.)
COMPARE_FIELDS = [
    "make",
    "model",
    "variant",
    "fuel",
    "cc",
    "seatingcapacity",
    "gvw",
    "no_of_wheels",
    VEHICLE_TYPE_COL,
]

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
# ProductGroup driven vehicleType / gvw rules
# --------------------------------------------------------------------------- #
def apply_vehicle_rules(df):
    """Derive `vehicleType` and correct `gvw` from ProductGroup / no_of_wheels.

        PVT                      -> vehicleType = blank , gvw = 0
        GCV                      -> vehicleType = blank , gvw unchanged
        MISCD                    -> vehicleType = M     , gvw = 2
        TRAILER                  -> vehicleType = blank , gvw unchanged
        TW                       -> vehicleType = blank , gvw = 0
        PCV & no_of_wheels == 2  -> vehicleType = TWT   , gvw = 0
        PCV & no_of_wheels == 3  -> vehicleType = blank , gvw = 1
        PCV & no_of_wheels >= 4  -> vehicleType = T     , gvw = 0
    """
    df = df.copy()

    if "ProductGroup" not in df.columns:
        print("WARNING: no ProductGroup column - vehicleType rules skipped.")
        df[VEHICLE_TYPE_COL] = np.nan
        return df

    # blank by default (object dtype so the codes below can be stored);
    # only the rules below fill it in
    df[VEHICLE_TYPE_COL] = pd.Series(np.nan, index=df.index, dtype="object")

    group = df["ProductGroup"].astype("string").str.strip().str.upper()
    wheels = pd.to_numeric(df.get("no_of_wheels"), errors="coerce")

    def _apply(mask, rule):
        if not mask.any():
            return
        vehicle_type = rule["vehicleType"]
        df.loc[mask, VEHICLE_TYPE_COL] = vehicle_type if vehicle_type else np.nan
        if rule["gvw"] is not None:
            df.loc[mask, "gvw"] = rule["gvw"]

    # ---- group-only rules --------------------------------------------------
    for product_group, rule in VEHICLE_TYPE_RULES.items():
        _apply(group == product_group, rule)

    # ---- PCV: also depends on the number of wheels --------------------------
    is_pcv = group == "PCV"
    for predicate, rule in PCV_WHEEL_RULES:
        _apply(is_pcv & predicate(wheels).fillna(False), rule)

    # ---- report anything the rules did not cover ----------------------------
    known = set(VEHICLE_TYPE_RULES) | {"PCV"}
    unknown = sorted(set(group.dropna().unique()) - known)
    if unknown:
        print(f"WARNING: ProductGroup values with no rule (left untouched): {unknown}")
    pcv_no_wheels = int((is_pcv & wheels.isna()).sum())
    if pcv_no_wheels:
        print(f"WARNING: {pcv_no_wheels} PCV rows have no no_of_wheels - vehicleType left blank.")

    counts = df[VEHICLE_TYPE_COL].fillna("(blank)").value_counts()
    for value, count in counts.items():
        print(f"    vehicleType {value:<8}: {count}")

    return df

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
    """The updated master = the new master mapped to the final schema.

    `new_mapped` is expected to already carry the rule-derived vehicleType
    and corrected gvw (see apply_vehicle_rules).
    """
    updated = new_mapped.copy()
    for col in FINAL_COLUMNS:
        if col not in updated.columns:
            updated[col] = np.nan
    return updated[FINAL_COLUMNS]


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #
def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    print("--- Loading ---")
    current_df = load_current(CURRENT_MASTER_PATH)
    new_df = load_new(NEW_MASTER_PATH)
    new_mapped = map_new_master(new_df)

    print("\n--- Applying ProductGroup vehicleType / gvw rules ---")
    new_mapped = apply_vehicle_rules(new_mapped)

    print("\n--- Comparing ---")
    new_rows, deleted_rows, mismatch_long, mismatch_wide, stats = compare(
        current_df, new_mapped
    )

    # ---- write CSV outputs --------------------------------------------------
    new_rows_path = os.path.join(OUTPUT_DIR, "new_rows_06_July_new.csv")
    deleted_rows_path = os.path.join(OUTPUT_DIR, "deleted_rows_06_July_new.csv")
    mismatch_long_path = os.path.join(OUTPUT_DIR, "mismatch_rows_06_July_new.csv")
    mismatch_wide_path = os.path.join(OUTPUT_DIR, "mismatch_rows_wide_06_July_new.csv")
    report_path = os.path.join(OUTPUT_DIR, "mismatch_report_06_July_new.txt")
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
