"""
Shriram General - compare the current MMV master against the 5 new class-wise
masters and build the updated master.

Match key : new master "VEHICLE CODE"  <-->  current master "_id"

Column mapping (new master -> updated master):
    VEHICLE CODE                 -> _id
    MANF CODE                    -> make_id
    MANUFACTURER                 -> make
    Model / Variant Code         -> model_id
    Model Descp.                 -> model
    MAIN VARIANT                 -> variant
    Fuel Desc                    -> fuel
    CC                           -> cc
    GVW                          -> gvw
    SC (exc Driver) + Driver     -> seatingCapacity   (the two columns are added)
    Product Category             -> Product Category  (carried across as-is)
    <file name>                  -> source_file

Outputs (all in ./output):
    shriram_general_updated_master.csv - the new master
    new_rows.csv                       - ids only in the new masters
    deleted_rows.csv                   - ids only in the current master
    mismatch_rows.csv                  - one row per differing field (long form)
    mismatch_rows_wide.csv             - one row per id, current vs new side by side
    duplicate_ids_dropped.csv          - repeated VEHICLE CODE / _id rows that were dropped
    mismatch_report.txt                - human readable summary
"""

import os
from pathlib import Path

import pandas as pd

# --------------------------------------------------------------------------
# Paths
# --------------------------------------------------------------------------
CURRENT_MASTER = r"C:\Users\Mansi\Downloads\63b2813294f244001d55c800 - 63b2813294f244001d55c800.csv.csv"

NEW_MASTERS = [
    r"C:\Users\Mansi\Downloads\TRAILER MMV.xlsx",
    r"C:\Users\Mansi\Downloads\GCCV MMV.xlsx",
    r"C:\Users\Mansi\Downloads\PCCV MMV.xlsx",
    r"C:\Users\Mansi\Downloads\MISC-D MMV.xlsx",
    r"C:\Users\Mansi\Downloads\Two Wheeler MMV.xlsx",
]

OUTPUT_DIR = Path(__file__).resolve().parent / "output"

# --------------------------------------------------------------------------
# Schema
# --------------------------------------------------------------------------
# updated master column -> new master column ("" = derived / not mapped)
COLUMN_MAP = {
    "_id": "VEHICLE CODE",
    "make_id": "MANF CODE",
    "make": "MANUFACTURER",
    "model_id": "Model / Variant Code",
    "model": "Model Descp.",
    "variant": "MAIN VARIANT",
    "fuel": "Fuel Desc",
    "cc": "CC",
    "gvw": "GVW",
    "Product Category": "Product Category",
}

SEATING_PARTS = ["SC (exc Driver)", "Driver"]

# final column order of the updated master
MASTER_COLUMNS = [
    "_id",
    "make_id",
    "make",
    "model_id",
    "model",
    "variant",
    "fuel",
    "cc",
    "gvw",
    "seatingCapacity",
    "vehicleType",
    "Product Category",
    "source_file",
]

# fields that exist in BOTH masters, so they can actually be compared.
# make_id / model_id / Product Category are absent from the current master and
# vehicleType is absent from the new masters - none of those can be compared.
COMPARE_FIELDS = ["make", "model", "variant", "fuel", "cc", "gvw", "seatingCapacity"]

# compared as numbers, not text
NUMERIC_FIELDS = {"cc", "gvw", "seatingCapacity"}

CARRIED_OVER_TAG = "current_master (not in new files)"

# Mismatch categories - two patterns swamp the raw diff count and are not data
# drift, so they are labelled instead of being buried among the real changes.
CAT_VARIANT_CONVENTION = "variant_convention_change"
CAT_GVW_PLACEHOLDER = "gvw_placeholder_0_1_2"
CAT_DATA_CHANGE = "data_change"


def categorise(field: str, cur_row: dict, cur_val: str, new_val: str) -> str:
    """Label a differing field value.

    variant_convention_change - the current master's variant is a copy of its
        model, i.e. it was built from 'Model Descp.' rather than 'MAIN VARIANT'.
        Re-mapping variant to MAIN VARIANT changes these rows by definition.
    gvw_placeholder_0_1_2 - both sides are 0/1/2, i.e. placeholder values on a
        vehicle with no real gross weight rather than a genuine weight change.
    """
    if field == "variant" and cur_val.upper() == clean(cur_row.get("model", "")).upper():
        return CAT_VARIANT_CONVENTION
    if field == "gvw":
        left, right = as_float(cur_val), as_float(new_val)
        if left is not None and right is not None and left <= 2 and right <= 2:
            return CAT_GVW_PLACEHOLDER
    return CAT_DATA_CHANGE


# --------------------------------------------------------------------------
# Helpers
# --------------------------------------------------------------------------
def clean(value) -> str:
    """Trim whitespace/tabs/quotes and turn NaN-ish values into ''."""
    if value is None:
        return ""
    text = str(value).strip().strip('"').strip()
    if text.lower() in ("nan", "none", "nat", "<na>"):
        return ""
    return text


def clean_number(value) -> str:
    """Same as clean(), but 54000.0 -> '54000' so numbers read cleanly."""
    text = clean(value)
    if text == "":
        return ""
    try:
        number = float(text)
    except ValueError:
        return text
    return str(int(number)) if number.is_integer() else str(number)


def as_float(text):
    try:
        return float(text)
    except (TypeError, ValueError):
        return None


def values_differ(field: str, current: str, new: str) -> bool:
    """True when the two values genuinely disagree.

    A blank on either side is never a mismatch - it is a gap, not a conflict,
    and is handled separately when the updated master is built.
    """
    if current == "" or new == "":
        return False
    if field in NUMERIC_FIELDS:
        left, right = as_float(current), as_float(new)
        if left is not None and right is not None:
            return left != right
    return current.upper() != new.upper()


# --------------------------------------------------------------------------
# Load
# --------------------------------------------------------------------------
def load_current_master(path: str):
    df = pd.read_csv(path, dtype=str, encoding="utf-8-sig", keep_default_na=False)
    df.columns = df.columns.str.strip()

    rows, dropped, seen = [], [], set()
    for _, raw in df.iterrows():
        row = {
            "_id": clean(raw.get("_id")),
            "make": clean(raw.get("make")),
            "model": clean(raw.get("model")),
            "variant": clean(raw.get("variant")),
            "fuel": clean(raw.get("fuel")),
            "cc": clean_number(raw.get("cc")),
            "gvw": clean_number(raw.get("gvw")),
            "seatingCapacity": clean_number(raw.get("seatingCapacity")),
            "vehicleType": clean(raw.get("vehicleType")),
        }
        if row["_id"] == "":
            dropped.append({"source": "current_master", "reason": "blank _id", **row})
            continue
        if row["_id"] in seen:
            dropped.append({"source": "current_master", "reason": "repeated _id", **row})
            continue
        seen.add(row["_id"])
        rows.append(row)

    return {r["_id"]: r for r in rows}, len(df), dropped


def load_new_masters(paths):
    """Read every new master, map it onto the updated-master schema."""
    rows, dropped, seen, per_file = [], [], set(), {}

    for path in paths:
        file_name = os.path.basename(path)
        df = pd.read_excel(path, dtype=str)
        # the source headers carry trailing spaces ("MANF CODE ", "MANUFACTURER ")
        df.columns = df.columns.str.strip()

        missing = [c for c in list(COLUMN_MAP.values()) + SEATING_PARTS if c not in df.columns]
        if missing:
            raise KeyError(f"{file_name}: missing column(s) {missing}")

        per_file[file_name] = {"rows": len(df), "kept": 0, "duplicates": 0}

        for _, raw in df.iterrows():
            row = {}
            for out_col, src_col in COLUMN_MAP.items():
                value = raw.get(src_col)
                row[out_col] = clean_number(value) if out_col in ("cc", "gvw") else clean(value)

            # seatingCapacity = SC (exc Driver) + Driver
            parts = [as_float(clean_number(raw.get(c))) for c in SEATING_PARTS]
            known = [p for p in parts if p is not None]
            row["seatingCapacity"] = clean_number(sum(known)) if known else ""

            row["vehicleType"] = ""          # not present in the new masters
            row["source_file"] = file_name
            row["CLASS"] = clean(raw.get("CLASS"))

            if row["_id"] == "":
                dropped.append({"source": file_name, "reason": "blank VEHICLE CODE", **row})
                continue
            if row["_id"] in seen:
                dropped.append({"source": file_name, "reason": "repeated VEHICLE CODE", **row})
                per_file[file_name]["duplicates"] += 1
                continue
            seen.add(row["_id"])
            per_file[file_name]["kept"] += 1
            rows.append(row)

    return {r["_id"]: r for r in rows}, per_file, dropped


# --------------------------------------------------------------------------
# Compare
# --------------------------------------------------------------------------
def compare(current: dict, new: dict):
    new_rows = [new[i] for i in new if i not in current]
    deleted_rows = [current[i] for i in current if i not in new]
    common_ids = [i for i in new if i in current]

    mismatch_long, mismatch_wide, filled_from_current = [], [], []

    for vid in common_ids:
        cur_row, new_row = current[vid], new[vid]
        diffs = {}

        for field in COMPARE_FIELDS:
            cur_val, new_val = cur_row.get(field, ""), new_row.get(field, "")

            # new master has no value but the current master does -> keep the
            # current value instead of blanking the master, and log it.
            if new_val == "" and cur_val != "":
                filled_from_current.append(
                    {"_id": vid, "field": field, "kept_value": cur_val,
                     "source_file": new_row["source_file"]}
                )
                continue

            if values_differ(field, cur_val, new_val):
                diffs[field] = (cur_val, new_val)
                mismatch_long.append(
                    {
                        "_id": vid,
                        "field": field,
                        "current_master_value": cur_val,
                        "new_master_value": new_val,
                        "mismatch_category": categorise(field, cur_row, cur_val, new_val),
                        "source_file": new_row["source_file"],
                        "CLASS": new_row["CLASS"],
                        "make": new_row["make"],
                        "model": new_row["model"],
                        "variant": new_row["variant"],
                    }
                )

        if diffs:
            wide = {"_id": vid, "source_file": new_row["source_file"],
                    "CLASS": new_row["CLASS"],
                    "mismatched_fields": ", ".join(sorted(diffs)),
                    "mismatch_count": len(diffs)}
            for field in COMPARE_FIELDS:
                wide[f"current_{field}"] = cur_row.get(field, "")
                wide[f"new_{field}"] = new_row.get(field, "")
            mismatch_wide.append(wide)

    return new_rows, deleted_rows, common_ids, mismatch_long, mismatch_wide, filled_from_current


# --------------------------------------------------------------------------
# Build the updated master
# --------------------------------------------------------------------------
def build_updated_master(current: dict, new: dict):
    """New masters win on every mapped field.

    - id in both        -> new master values; blanks backfilled from the current
                           master; vehicleType carried over (not in new files).
    - id only in new    -> straight from the new master.
    - id only in current-> carried over untouched, tagged in source_file. The 5
                           new files cover Trailer/GCCV/PCCV/MISC-D/Two Wheeler
                           only, so these are out of scope, not deleted.
    """
    updated = []

    for vid, new_row in new.items():
        row = {col: new_row.get(col, "") for col in MASTER_COLUMNS}
        cur_row = current.get(vid)
        if cur_row:
            for field in COMPARE_FIELDS:
                if row[field] == "":
                    row[field] = cur_row.get(field, "")
            row["vehicleType"] = cur_row.get("vehicleType", "")
        updated.append(row)

    for vid, cur_row in current.items():
        if vid in new:
            continue
        row = {col: cur_row.get(col, "") for col in MASTER_COLUMNS}
        row["source_file"] = CARRIED_OVER_TAG
        updated.append(row)

    return updated


# --------------------------------------------------------------------------
# Write
# --------------------------------------------------------------------------
def write_csv(path: Path, rows, columns=None):
    if rows:
        df = pd.DataFrame(rows)
        df = df[columns] if columns else df
    else:
        df = pd.DataFrame(columns=columns or [])
    df.to_csv(path, index=False, encoding="utf-8-sig")
    print(f"  {path.name:42s} {len(df):>6} rows")


def write_report(path: Path, stats, per_file, mismatch_long, updated):
    field_counts = pd.Series([m["field"] for m in mismatch_long]).value_counts() \
        if mismatch_long else pd.Series(dtype=int)

    lines = []
    add = lines.append
    add("=" * 78)
    add("SHRIRAM GENERAL - MMV MASTER COMPARISON / MISMATCH REPORT")
    add("=" * 78)
    add("")
    add("Match key : new master 'VEHICLE CODE'  <-->  current master '_id'")
    add(f"Current master : {os.path.basename(CURRENT_MASTER)}")
    add("New masters    :")
    for name, info in per_file.items():
        add(f"    {name:26s} rows {info['rows']:>6}   kept {info['kept']:>6}"
            f"   duplicate codes dropped {info['duplicates']}")
    add("")
    add("-" * 78)
    add("1. ROW COUNTS")
    add("-" * 78)
    add(f"  Current master rows read              : {stats['current_rows_read']}")
    add(f"  Current master unique ids             : {stats['current_unique']}")
    add(f"  New masters rows read                 : {stats['new_rows_read']}")
    add(f"  New masters unique vehicle codes      : {stats['new_unique']}")
    add(f"  Duplicate / blank ids dropped         : {stats['dropped']}")
    add("")
    add("-" * 78)
    add("2. COMPARISON")
    add("-" * 78)
    add(f"  Matched ids (in both)                 : {stats['common']}")
    add(f"  NEW rows      (only in new masters)   : {stats['new_only']}")
    add(f"  DELETED rows  (only in current)       : {stats['deleted_only']}")
    add(f"  MISMATCH rows (matched, >=1 field differs) : {stats['mismatch_rows']}")
    add(f"  Identical rows (matched, no difference)    : "
        f"{stats['common'] - stats['mismatch_rows']}")
    add("")
    add("-" * 78)
    add("3. FIELD LEVEL MISMATCHES")
    add("-" * 78)
    add(f"  Total differing field values : {len(mismatch_long)}")
    for field in COMPARE_FIELDS:
        add(f"    {field:18s} : {int(field_counts.get(field, 0))}")
    add("")
    add("  By category:")
    cat_counts = pd.Series([m["mismatch_category"] for m in mismatch_long]).value_counts() \
        if mismatch_long else pd.Series(dtype=int)
    for cat, count in cat_counts.items():
        add(f"    {cat:26s} : {count}")
    add("")
    add(f"    {CAT_VARIANT_CONVENTION} - the current master's variant is a copy of")
    add("      its model, i.e. it was built from 'Model Descp.' and not from")
    add("      'MAIN VARIANT'. Mapping variant to MAIN VARIANT as requested changes")
    add("      these rows by definition - it is a convention change, not data drift.")
    add(f"    {CAT_GVW_PLACEHOLDER} - both sides are 0/1/2, i.e. placeholder")
    add("      weights on vehicles with no real GVW.")
    add(f"    {CAT_DATA_CHANGE} - genuine value changes. Review these.")
    add("")
    add("  Not comparable:")
    add("    make_id, model_id, Product Category - absent from the current master")
    add("    vehicleType                         - absent from the new masters")
    add("")
    add("-" * 78)
    add("4. GAPS (blank in new master, value kept from current master)")
    add("-" * 78)
    add(f"  Field values backfilled from the current master : {stats['filled_from_current']}")
    add("")
    add("-" * 78)
    add("5. UPDATED MASTER")
    add("-" * 78)
    add(f"  Total rows : {len(updated)}")
    for name, count in pd.Series([r["source_file"] for r in updated]).value_counts().items():
        add(f"    {name:42s} {count:>6}")
    add("")
    add("  Rules applied:")
    add("    - matched ids : new master values win; blanks backfilled from the")
    add("      current master; vehicleType carried over from the current master.")
    add("    - seatingCapacity = 'SC (exc Driver)' + 'Driver'.")
    add("    - ids only in the current master are KEPT (tagged")
    add(f"      '{CARRIED_OVER_TAG}' in source_file). The 5 new")
    add("      files cover Trailer/GCCV/PCCV/MISC-D/Two Wheeler only - private")
    add("      car ids are out of scope for this drop, not deleted. Review")
    add("      deleted_rows.csv and drop them separately if that is intended.")
    add("")
    add("=" * 78)

    text = "\n".join(lines)
    path.write_text(text, encoding="utf-8")
    print()
    print(text)


# --------------------------------------------------------------------------
def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    print("Reading current master ...")
    current, current_rows_read, current_dropped = load_current_master(CURRENT_MASTER)
    print(f"  {current_rows_read} rows, {len(current)} unique ids")

    print("Reading new masters ...")
    new, per_file, new_dropped = load_new_masters(NEW_MASTERS)
    new_rows_read = sum(i["rows"] for i in per_file.values())
    print(f"  {new_rows_read} rows, {len(new)} unique vehicle codes")

    print("Comparing ...")
    new_rows, deleted_rows, common_ids, mismatch_long, mismatch_wide, filled = compare(current, new)

    print("Building updated master ...")
    updated = build_updated_master(current, new)

    stats = {
        "current_rows_read": current_rows_read,
        "current_unique": len(current),
        "new_rows_read": new_rows_read,
        "new_unique": len(new),
        "dropped": len(current_dropped) + len(new_dropped),
        "common": len(common_ids),
        "new_only": len(new_rows),
        "deleted_only": len(deleted_rows),
        "mismatch_rows": len(mismatch_wide),
        "filled_from_current": len(filled),
    }

    print("Writing output ...")
    write_csv(OUTPUT_DIR / "shriram_general_updated_master.csv", updated, MASTER_COLUMNS)
    write_csv(OUTPUT_DIR / "new_rows.csv", new_rows, MASTER_COLUMNS + ["CLASS"])
    write_csv(OUTPUT_DIR / "deleted_rows.csv", deleted_rows,
              ["_id", "make", "model", "variant", "fuel", "cc", "gvw",
               "seatingCapacity", "vehicleType"])
    write_csv(OUTPUT_DIR / "mismatch_rows.csv", mismatch_long,
              ["_id", "field", "current_master_value", "new_master_value",
               "mismatch_category", "source_file", "CLASS", "make", "model", "variant"])
    write_csv(OUTPUT_DIR / "mismatch_rows_data_changes_only.csv",
              [m for m in mismatch_long if m["mismatch_category"] == CAT_DATA_CHANGE],
              ["_id", "field", "current_master_value", "new_master_value",
               "mismatch_category", "source_file", "CLASS", "make", "model", "variant"])
    wide_cols = ["_id", "source_file", "CLASS", "mismatched_fields", "mismatch_count"] + [
        f"{side}_{field}" for field in COMPARE_FIELDS for side in ("current", "new")
    ]
    write_csv(OUTPUT_DIR / "mismatch_rows_wide.csv", mismatch_wide, wide_cols)
    write_csv(OUTPUT_DIR / "values_kept_from_current_master.csv", filled,
              ["_id", "field", "kept_value", "source_file"])
    dropped_cols = ["source", "reason", "_id", "make", "model", "variant",
                    "fuel", "cc", "gvw", "seatingCapacity"]
    write_csv(OUTPUT_DIR / "duplicate_ids_dropped.csv",
              [{c: r.get(c, "") for c in dropped_cols} for r in current_dropped + new_dropped],
              dropped_cols)

    write_report(OUTPUT_DIR / "mismatch_report.txt", stats, per_file, mismatch_long, updated)


if __name__ == "__main__":
    main()
