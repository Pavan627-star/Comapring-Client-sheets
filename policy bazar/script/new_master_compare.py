"""
Compare the current Policy Bazar master with the new PB master on _id.

- Current master _id values for commercial vehicles carry a "CV_" prefix
  (e.g. CV_1). The new PB master uses the bare number (PBVehicleId = 1).
  Comparison is done on the id WITHOUT the CV_ prefix.
- The current master also contains non-CV rows (private car / two-wheeler,
  ids without CV_). Their numeric ids overlap with CV ids but are different
  vehicles, so they are NOT compared against the PB master. They are kept
  unchanged in the final master.
- Final master keeps the CV_ prefix on ids; new ids also get CV_ (the whole
  PB master is commercial vehicles) -- controlled by ADD_CV_PREFIX_TO_NEW_IDS.

Outputs (in OUTPUT_DIR):
  PB_master_difference_report.xlsx  -> Summary / Added Rows / Deleted Rows /
                                       Changed Fields / Changed Rows
  PB_master_updated.csv             -> final updated master
"""

import os
import re

import pandas as pd

# ============================================================
# CONFIG
# ============================================================

CURRENT_MASTER = r"C:\Users\Mansi\Downloads\6549e32b59ec090027ee04f3 - 6549e32b59ec090027ee04f3.csv.csv"
NEW_MASTER = r"C:\Users\Mansi\Downloads\PB master.xlsx"

OUTPUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "output")
REPORT_FILE = os.path.join(OUTPUT_DIR, "PB_master_difference_report.xlsx")
UPDATED_MASTER_FILE = os.path.join(OUTPUT_DIR, "PB_master_updated.csv")

CV_PREFIX = "CV_"
ADD_CV_PREFIX_TO_NEW_IDS = True

# current master column -> new master column
COLUMN_MAP = {
    "_id": "PBVehicleId",
    "make": "manufacturername",
    "make_id": "vehiclemakeid",
    "model": "modelname",
    "model_id": "pbmodelid",
    "variant": "variantname",
    "cc": "CubicCapacity",
    "seatingCapacity": "SeatingCapacity",
    "gvw": "GrossVehicleWeight",
    "vehicleType": "subclassname",
}

# extra columns from the new master added to the final master
EXTRA_COLUMNS = ["ClassFullName", "className"]

# fuel is not in the mapping: existing rows keep their fuel,
# new rows get it from this new-master column
NEW_ROW_FUEL_SOURCE = "FuelTypeName"

COMPARE_COLUMNS = [c for c in COLUMN_MAP if c != "_id"]

FINAL_COLUMNS = [
    "_id", "make", "make_id", "model", "model_id", "variant", "fuel",
    "cc", "gvw", "seatingCapacity", "vehicleType",
] + EXTRA_COLUMNS


# ============================================================
# HELPERS
# ============================================================

def clean_value(value):
    """Trim, blank out NaN-like values, turn Excel floats like 5400.0 into 5400."""
    if pd.isna(value):
        return ""
    value = str(value).strip()
    if value.lower() in ("nan", "none", "null"):
        return ""
    if re.fullmatch(r"-?\d+\.0+", value):
        value = value.split(".")[0]
    return value


def strip_cv(value):
    return re.sub(rf"^{CV_PREFIX}", "", value, flags=re.IGNORECASE)


def load_masters():
    current = pd.read_csv(CURRENT_MASTER, dtype=str, keep_default_na=False)
    new = pd.read_excel(NEW_MASTER, dtype=str, keep_default_na=False)
    current = current.apply(lambda col: col.map(clean_value))
    new = new.apply(lambda col: col.map(clean_value))

    missing = [c for c in list(COLUMN_MAP.values()) + EXTRA_COLUMNS if c not in new.columns]
    if missing:
        raise KeyError(f"New master is missing columns: {missing}")
    for col in FINAL_COLUMNS:
        if col not in current.columns and col not in EXTRA_COLUMNS:
            current[col] = ""
    return current, new


def new_master_in_current_format(new):
    """Rename new master columns to the current master's names."""
    out = pd.DataFrame({cur: new[src] for cur, src in COLUMN_MAP.items()})
    for col in EXTRA_COLUMNS:
        out[col] = new[col]
    out["fuel"] = new[NEW_ROW_FUEL_SOURCE] if NEW_ROW_FUEL_SOURCE in new.columns else ""
    out["key"] = out["_id"]
    return out


# ============================================================
# MAIN
# ============================================================

def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    current, new_raw = load_masters()
    new = new_master_in_current_format(new_raw)

    is_cv = current["_id"].str.upper().str.startswith(CV_PREFIX.upper())
    current_cv = current[is_cv].copy()
    current_other = current[~is_cv].copy()
    current_cv["key"] = current_cv["_id"].map(strip_cv)

    # duplicate checks
    dup_cur = current_cv[current_cv["key"].duplicated(keep=False)]
    dup_new = new[new["key"].duplicated(keep=False)]
    if len(dup_cur) or len(dup_new):
        print(f"WARNING: duplicate ids -> current CV: {len(dup_cur)}, new: {len(dup_new)} (first kept)")
    current_cv = current_cv.drop_duplicates("key", keep="first")
    new = new.drop_duplicates("key", keep="first")

    cur_keys, new_keys = set(current_cv["key"]), set(new["key"])
    added_keys = new_keys - cur_keys
    deleted_keys = cur_keys - new_keys
    common_keys = cur_keys & new_keys

    print("--- Comparison (CV_ prefix ignored) ---")
    print(f"Current master rows         : {len(current)}")
    print(f"  CV_ rows (compared)       : {len(current_cv)}")
    print(f"  non-CV rows (kept as-is)  : {len(current_other)}")
    print(f"New master rows             : {len(new)}")
    print(f"Added ids                   : {len(added_keys)}")
    print(f"Deleted ids                 : {len(deleted_keys)}")
    print(f"Common ids                  : {len(common_keys)}")

    # ---------------- added / deleted rows ----------------
    added_rows = new_raw[new_raw["PBVehicleId"].isin(added_keys)].copy()
    added_rows.insert(0, "_id (final)",
                      (CV_PREFIX if ADD_CV_PREFIX_TO_NEW_IDS else "") + added_rows["PBVehicleId"])
    deleted_rows = current_cv[current_cv["key"].isin(deleted_keys)].drop(columns="key")

    # ---------------- field-level differences ----------------
    merged = current_cv.merge(new, on="key", how="inner", suffixes=("_old", "_new"))
    long_diffs = []
    changed_mask = pd.Series(False, index=merged.index)
    for col in COMPARE_COLUMNS:
        old, newv = merged[f"{col}_old"], merged[f"{col}_new"]
        diff = old != newv
        changed_mask |= diff
        if diff.any():
            long_diffs.append(pd.DataFrame({
                "_id": merged.loc[diff, "_id_old"],
                "PBVehicleId": merged.loc[diff, "key"],
                "column": col,
                "new_master_column": COLUMN_MAP[col],
                "old_value": old[diff],
                "new_value": newv[diff],
            }))
    changed_fields = (pd.concat(long_diffs, ignore_index=True) if long_diffs else
                      pd.DataFrame(columns=["_id", "PBVehicleId", "column", "new_master_column",
                                            "old_value", "new_value"]))

    side_cols = ["_id_old"] + [f"{c}_{s}" for c in COMPARE_COLUMNS for s in ("old", "new")]
    changed_rows = merged.loc[changed_mask, side_cols].rename(columns={"_id_old": "_id"})
    changed_rows.insert(1, "changed_columns", merged.loc[changed_mask].apply(
        lambda r: ", ".join(c for c in COMPARE_COLUMNS if r[f"{c}_old"] != r[f"{c}_new"]), axis=1))

    col_summary = changed_fields["column"].value_counts().reindex(COMPARE_COLUMNS, fill_value=0)
    print(f"Common ids with changes     : {int(changed_mask.sum())}")
    print(col_summary.to_string())

    # ---------------- final master ----------------
    # common CV rows: take values from new master (fallback to old if new is blank), keep CV_ id + old fuel
    updated = merged[["_id_old", "fuel_old"]].rename(columns={"_id_old": "_id", "fuel_old": "fuel"})
    for col in COMPARE_COLUMNS:
        updated[col] = merged[f"{col}_new"].where(merged[f"{col}_new"] != "", merged[f"{col}_old"])
    for col in EXTRA_COLUMNS:
        updated[col] = merged[col]

    # new rows
    added_final = new[new["key"].isin(added_keys)].drop(columns="key").copy()
    if ADD_CV_PREFIX_TO_NEW_IDS:
        added_final["_id"] = CV_PREFIX + added_final["_id"]

    # non-CV rows untouched (no class info)
    other_final = current_other.copy()
    for col in EXTRA_COLUMNS:
        other_final[col] = ""

    final_master = pd.concat(
        [other_final[FINAL_COLUMNS], updated[FINAL_COLUMNS], added_final[FINAL_COLUMNS]],
        ignore_index=True,
    )
    # deleted CV rows are dropped (they are not in `updated`)
    assert not final_master["_id"].duplicated().any(), "duplicate _id in final master"

    # ---------------- write outputs ----------------
    summary = pd.DataFrame({
        "Metric": [
            "Current master rows", "Current CV_ rows (compared)", "Current non-CV rows (kept unchanged)",
            "New master rows", "Added rows", "Deleted rows", "Common rows",
            "Common rows with changes", "Final master rows",
        ] + [f"Changed: {c}" for c in COMPARE_COLUMNS],
        "Value": [
            len(current), len(current_cv), len(current_other), len(new),
            len(added_keys), len(deleted_keys), len(common_keys),
            int(changed_mask.sum()), len(final_master),
        ] + col_summary.tolist(),
    })

    with pd.ExcelWriter(REPORT_FILE, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        added_rows.to_excel(writer, sheet_name="Added Rows", index=False)
        deleted_rows.to_excel(writer, sheet_name="Deleted Rows", index=False)
        changed_fields.to_excel(writer, sheet_name="Changed Fields", index=False)
        changed_rows.to_excel(writer, sheet_name="Changed Rows", index=False)

    final_master.to_csv(UPDATED_MASTER_FILE, index=False)

    print("-" * 40)
    print(f"Report        : {REPORT_FILE}")
    print(f"Updated master: {UPDATED_MASTER_FILE} ({len(final_master)} rows)")


if __name__ == "__main__":
    main()
