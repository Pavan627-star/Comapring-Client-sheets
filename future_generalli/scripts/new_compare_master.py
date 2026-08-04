"""Compare the CA/SB vehicle master against the current master.

The new master is a DELTA workbook, not a full master pull. It carries two
update sheets (rows whose values should be pushed into the master) and two
delete sheets (VEHICLE_CODEs that must be dropped from the master).

Outputs (all under output/):
  new_rows_<TAG>.csv        - VEHICLE_CODEs in the update sheets not in current master
  deleted_rows_<TAG>.csv    - current-master rows removed via the delete sheets
  mismatch_rows_<TAG>.csv   - one row per (id, column) that differs
  mismatch_report_<TAG>.xlsx- summary + per-column mismatch sheets
  final_updated_master_<TAG>.csv - the rebuilt master, with source_file
"""

import numpy as np
import pandas as pd
from pathlib import Path

SCRIPTS_DIR = Path(__file__).parent
OUTPUT_DIR = SCRIPTS_DIR.parent / "output"

CURRENT_MASTER = Path(
    r"C:\Users\Mansi\Downloads\64635143de632b001e2b6df5 - 64635143de632b001e2b6df5.csv (2).csv"
)
NEW_MASTER = Path(r"C:\Users\Mansi\Downloads\CA  SB_Vehicle Master.xlsx")

TAG = "4th_Aug"

# Sheets whose rows update the master.
UPDATE_SHEETS = ["Taxi-Update as OSB", "SB-Update as CA"]
# Sheets whose VEHICLE_CODEs must be excluded from the final master.
DELETE_SHEETS = ["Delete_Taxi_Alreadu OSB present", "Delete_SB_OSB_Taxi Present"]

CURRENT_SOURCE = "current_master"

# New master column -> current master column
COLUMN_MAP = {
    "VEHICLE_CODE": "_id",
    "MAKE_CODE": "make_id",
    "MAKE": "make",
    "MODEL_CODE": "model_id",
    "MODEL": "model",
    "VEHICLE_SUBTYPE_CODE": "variant_id",
    "VEHICLE_SUBTYPE": "variant",
    "FUEL": "fuel",
    "CUBIC_CAPACITY": "cc",
    "VEHICLE_GVW": "gvw",
    "SEATS": "seatingCapacity",
    "VEHICLE_TYPE": "vehicleType",
}

MASTER_COLS = [
    "_id", "make", "make_id", "model", "model_id", "variant", "variant_id",
    "seatingCapacity", "cc", "fuel", "gvw", "vehicleType",
]
FINAL_COLS = MASTER_COLS + ["source_file"]

# Codes stored as integers in the master; the new master pads them with zeros.
NUMERIC_COLS = [
    "make_id", "model_id", "variant_id", "cc", "gvw", "seatingCapacity",
]

# Columns compared between the two masters.
COMPARE_COLS = [
    "make", "make_id", "model", "model_id", "variant", "variant_id",
    "seatingCapacity", "cc", "fuel", "gvw", "vehicleType",
]

FUEL_MAP = {
    "BATTERY(B)": "ELECTRIC",
    "BATTEY(B)": "ELECTRIC",  # typo in source data
    "PH": "PETROL/HYBRID",
    "DH": "DIESEL/HYBRID",
}

# VEHICLE_TYPE prefix -> (vehicleType, gvw). gvw=None keeps the source gvw.
# The master stores the short code, the new master the full description.
VEHICLE_RULES = {
    "PV": ("", 0),
    "PE": ("", 0),
    "HY": ("", 0),
    "TW": ("", 0),
    "3W": ("", 1),
    "CA": ("T", 0),
    "C2": ("T", 0),
    "C3": ("T", 0),
    "C4": ("TWT", 0),
    "QP": ("T", 0),
    "A1": ("", None),
    "A2": ("", None),
    "A3": ("", None),
    "M1": ("M", 2),
    "M2": ("M", 2),
    "B": ("M", 2),
    "CC": ("", 1),
    "CB": ("", 1),
    "AA": ("", 1),
}


def norm_numeric(df: pd.DataFrame) -> pd.DataFrame:
    """Strip zero-padding / decimals so codes compare as plain integers."""
    df = df.copy()
    for col in NUMERIC_COLS:
        num = pd.to_numeric(df[col], errors="coerce")
        df[col] = num.fillna(0).astype("int64").astype(str)
    return df


def norm_text(df: pd.DataFrame) -> pd.DataFrame:
    """Uppercase + collapse whitespace on the text columns, NaN -> ''."""
    df = df.copy()
    for col in ["make", "model", "variant", "fuel", "vehicleType"]:
        df[col] = (
            df[col].fillna("").astype(str)
            .str.strip().str.upper()
            .str.replace(r"\s+", " ", regex=True)
        )
    return df


def apply_vehicle_rules(df: pd.DataFrame) -> pd.DataFrame:
    """Translate the full VEHICLE_TYPE description into the master short code."""
    df = df.copy()
    prefix = (
        df["vehicleType"].astype(str).str.strip()
        .str.extract(r"^([A-Z0-9]+)", expand=False)
    )
    df["vehicleType_raw"] = df["vehicleType"]
    for pfx, (vtype, gvw) in VEHICLE_RULES.items():
        mask = prefix == pfx
        df.loc[mask, "vehicleType"] = vtype
        if gvw is not None:
            df.loc[mask, "gvw"] = str(gvw)
    return df


def load_current() -> pd.DataFrame:
    df = pd.read_csv(CURRENT_MASTER, dtype=str, encoding="latin1",
                     on_bad_lines="skip")
    df.columns = df.columns.str.strip()
    missing = [c for c in MASTER_COLS if c not in df.columns]
    if missing:
        raise KeyError(f"current master missing columns: {missing}")

    df = df[MASTER_COLS].copy()
    df["_id"] = df["_id"].fillna("").astype(str).str.strip()
    df = df[~df["_id"].isin(["", "nan", "NaN", "None"])]

    df = norm_numeric(norm_text(df))
    before = len(df)
    df = df.drop_duplicates(subset=["_id"], keep="last")
    if before != len(df):
        print(f"  current master: dropped {before - len(df):,} duplicate _id rows")
    return df.reset_index(drop=True)


def read_sheet(sheet: str) -> pd.DataFrame:
    """Read one new-master sheet, mapped to master columns and cleaned."""
    raw = pd.read_excel(NEW_MASTER, sheet_name=sheet, dtype=str)
    raw.columns = raw.columns.str.strip()

    missing = [c for c in COLUMN_MAP if c not in raw.columns]
    if missing:
        raise KeyError(f"sheet '{sheet}' missing columns: {missing}")

    df = raw[list(COLUMN_MAP)].rename(columns=COLUMN_MAP)
    # fillna before astype: pandas StringDtype keeps NA through astype(str),
    # so a bare astype(str) lets blank rows through the filter below.
    df["_id"] = df["_id"].fillna("").astype(str).str.strip()

    # These sheets contain blank filler rows and repeated header rows.
    junk = df["_id"].isin(["", "nan", "NaN", "None", "VEHICLE_CODE"])
    if junk.any():
        print(f"  {sheet}: dropped {int(junk.sum())} blank/header row(s)")
    df = df[~junk].copy()

    df = norm_text(df)
    # The new master uses short fuel codes (PH, DH); the master spells them out.
    df["fuel"] = df["fuel"].replace(FUEL_MAP)
    df = apply_vehicle_rules(df)
    df = norm_numeric(df)

    df["source_file"] = sheet

    before = len(df)
    df = df.drop_duplicates(subset=["_id"], keep="last")
    if before != len(df):
        print(f"  {sheet}: dropped {before - len(df):,} duplicate VEHICLE_CODE row(s)")
    return df.reset_index(drop=True)


def build_mismatches(current: pd.DataFrame, new: pd.DataFrame) -> pd.DataFrame:
    """Long-format mismatches: one row per (id, column) that differs."""
    merged = current.merge(new, on="_id", suffixes=("_current", "_new"))
    if merged.empty:
        return pd.DataFrame(columns=[
            "_id", "make", "model", "variant", "column",
            "current_value", "new_value", "source_file",
        ])

    records = []
    for col in COMPARE_COLS:
        cur_v = merged[f"{col}_current"].fillna("").astype(str)
        new_v = merged[f"{col}_new"].fillna("").astype(str)
        diff = merged[cur_v != new_v]
        if diff.empty:
            continue
        records.append(pd.DataFrame({
            "_id": diff["_id"].values,
            "make": diff["make_current"].values,
            "model": diff["model_current"].values,
            "variant": diff["variant_current"].values,
            "column": col,
            "current_value": diff[f"{col}_current"].fillna("").astype(str).values,
            "new_value": diff[f"{col}_new"].fillna("").astype(str).values,
            "vehicleType_raw_new": diff["vehicleType_raw"].values,
            "source_file": diff["source_file"].values,
        }))

    if not records:
        return pd.DataFrame(columns=[
            "_id", "make", "model", "variant", "column",
            "current_value", "new_value", "source_file",
        ])
    out = pd.concat(records, ignore_index=True)
    return out.sort_values(["_id", "column"]).reset_index(drop=True)


def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    print("Loading current master ...")
    current = load_current()
    print(f"  {len(current):,} rows")

    print("Loading new master update sheets ...")
    updates = pd.concat([read_sheet(s) for s in UPDATE_SHEETS], ignore_index=True)
    dup_across = updates["_id"].duplicated(keep=False)
    if dup_across.any():
        print(f"  WARNING: {int(dup_across.sum())} VEHICLE_CODEs appear in more "
              f"than one update sheet; keeping the last occurrence")
    updates = updates.drop_duplicates(subset=["_id"], keep="last").reset_index(drop=True)
    print(f"  {len(updates):,} update rows")

    print("Loading new master delete sheets ...")
    deletes = pd.concat([read_sheet(s) for s in DELETE_SHEETS], ignore_index=True)
    deletes = deletes.drop_duplicates(subset=["_id"], keep="last").reset_index(drop=True)
    delete_ids = set(deletes["_id"])
    print(f"  {len(delete_ids):,} unique VEHICLE_CODEs marked for deletion")

    current_ids = set(current["_id"])

    # An id in both an update sheet and a delete sheet: deletion wins.
    conflicts = sorted(set(updates["_id"]) & delete_ids)
    if conflicts:
        print(f"  WARNING: {len(conflicts)} id(s) in both update and delete "
              f"sheets -> deleted, not updated")
        updates = updates[~updates["_id"].isin(delete_ids)].copy()

    # --- New rows: in the update sheets but not in the current master --------
    new_rows = updates[~updates["_id"].isin(current_ids)].copy()

    # --- Deleted rows: current-master rows hit by the delete sheets ----------
    deleted_rows = current[current["_id"].isin(delete_ids)].copy()
    deleted_rows["deleted_via_sheet"] = deleted_rows["_id"].map(
        deletes.set_index("_id")["source_file"]
    )
    # Delete ids that were not in the master at all (nothing to remove).
    delete_not_found = sorted(delete_ids - current_ids)

    # --- Mismatches on the overlap ------------------------------------------
    overlap = updates[updates["_id"].isin(current_ids)].copy()
    mismatches = build_mismatches(current, overlap)

    print()
    print(f"New rows        : {len(new_rows):,}")
    print(f"Deleted rows    : {len(deleted_rows):,} "
          f"({len(delete_not_found):,} delete ids not present in master)")
    print(f"Mismatch rows   : {mismatches['_id'].nunique():,} ids / "
          f"{len(mismatches):,} field differences")
    if not mismatches.empty:
        print("  by column:", mismatches["column"].value_counts().to_dict())

    # --- Build the final master --------------------------------------------
    # Start from the current master, apply the update-sheet values to the
    # overlapping ids, append genuinely new rows, then drop the delete ids.
    final = current.copy()
    final["source_file"] = CURRENT_SOURCE
    final = final.set_index("_id")

    upd = overlap.set_index("_id")
    for col in COMPARE_COLS + ["source_file"]:
        final.loc[upd.index, col] = upd[col]

    final = final.reset_index()
    if not new_rows.empty:
        final = pd.concat([final, new_rows[FINAL_COLS]], ignore_index=True)

    before = len(final)
    final = final[~final["_id"].isin(delete_ids)].copy()
    print(f"Removed via delete sheets: {before - len(final):,} rows")

    final = final.drop_duplicates(subset=["_id"], keep="first")
    final = final[FINAL_COLS].reset_index(drop=True)
    print(f"Final master    : {len(final):,} rows "
          f"({len(final) - len(current):+,} vs current)")

    # --- Write outputs ------------------------------------------------------
    new_csv = OUTPUT_DIR / f"new_rows_{TAG}.csv"
    del_csv = OUTPUT_DIR / f"deleted_rows_{TAG}.csv"
    mis_csv = OUTPUT_DIR / f"mismatch_rows_{TAG}.csv"
    report_xlsx = OUTPUT_DIR / f"mismatch_report_{TAG}.xlsx"
    final_csv = OUTPUT_DIR / f"final_updated_master_{TAG}.csv"

    new_rows.to_csv(new_csv, index=False)
    deleted_rows.to_csv(del_csv, index=False)
    mismatches.to_csv(mis_csv, index=False)
    final.to_csv(final_csv, index=False)

    summary = pd.DataFrame([
        ("current master rows", len(current)),
        ("update sheet rows", len(updates)),
        ("delete sheet unique ids", len(delete_ids)),
        ("new rows (not in current master)", len(new_rows)),
        ("deleted rows (removed from master)", len(deleted_rows)),
        ("delete ids not found in master", len(delete_not_found)),
        ("ids with at least one mismatch", mismatches["_id"].nunique()),
        ("total field mismatches", len(mismatches)),
        ("matched ids with no change",
         len(overlap) - mismatches["_id"].nunique()),
        ("final master rows", len(final)),
    ], columns=["metric", "value"])

    by_column = (
        mismatches["column"].value_counts()
        .rename_axis("column").reset_index(name="mismatch_count")
        if not mismatches.empty else
        pd.DataFrame(columns=["column", "mismatch_count"])
    )

    with pd.ExcelWriter(report_xlsx, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="summary", index=False)
        by_column.to_excel(writer, sheet_name="mismatch_by_column", index=False)
        mismatches.to_excel(writer, sheet_name="mismatch_rows", index=False)
        new_rows.to_excel(writer, sheet_name="new_rows", index=False)
        deleted_rows.to_excel(writer, sheet_name="deleted_rows", index=False)
        pd.DataFrame({"_id": delete_not_found}).to_excel(
            writer, sheet_name="delete_ids_not_found", index=False)
        for col in COMPARE_COLS:
            sub = mismatches[mismatches["column"] == col]
            if not sub.empty:
                sub.to_excel(writer, sheet_name=f"mm_{col}"[:31], index=False)

    print()
    for p in (new_csv, del_csv, mis_csv, report_xlsx, final_csv):
        print(f"Saved: {p}")


if __name__ == "__main__":
    main()
