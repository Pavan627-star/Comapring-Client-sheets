"""
Reliance master update - 28th August.

Builds the updated Reliance master from three new Reliance master exports plus the
current master, and produces deleted / new / mismatch reports.

Successor to script_reliance.py (multi-file support) and
reliance_update_29_april.py (report structure + vehicleSubCategory carry-over).
"""

import os

import numpy as np
import pandas as pd
from openpyxl.styles import PatternFill

# --- CONFIGURATION ---

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CURRENT_MASTER_FILE = os.path.join(BASE_DIR, "reliance current master.csv")

# Each new master export, with the sheet that holds the data.
NEW_MASTER_FILES = [
    {"key": "PCV_MISCD", "path": "PCV MISCD Master 28th August.xlsx", "sheet": "sheet"},
    {"key": "PVT_CAR", "path": "Pvt Car Master 28th August.xlsx", "sheet": "sheet"},
    {"key": "GCV_TW", "path": "GCV TW Master 28th August.xlsx", "sheet": "Sheet1"},
]

FINAL_MASTER_OUTPUT = os.path.join(BASE_DIR, "reliance_updated_master_28_august.csv")
DELETED_RECORDS_FILE = os.path.join(BASE_DIR, "reliance_deleted_records_28_august.csv")
NEW_RECORDS_FILE = os.path.join(BASE_DIR, "reliance_new_records_28_august.csv")
MISMATCH_REPORT_FILE = os.path.join(BASE_DIR, "reliance_mismatch_report_28_august.xlsx")

# Mapping: current_master_column -> new_master_column
# vehicleType and gvw are DERIVED, not copied - see derive_vehicle_type() / derive_gvw().
# vehicleSubCategory is NEVER taken from the new master - it is always looked up
# from the current master by _id (the values there are a curated taxonomy that
# does not exist in the Reliance exports).
COLUMN_MAPPING = {
    "_id": "Model_ID_PK",
    "make": "Make_Name",
    "make_id": "Make_id_pk",       # absent from the Pvt Car export - see PVT_CAR_MAKE_ID
    "model": "Model_Name",
    "model_id": "Model_Tac_Code",
    "variant": "Variance",
    "fuel": "Operated_By",
    "cc": "CC",
    "gvw": "Gross_Weight",         # only kept as-is for GCV - see derive_gvw()
    "seatingCapacity": "Seating_Capacity",
    "min_seatingCapacity": "Min_Seating_Capacity",
    "max_seatingCapacity": "Max_Seating_Capacity",
}

# Helper columns pulled from the new master for derivations only (not output as-is).
DERIVE_COLUMNS = ["Veh_Type_Name", "Wheels", "Veh_Sub_Type_Name"]

# Where the export reports 0 for these, fall back to the current master's value so a
# blank stays blank instead of being overwritten with 0.
SEATING_COLUMNS = ["seatingCapacity", "min_seatingCapacity", "max_seatingCapacity"]

# Free-text columns that get leading/trailing whitespace trimmed.
TEXT_COLUMNS = ["make", "model", "variant"]

# The current master stores literal "NA" as make_id for every Pvt. Car row, and the
# Pvt Car export has no Make_id_pk column at all. Keep that convention.
PVT_CAR_MAKE_ID = "NA"

# Reliance's Operated_By vocabulary -> the fuel vocabulary the current master uses.
FUEL_NORMALIZATION = {
    "BATTERY OPERATED": "ELECTRIC",
    "PETROL+CNG": "CNG",
    "PETROL+LPG": "LPG",
}

# Round CC to this many decimals before comparing/writing, to kill float noise
# like 37.79999923706055 vs 37.79999924.
CC_DECIMALS = 3


# --- HELPERS ---

def to_float(val):
    """float(val), but only for real finite numbers - 'INFINITY' and 'NaN' are model
    names in this data, not numbers, so they must come back as NaN."""
    try:
        f = float(val)
    except (TypeError, ValueError):
        return np.nan
    return f if np.isfinite(f) else np.nan


def normalize(val):
    """Normalize a value for comparison so 1 == 1.0 and whitespace does not matter."""
    if pd.isna(val):
        return ""
    s = str(val).strip()
    f = to_float(s)
    if np.isnan(f):
        return s
    return str(int(f)) if f == int(f) else str(round(f, CC_DECIMALS))


def clean_number(val, decimals=None):
    """Render a numeric-looking string without the trailing '.0' Excel adds."""
    if pd.isna(val):
        return ""
    f = to_float(val)
    if np.isnan(f):
        return str(val).strip()
    if decimals is not None:
        f = round(f, decimals)
    return str(int(f)) if f == int(f) else str(f)


def derive_vehicle_type(veh_type, wheels):
    """
    Map the Reliance Veh_Type_Name (+ Wheels) to the current master's vehicleType code.

    Verified against all 53,919 records common to the current master and the new
    exports - this reproduces the existing vehicleType with zero exceptions:
        Misc-D                       -> "M"    (5,403 records)
        PCV  & 2 wheels              -> "TWT"  (1,453 records - Veh_Sub_Type_Name C4)
        PCV  & 3 wheels              -> ""     (827 records - C1B / C3 auto-rickshaws)
        PCV  & 4+ wheels             -> "T"    (10,825 records)
        Pvt. Car / GCV / Two-Wheeler -> ""
    """
    vt = "" if pd.isna(veh_type) else str(veh_type).strip()
    if vt == "Misc-D":
        return "M"
    if vt == "PCV":
        w = to_float(wheels)
        if w == 2:
            return "TWT"
        if w == 3:
            return ""
        return "T"
    # Pvt. Car, GCV, Two-Wheeler and anything unexpected.
    return ""


def derive_gvw(veh_type, wheels, gross_weight):
    """
    Derive the current master's gvw from the Reliance export.

    gvw in this master is a CATEGORY CODE, not a weight - except for GCV, where it
    is the real weight taken straight from the export. Verified against all 53,919
    common records; every category below holds exactly ONE distinct value, with
    zero exceptions:

        Misc-D                 -> 2   (5,403 records, all gvw=2)
        PCV  & 3 wheels        -> 1   (827 records,   all gvw=1)  vehicleType ""
        PCV  & 2 wheels (TWT)  -> 0   (1,453 records, all gvw=0)
        PCV  & 4+ wheels (T)   -> 0   (10,825 records, all gvw=0)
        Pvt. Car               -> 0   (13,520 records, all gvw=0)
        Two-Wheeler            -> 0   (7,129 records,  all gvw=0)
        GCV -> Gross_Weight as-is from the export (14,762 records, 839 distinct
               values; the export has a real weight for every GCV row - no blanks,
               no zeros - and matches the current master on all 14,762).
    """
    vt = "" if pd.isna(veh_type) else str(veh_type).strip()
    if vt == "GCV":
        return clean_number(gross_weight)
    if vt == "Misc-D":
        return "2"
    if vt == "PCV" and to_float(wheels) == 3:
        return "1"
    # PCV 2W / PCV 4W+ / Pvt. Car / Two-Wheeler and anything unexpected.
    return "0"


def normalize_fuel(val):
    if pd.isna(val):
        return ""
    s = str(val).strip().upper()
    return FUEL_NORMALIZATION.get(s, s)


# --- LOAD ---

def load_new_masters():
    """Read every configured export, map the columns, and stack them."""
    frames = []
    for cfg in NEW_MASTER_FILES:
        path = cfg["path"] if os.path.isabs(cfg["path"]) else os.path.join(BASE_DIR, cfg["path"])
        if not os.path.exists(path):
            print(f"  ! File not found for '{cfg['key']}': {path} - skipping.")
            continue

        raw = pd.read_excel(path, sheet_name=cfg["sheet"], dtype=str)
        print(f"  {cfg['key']:10s} {len(raw):6d} rows  <- {os.path.basename(path)} [{cfg['sheet']}]")

        missing = [c for c in COLUMN_MAPPING.values() if c not in raw.columns]
        if missing:
            print(f"    ! mapped columns missing in this file: {missing}")
        missing_derive = [c for c in DERIVE_COLUMNS if c not in raw.columns]
        if missing_derive:
            print(f"    ! derivation columns missing in this file: {missing_derive}")

        out = pd.DataFrame(index=raw.index)
        for target, source in COLUMN_MAPPING.items():
            out[target] = raw[source] if source in raw.columns else pd.NA
        for c in DERIVE_COLUMNS:
            out[c] = raw[c] if c in raw.columns else pd.NA
        out["source_file"] = cfg["key"]
        frames.append(out)

    if not frames:
        return pd.DataFrame()

    combined = pd.concat(frames, ignore_index=True)

    before = len(combined)
    combined = combined.drop_duplicates(subset=["_id"], keep="first")
    if before != len(combined):
        print(f"  Note: dropped {before - len(combined)} duplicate _id rows across the exports.")

    return combined


# --- MAIN ---

def process():
    if not os.path.exists(CURRENT_MASTER_FILE):
        print(f"Error: current master not found at {CURRENT_MASTER_FILE}")
        return

    current_master = pd.read_csv(
        CURRENT_MASTER_FILE, dtype=str, keep_default_na=False, na_values=[""]
    )
    print(f"Loaded current master: {len(current_master)} records")
    print(f"Current master columns: {list(current_master.columns)}\n")

    print("Loading new master exports:")
    new_master = load_new_masters()
    if new_master.empty:
        print("No new master files were loaded. Exiting.")
        return
    print(f"  Combined new master:   {len(new_master)} unique records\n")

    current_cols = list(current_master.columns)

    # --- Derivations / normalizations on the new master ---

    # vehicleType from Veh_Type_Name + Wheels.
    new_master["vehicleType"] = [
        derive_vehicle_type(vt, w)
        for vt, w in zip(new_master["Veh_Type_Name"], new_master["Wheels"])
    ]

    # gvw is a category code everywhere except GCV - see derive_gvw().
    new_master["gvw"] = [
        derive_gvw(vt, w, g)
        for vt, w, g in zip(new_master["Veh_Type_Name"], new_master["Wheels"], new_master["gvw"])
    ]

    # make_id: the Pvt Car export has no Make_id_pk; the current master uses "NA".
    pvt_mask = new_master["Veh_Type_Name"].fillna("").str.strip() == "Pvt. Car"
    fill_mask = pvt_mask & new_master["make_id"].isna()
    new_master.loc[fill_mask, "make_id"] = PVT_CAR_MAKE_ID
    print(f"make_id: set to '{PVT_CAR_MAKE_ID}' for {int(fill_mask.sum())} Pvt. Car records "
          f"(no Make_id_pk column in that export).")

    # fuel vocabulary.
    fuel_before = new_master["fuel"].fillna("").str.strip().str.upper()
    new_master["fuel"] = new_master["fuel"].map(normalize_fuel)
    changed = fuel_before != new_master["fuel"]
    if changed.any():
        pairs = pd.Series(
            list(zip(fuel_before[changed], new_master["fuel"][changed]))
        ).value_counts().to_dict()
        print(f"fuel: normalized {int(changed.sum())} values -> "
              f"{ {f'{a} -> {b}': n for (a, b), n in pairs.items()} }")

    # Trim stray leading/trailing whitespace the exports carry (e.g. make 'VIJAYA ').
    # The current master is trimmed, so without this the output would drift.
    for col in TEXT_COLUMNS:
        stray = int((new_master[col].fillna("") != new_master[col].fillna("").str.strip()).sum())
        new_master[col] = new_master[col].str.strip()
        if stray:
            print(f"{col}: trimmed whitespace on {stray} values.")

    # Numeric tidy-up (drops Excel's '.0' and CC float noise). gvw is already derived.
    new_master["cc"] = new_master["cc"].map(lambda v: clean_number(v, CC_DECIMALS))
    for col in ["seatingCapacity", "min_seatingCapacity", "max_seatingCapacity",
                "model_id", "make_id"]:
        new_master[col] = new_master[col].map(clean_number)

    # --- Id sets ---
    current_ids = set(current_master["_id"].dropna().astype(str))
    new_ids = set(new_master["_id"].dropna().astype(str))

    deleted_ids = current_ids - new_ids
    added_ids = new_ids - current_ids
    common_ids = current_ids & new_ids

    print(f"\nDeleted records (in current, not in new): {len(deleted_ids)}")
    print(f"New records     (in new, not in current): {len(added_ids)}")
    print(f"Common records:                           {len(common_ids)}")

    # --- Build the final master (new master is the source of truth) ---
    final_master = new_master.copy()
    cur_indexed = current_master.drop_duplicates("_id").set_index("_id")

    # vehicleSubCategory: always carried over from the current master by _id.
    if "vehicleSubCategory" in current_master.columns:
        final_master["vehicleSubCategory"] = final_master["_id"].map(
            cur_indexed["vehicleSubCategory"]
        )
        carried = int(final_master["vehicleSubCategory"].notna().sum())
        print(f"\nvehicleSubCategory: carried over from the current master for {carried} records.")
    else:
        final_master["vehicleSubCategory"] = pd.NA

    # seating capacities: where the new export says 0, keep the current master's value.
    #
    # Blank and 0 both occur in the current master within every category (e.g. Pvt. Car
    # holds 7,307 blanks and 6,213 zeros), so there is no derivable category rule -
    # it is per-record. Falling back to the current master keeps a blank blank and a
    # 0 as 0. Genuinely new records keep whatever the export gives, since the export
    # is then the only source.
    for col in SEATING_COLUMNS:
        lookup = cur_indexed[col]
        zero_mask = (final_master[col].map(to_float) == 0) & final_master["_id"].isin(current_ids)
        restored = final_master.loc[zero_mask, "_id"].map(lookup).map(clean_number)
        kept_blank = int((restored == "").sum())
        final_master.loc[zero_mask, col] = restored
        print(f"{col}: restored from the current master for {int(zero_mask.sum())} records "
              f"where the export had 0 ({kept_blank} of them kept blank).")

    # --- Save deleted records ---
    deleted_df = current_master[current_master["_id"].isin(deleted_ids)].copy()
    deleted_df.to_csv(DELETED_RECORDS_FILE, index=False)
    print(f"\nSaved deleted records -> {os.path.basename(DELETED_RECORDS_FILE)} ({len(deleted_df)})")

    # --- Save new records ---
    output_cols = list(current_cols) + ["source_file"]
    new_records_df = final_master[final_master["_id"].isin(added_ids)].reindex(columns=output_cols)
    new_records_df.to_csv(NEW_RECORDS_FILE, index=False)
    print(f"Saved new records     -> {os.path.basename(NEW_RECORDS_FILE)} ({len(new_records_df)})")

    # --- Save final master ---
    final_out = final_master.reindex(columns=output_cols)
    final_out.to_csv(FINAL_MASTER_OUTPUT, index=False)
    print(f"Saved updated master  -> {os.path.basename(FINAL_MASTER_OUTPUT)} ({len(final_out)} records)")

    # --- Summary of the output ---
    print("\nFinal master vehicleType distribution:")
    print(final_out["vehicleType"].fillna("").replace("", "<blank>").value_counts().to_string())

    print("\nFinal master gvw by source category "
          "(GCV = real weights from the export, everything else = category code):")
    cats = [
        derive_vehicle_type(vt, w) or "<blank>"
        for vt, w in zip(final_master["Veh_Type_Name"], final_master["Wheels"])
    ]
    summary = final_master.assign(
        _cat=[f"{vt} / {c}" for vt, c in zip(final_master["Veh_Type_Name"].fillna("?"), cats)]
    ).groupby("_cat")["gvw"].agg(
        records="size",
        distinct_gvw="nunique",
        gvw_values=lambda s: sorted(s.unique()) if s.nunique() <= 4 else "real weights",
    )
    print(summary.to_string())

    print("\nFinal master fuel distribution:")
    print(final_out["fuel"].fillna("").replace("", "<blank>").value_counts().to_string())

    # --- Mismatch report ---
    generate_mismatch_report(current_master, final_master, common_ids)

    return final_out


def generate_mismatch_report(current_master, final_master, common_ids):
    print(f"\nBuilding mismatch report -> {os.path.basename(MISMATCH_REPORT_FILE)}")

    compare_cols = [c for c in COLUMN_MAPPING if c != "_id"] + ["vehicleType"]

    cur = current_master[current_master["_id"].isin(common_ids)].drop_duplicates("_id").set_index("_id")
    new = final_master[final_master["_id"].isin(common_ids)].drop_duplicates("_id").set_index("_id")
    new = new.reindex(cur.index)

    diff_mask = pd.DataFrame(index=cur.index)
    for col in compare_cols:
        a = cur[col].map(normalize) if col in cur.columns else pd.Series("", index=cur.index)
        b = new[col].map(normalize) if col in new.columns else pd.Series("", index=cur.index)
        diff_mask[col] = a.values != b.values

    any_diff = diff_mask.any(axis=1)
    ids = cur.index[any_diff]
    print(f"  {len(ids)} of {len(cur)} common records differ in at least one field.")

    print("  Per-field mismatch counts:")
    for col, n in diff_mask.sum().sort_values(ascending=False).items():
        if n:
            print(f"    {col:22s} {int(n):6d}")

    rows = {"_id": ids}
    for col in compare_cols:
        rows[f"{col}_old"] = cur.loc[ids, col].values if col in cur.columns else ""
        rows[f"{col}_new"] = new.loc[ids, col].values if col in new.columns else ""
    rows["source_file"] = new.loc[ids, "source_file"].values
    df = pd.DataFrame(rows)

    ordered = ["_id"] + [f"{c}_{s}" for c in compare_cols for s in ("old", "new")] + ["source_file"]
    df = df.reindex(columns=ordered)

    with pd.ExcelWriter(MISMATCH_REPORT_FILE, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Mismatch", index=False)
        ws = writer.sheets["Mismatch"]

        yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        header = [cell.value for cell in ws[1]]
        col_idx = {name: i + 1 for i, name in enumerate(header)}

        flags = diff_mask.loc[ids]
        for r, (_, row) in enumerate(flags.iterrows(), start=2):
            for col in compare_cols:
                if not row[col]:
                    continue
                for suffix in ("old", "new"):
                    ci = col_idx.get(f"{col}_{suffix}")
                    if ci:
                        ws.cell(row=r, column=ci).fill = yellow

    print(f"  Mismatch report saved with {len(df)} differing records.")


if __name__ == "__main__":
    process()
