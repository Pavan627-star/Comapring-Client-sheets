import os
import numpy as np
import pandas as pd

# ── File paths ──────────────────────────────────────────────────────────────
CURRENT_MASTER_PATH = r"C:\Users\Mansi\Downloads\61f8387bb7859b001d3b3955 - 61f8387bb7859b001d3b3955.csv (1).csv"
NEW_4W_PATH         = r"C:\Users\Mansi\Downloads\Paytm PVT CAR MASTER 0912026.csv"
NEW_2W_PATH         = r"C:\Users\Mansi\Downloads\Paytm TW Master To Upload_18062024 (1).xlsx"

# ── Output folder ───────────────────────────────────────────────────────────
OUTPUT_DIR = "output"
os.makedirs(OUTPUT_DIR, exist_ok=True)

OUTPUT_PATH       = os.path.join(OUTPUT_DIR, "updated_master_09_Dec.csv")
NEW_ROWS_PATH     = os.path.join(OUTPUT_DIR, "new_rows_09_Dec.csv")
DELETED_ROWS_PATH = os.path.join(OUTPUT_DIR, "deleted_rows_09_Dec.csv")
DIFF_REPORT_PATH  = os.path.join(OUTPUT_DIR, "difference_report_09_Dec.xlsx")

# ── Column mappings: current_master_col -> new_master_col ───────────────────
# _id, gvw and vehicleType are derived (see build_new_master).
COL_MAP_4W = {
    "make"           : "Make",
    "make_id"        : "make_code",
    "model"          : "Model",
    "model_id"       : "model_code",
    "variant"        : "Variant",
    "variant_id"     : "variant_code",
    "cc"             : "CC",
    "fuel"           : "Fuel",
    "seatingCapacity": "Seating Capacity",
}

COL_MAP_2W = {
    "make"           : "make",
    "make_id"        : "make_code",
    "model"          : "model",
    "model_id"       : "model_code",
    "variant"        : "variant",
    "variant_id"     : "variant_code",
    "cc"             : "cubic_capacity",
    "fuel"           : "FuelType",
    "seatingCapacity": "seating_capacity",
}

MATCH_COL = "_id"
OUTPUT_COLS = ["_id", "make", "make_id", "model", "model_id", "variant", "variant_id",
               "cc", "fuel", "seatingCapacity", "gvw", "vehicleType"]


def norm_series(s):
    """Strip whitespace, drop trailing '.0' on numeric codes, blank out missing."""
    s = s.astype(str).str.strip()
    s = s.str.replace(r"^(-?\d+)\.0$", r"\1", regex=True)
    return s.replace({"nan": "", "None": "", "NaN": "", "<NA>": ""})


def build_new_master(raw, col_map, label, source_path):
    """Select/rename columns from a new master file into current_master format."""
    missing = [c for c in col_map.values() if c not in raw.columns]
    if missing:
        raise KeyError(f"{label} master is missing columns: {missing}")

    df = raw[list(col_map.values())].rename(columns={v: k for k, v in col_map.items()})
    df = df.apply(norm_series)
    df["fuel"] = df["fuel"].str.upper()
    df[MATCH_COL] = df["make_id"] + "_" + df["model_id"] + "_" + df["variant_id"]
    df["gvw"] = "0"
    df["vehicleType"] = ""
    df["source"] = label
    df["source_file"] = os.path.basename(source_path)
    return df


# ── Load files ──────────────────────────────────────────────────────────────
print("Loading files...")
current_original = pd.read_csv(CURRENT_MASTER_PATH, dtype=str, keep_default_na=False)
current = current_original.apply(norm_series)
raw_4w = pd.read_csv(NEW_4W_PATH, dtype=str, keep_default_na=False)
raw_2w = pd.read_excel(NEW_2W_PATH, dtype=str)

new_4w = build_new_master(raw_4w, COL_MAP_4W, "4W", NEW_4W_PATH)
new_2w = build_new_master(raw_2w, COL_MAP_2W, "2W", NEW_2W_PATH)
new_all = pd.concat([new_4w, new_2w], ignore_index=True)

# variant_id is not a column in current_master — derive it from _id for comparison
if "variant_id" not in current.columns:
    current["variant_id"] = current[MATCH_COL].str.split("_").str[-1]

# Duplicate-id checks
dup_new = new_all[new_all[MATCH_COL].duplicated(keep=False)]
if not dup_new.empty:
    print(f"WARNING: {len(dup_new)} rows share a duplicate _id in the new masters "
          f"(first occurrence kept).")
new_all = new_all.drop_duplicates(subset=MATCH_COL, keep="first")
current_dedup = current.drop_duplicates(subset=MATCH_COL, keep="first")

current_ids = set(current[MATCH_COL])
new_ids = set(new_all[MATCH_COL])

# ── New / deleted / retained ────────────────────────────────────────────────
new_rows = new_all[~new_all[MATCH_COL].isin(current_ids)].copy()
deleted_rows = current[~current[MATCH_COL].isin(new_ids)].copy()
retained_ids = current_ids & new_ids

# ── Updated master = current master UNCHANGED + new ids appended ─────────────
# Existing rows keep their original values exactly (including ids that are no
# longer in the new masters). Only ids missing from current master are added.
existing = current_original.copy()
existing["source"] = "current master"
existing["source_file"] = os.path.basename(CURRENT_MASTER_PATH)

# Column order: current master's columns first, then any extra columns
final_cols = list(current_original.columns)
final_cols += [c for c in OUTPUT_COLS + ["source", "source_file"] if c not in final_cols]

updated_master = pd.concat(
    [existing.reindex(columns=final_cols), new_rows.reindex(columns=final_cols)],
    ignore_index=True,
).fillna("")

# ── Difference report for ids present in both ───────────────────────────────
compare_cols = [c for c in COL_MAP_4W if c in current.columns]
cur_idx = current_dedup.set_index(MATCH_COL)
new_idx = new_all.set_index(MATCH_COL)
common_ids = cur_idx.index.intersection(new_idx.index)
cur_c = cur_idx.reindex(common_ids)
new_c = new_idx.reindex(common_ids)

data = {MATCH_COL: common_ids.to_numpy(), "source": new_c["source"].to_numpy()}
changed = np.zeros(len(common_ids), dtype=bool)
changed_cols = [[] for _ in range(len(common_ids))]
for col in compare_cols:
    old_v = cur_c[col].to_numpy()
    new_v = new_c[col].to_numpy()
    data[f"{col}_old"] = old_v
    data[f"{col}_new"] = new_v
    col_changed = old_v != new_v
    changed |= col_changed
    for i in np.flatnonzero(col_changed):
        changed_cols[i].append(col)

diff_df = pd.DataFrame(data)
diff_df.insert(2, "changed_columns", [", ".join(c) for c in changed_cols])
diff_df = diff_df[changed].reset_index(drop=True)

# Per-column change counts
col_counts = pd.DataFrame({
    "Column": compare_cols,
    "Rows changed": [int((diff_df[f"{c}_old"] != diff_df[f"{c}_new"]).sum()) for c in compare_cols],
})

summary_df = pd.DataFrame({
    "Metric": [
        "Total records in current_master",
        "Total records in new 4W master",
        "Total records in new 2W master",
        "New rows added",
        "  - of which 4W",
        "  - of which 2W",
        "Rows not in new masters (kept as-is)",
        "Retained rows (in both)",
        "Changed rows (values differ)",
        "Total records in updated_master",
    ],
    "Value": [
        len(current), len(raw_4w), len(raw_2w),
        len(new_rows), int((new_rows["source"] == "4W").sum()), int((new_rows["source"] == "2W").sum()),
        len(deleted_rows), len(retained_ids), len(diff_df), len(updated_master),
    ],
})

# ── Save outputs ────────────────────────────────────────────────────────────
updated_master.to_csv(OUTPUT_PATH, index=False)
new_rows[OUTPUT_COLS + ["source", "source_file"]].to_csv(NEW_ROWS_PATH, index=False)
deleted_rows.to_csv(DELETED_ROWS_PATH, index=False)

with pd.ExcelWriter(DIFF_REPORT_PATH, engine="openpyxl") as writer:
    summary_df.to_excel(writer, sheet_name="Summary", index=False)
    col_counts.to_excel(writer, sheet_name="Changes by Column", index=False)
    diff_df.to_excel(writer, sheet_name="Changed Rows", index=False)
    new_rows[OUTPUT_COLS + ["source", "source_file"]].to_excel(writer, sheet_name="New Rows", index=False)
    deleted_rows.to_excel(writer, sheet_name="Deleted Rows", index=False)

# ── Console summary ─────────────────────────────────────────────────────────
print("\n" + "=" * 55)
print("COMPARISON SUMMARY")
print("=" * 55)
for m, v in zip(summary_df["Metric"], summary_df["Value"]):
    print(f"{m:<36}: {v:,}")
print("-" * 55)
for c, n in zip(col_counts["Column"], col_counts["Rows changed"]):
    print(f"  {c:<34}: {n:,}")
print("=" * 55)
print(f"\nOutputs saved to '{OUTPUT_DIR}/':")
print(f"  {OUTPUT_PATH}       — updated master")
print(f"  {NEW_ROWS_PATH}            — new rows only")
print(f"  {DELETED_ROWS_PATH}        — deleted rows only")
print(f"  {DIFF_REPORT_PATH}   — difference report")
