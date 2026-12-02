"""
Compare the current Kotak master with the new MMV (GCV/PCV) master on _id / VEHICLEMODELCODE
and build the final updated master from the new master's records.

Final master:
  - every record of the new master (mapped to current-master column names)
  - vehicleType taken from the current master only when the _id exists there AND all
    compared columns (make, model, variant, cc, fuel, gvw, seatingCapacity) are the same
  - any mapped column blank in the new master is filled from the current master (same _id)
  - extra columns NUMBEROFWHEELS and VEHICLECLASSCODE from the new master
  - inCurrentMaster flag (Yes/No)

Extra sheets:
  - Present in Current : new-master ids also found in the current master
  - New IDs            : new-master ids not in the current master
  - Removed IDs        : current-master ids not in the new master
  - Field Mismatches   : for common ids, mapped fields whose values differ
  - Summary
"""

import os
import pandas as pd

CURRENT_MASTER = r"C:\Users\Mansi\Downloads\66bc5e89171df400284a0316 - 66bc5e89171df400284a0316.csv.csv"
NEW_MASTER = r"C:\Users\Mansi\Downloads\MMV_GCV_PCV_UAT (1).xlsx"
NEW_MASTER_SHEET = "Select vehiclemodelmaster_main"
OUTPUT_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "final_updated_master.xlsx")
DIFF_REPORT_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "difference_report.xlsx")

# current-master column  ->  new-master column
COLUMN_MAP = {
    "_id": "VEHICLEMODELCODE",
    "make": "MANUFACTURER",
    "make_id": "MANUFACTURERCODE",
    "model": "VEHICLEMODEL",
    "variant": "TXT_VARIANT",
    "cc": "CUBICCAPACITY",
    "fuel": "TXT_FUEL",
    "gvw": "GROSSVEHICLEWEIGHT",
    "seatingCapacity": "SEATINGCAPACITY",
}
EXTRA_NEW_COLUMNS = ["NUMBEROFWHEELS", "VEHICLECLASSCODE", "NUM_PRODUCT_CODE"]
FINAL_COLUMNS = list(COLUMN_MAP) + ["vehicleType"] + EXTRA_NEW_COLUMNS


def clean(df):
    df.columns = [str(c).strip() for c in df.columns]
    for col in df.columns:
        df[col] = df[col].astype("string").str.strip()
    return df


def norm(series):
    """Normalise values for comparison: upper-case, collapse spaces, 2498.0 -> 2498."""
    s = series.fillna("").astype(str).str.strip().str.upper().str.replace(r"\s+", " ", regex=True)
    return s.str.replace(r"^(\d+)\.0+$", r"\1", regex=True)


def main():
    current = clean(pd.read_csv(CURRENT_MASTER, dtype=str))
    new = clean(pd.read_excel(NEW_MASTER, sheet_name=NEW_MASTER_SHEET, dtype=str))
    new = new[new["VEHICLEMODELCODE"].notna() & (new["VEHICLEMODELCODE"] != "")]

    # ---- build final master from new master records ----
    final = pd.DataFrame({cur: new[src].values for cur, src in COLUMN_MAP.items()})
    for col in EXTRA_NEW_COLUMNS:
        final[col] = new[col].values

    current_by_id = current.drop_duplicates("_id").set_index("_id")
    final["vehicleType"] = pd.NA  # filled later, only for ids whose all compared columns match

    # fill blanks in the new master's mapped columns from the current master (same _id)
    filled_counts = {}
    for col in COLUMN_MAP:
        if col == "_id" or col not in current_by_id.columns:
            continue
        blank = final[col].isna() | (final[col].astype("string").str.strip() == "")
        fill_values = final.loc[blank, "_id"].map(current_by_id[col])
        has_value = fill_values.notna() & (fill_values.astype("string").str.strip() != "")
        final.loc[fill_values[has_value].index, col] = fill_values[has_value]
        filled_counts[col] = int(has_value.sum())

    final["inCurrentMaster"] = final["_id"].isin(set(current["_id"])).map({True: "Yes", False: "No"})
    final = final[FINAL_COLUMNS + ["inCurrentMaster"]]

    present = final[final["inCurrentMaster"] == "Yes"]
    new_ids = final[final["inCurrentMaster"] == "No"]
    removed = current[~current["_id"].isin(set(final["_id"]))]

    # ---- field-level comparison for common ids ----
    compare_cols = [c for c in COLUMN_MAP if c != "_id" and c in current.columns]
    merged = present.merge(current, on="_id", suffixes=("_new", "_current"))
    mismatch_rows = []
    for col in compare_cols:
        diff = merged[norm(merged[f"{col}_new"]) != norm(merged[f"{col}_current"])]
        for _, r in diff.iterrows():
            mismatch_rows.append({
                "_id": r["_id"], "column": col,
                "current_value": r[f"{col}_current"], "new_value": r[f"{col}_new"],
            })
    mismatches = pd.DataFrame(mismatch_rows, columns=["_id", "column", "current_value", "new_value"])

    # ---- vehicleType: take from current master only when ALL compared columns are the same ----
    exact_match_ids = set(present["_id"]) - set(mismatches["_id"])
    take_vt = final["_id"].isin(exact_match_ids)
    final.loc[take_vt, "vehicleType"] = final.loc[take_vt, "_id"].map(current_by_id["vehicleType"])
    present = final[final["inCurrentMaster"] == "Yes"]
    new_ids = final[final["inCurrentMaster"] == "No"]
    vt_filled = int(final["vehicleType"].notna().sum())

    summary = pd.DataFrame([
        ("Current master records", len(current)),
        ("New master records", len(new)),
        ("Final master records", len(final)),
        ("New ids present in current master", len(present)),
        ("New ids NOT in current master", len(new_ids)),
        ("Current ids NOT in new master", len(removed)),
        ("Common ids with at least one field mismatch", mismatches["_id"].nunique()),
        ("Common ids with ALL columns same", len(exact_match_ids)),
        ("vehicleType taken from current master (all columns same & not blank)", vt_filled),
    ] + [(f"Blank '{c}' filled from current master", n) for c, n in filled_counts.items()]
      + [(f"Mismatches in '{c}'", int((mismatches["column"] == c).sum())) for c in compare_cols],
        columns=["Metric", "Value"])

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        final.to_excel(writer, sheet_name="Final Master", index=False)
        present.to_excel(writer, sheet_name="Present in Current", index=False)
        new_ids.to_excel(writer, sheet_name="New IDs", index=False)
        removed.to_excel(writer, sheet_name="Removed IDs", index=False)
        mismatches.to_excel(writer, sheet_name="Field Mismatches", index=False)
        summary.to_excel(writer, sheet_name="Summary", index=False)

    write_difference_report(merged, compare_cols, mismatches, summary, new_ids, removed)

    print(summary.to_string(index=False))
    print(f"\nSaved: {OUTPUT_FILE}")
    print(f"Saved: {DIFF_REPORT_FILE}")


def write_difference_report(merged, compare_cols, mismatches, summary, new_ids, removed):
    """Formatted Excel report: side-by-side current vs new values with changed cells highlighted."""
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    changed_ids = set(mismatches["_id"])
    changed = merged[merged["_id"].isin(changed_ids)].copy()

    # side-by-side layout: _id, Changed Columns, then <col> (Current) / <col> (New) pairs
    changed_cols_map = mismatches.groupby("_id")["column"].apply(lambda s: ", ".join(s))
    side = pd.DataFrame({"_id": changed["_id"].values})
    side["Changed Columns"] = side["_id"].map(changed_cols_map)
    side["No. of Changes"] = side["_id"].map(mismatches.groupby("_id").size())
    for col in compare_cols:
        side[f"{col} (Current)"] = changed[f"{col}_current"].values
        side[f"{col} (New)"] = changed[f"{col}_new"].values
    side["vehicleType (Current)"] = changed["vehicleType_current"].values
    side = side.sort_values(["No. of Changes", "_id"], ascending=[False, True]).reset_index(drop=True)

    column_summary = (mismatches.groupby("column").agg(Records_Changed=("_id", "nunique"))
                      .reindex(compare_cols, fill_value=0).reset_index()
                      .rename(columns={"column": "Column", "Records_Changed": "Records Changed"}))

    header_fill = PatternFill("solid", fgColor="1F4E78")
    diff_fill = PatternFill("solid", fgColor="FFC7CE")
    header_font = Font(bold=True, color="FFFFFF")

    def style_sheet(ws, widths=None):
        for cell in ws[1]:
            cell.fill, cell.font = header_fill, header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = "B2"
        ws.auto_filter.ref = ws.dimensions
        for i, column_cells in enumerate(ws.columns, start=1):
            width = max(len(str(c.value)) if c.value is not None else 0 for c in column_cells[:500])
            ws.column_dimensions[get_column_letter(i)].width = min(max(width + 2, 10), 45)

    with pd.ExcelWriter(DIFF_REPORT_FILE, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        column_summary.to_excel(writer, sheet_name="Column Summary", index=False)
        side.to_excel(writer, sheet_name="Changed Records", index=False)
        mismatches.to_excel(writer, sheet_name="Change Log", index=False)
        new_ids.drop(columns="inCurrentMaster").to_excel(writer, sheet_name="New IDs (Added)", index=False)
        removed.to_excel(writer, sheet_name="Removed IDs", index=False)

        for ws in writer.book.worksheets:
            style_sheet(ws)

        # highlight changed Current/New cell pairs
        ws = writer.book["Changed Records"]
        headers = [c.value for c in ws[1]]
        pos = {h: i + 1 for i, h in enumerate(headers)}
        for row_idx, row in enumerate(side.itertuples(index=False), start=2):
            for col in str(row[1]).split(", "):
                for suffix in (" (Current)", " (New)"):
                    if col + suffix in pos:
                        ws.cell(row=row_idx, column=pos[col + suffix]).fill = diff_fill


if __name__ == "__main__":
    main()
