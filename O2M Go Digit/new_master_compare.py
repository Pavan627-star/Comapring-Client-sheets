"""
O2M Go Digit - compare current master with the new Digit Prod MMV master.

Compares on _id (current) <-> Vehicle Code (new) and writes to ./output:
    1. updated master        common rows refreshed from the new master,
                             new rows appended, current-only rows kept as-is
    2. new rows csv          ids only in the new master
    3. current-only rows csv ids only in the current master (kept in master)
    4. difference report     Summary / Changed Rows / New Rows / Only In Current

Notes
-----
* The Digit file only covers Pvt Car / Scooter / MotorBike. The current master
  also holds commercial vehicles, so rows missing from the new file are NOT
  deleted from the updated master - they are listed for review instead.
* fuel is upper-cased to keep the current master's convention (PETROL, ...).
* make_id / model_id are not in the new file: kept from current, blank for new.
"""

import os
import sys
from datetime import date

import pandas as pd

CURRENT_MASTER = r"C:\Users\Mansi\Downloads\68be78ba5c3a2ad71910609a - 68be78ba5c3a2ad71910609a.csv.csv"
NEW_MASTER = r"C:\Users\Mansi\Downloads\Digit Prod MMV.xlsx"

OUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "output")
TAG = date.today().strftime("%d_%b_%Y")
OUT_MASTER = os.path.join(OUT_DIR, f"digit_updated_master_{TAG}.csv")
OUT_NEW = os.path.join(OUT_DIR, f"digit_new_rows_{TAG}.csv")
OUT_CUR_ONLY = os.path.join(OUT_DIR, f"digit_only_in_current_{TAG}.csv")
OUT_REPORT = os.path.join(OUT_DIR, f"digit_difference_report_{TAG}.xlsx")

# current master column -> new master column
COLUMN_MAP = {
    "_id": "Vehicle Code",
    "make": "Make",
    "model": "Model",
    "variant": "Variant",
    "cc": "Cubic Capacity",
    "seatingcapacity": "Seating Capacity",
    "fuel": "Fuel Type",
    "NO_OF_WHEELS": "No Of Wheels",
    "gvw": "Grosss Vehicle Weight",   # (spelled "Grosss" in the Digit file)
    "vehicleType": "Vehicle Type",
}
COMPARE_COLS = [c for c in COLUMN_MAP if c != "_id"]
UPPER_COLS = ["fuel"]


def clean(value):
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    return " ".join(str(value).replace("\xa0", " ").split()).strip()


def norm(value):
    """Comparison value: trimmed, case-insensitive, numbers compared as numbers."""
    v = clean(value)
    try:
        return repr(float(v.replace(",", "")))
    except ValueError:
        return v.upper()


def load_current(path):
    if not os.path.exists(path):
        sys.exit(f"File not found: {path}")
    df = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    missing = [c for c in COLUMN_MAP if c not in df.columns]
    if missing:
        sys.exit(f"Columns missing in current master: {missing}")
    df = df.apply(lambda col: col.map(clean))
    return df[df["_id"] != ""].reset_index(drop=True)


def load_new(path):
    if not os.path.exists(path):
        sys.exit(f"File not found: {path}")
    raw = pd.read_excel(path, dtype=str)
    missing = [c for c in COLUMN_MAP.values() if c not in raw.columns]
    if missing:
        sys.exit(f"Columns missing in new master: {missing}")
    df = pd.DataFrame({cur: raw[src] for cur, src in COLUMN_MAP.items()})
    df = df.apply(lambda col: col.map(clean))
    for c in UPPER_COLS:
        df[c] = df[c].str.upper()
    return df[df["_id"] != ""].reset_index(drop=True)


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    cur = load_current(CURRENT_MASTER)
    new = load_new(NEW_MASTER)
    final_cols = list(cur.columns)

    for name, df in (("current", cur), ("new", new)):
        d = df["_id"].duplicated().sum()
        if d:
            print(f"WARNING: {d} duplicate _id rows in {name} master (last one wins)")
    cur = cur.drop_duplicates("_id", keep="last")
    new = new.drop_duplicates("_id", keep="last")

    new_idx = new.set_index("_id")
    common_mask = cur["_id"].isin(new_idx.index)

    # ---- common rows: diff + refresh -------------------------------------
    changed_records = []
    change_counts = {c: 0 for c in COMPARE_COLS}
    updated = cur.copy()
    for i in cur.index[common_mask]:
        c_row = cur.loc[i]
        n_row = new_idx.loc[c_row["_id"]]
        changed = [c for c in COMPARE_COLS if norm(c_row[c]) != norm(n_row[c])]
        for c in COMPARE_COLS:
            updated.at[i, c] = n_row[c]
        if changed:
            for c in changed:
                change_counts[c] += 1
            rec = {"_id": c_row["_id"], "changed_columns": ", ".join(changed)}
            for c in COMPARE_COLS:
                rec[f"{c}_old"] = c_row[c]
                rec[f"{c}_new"] = n_row[c]
            changed_records.append(rec)

    # ---- new rows ----------------------------------------------------------
    new_rows = new[~new["_id"].isin(cur["_id"])].reindex(columns=final_cols).fillna("")

    # ---- current-only rows (kept in master) --------------------------------
    cur_only = cur[~common_mask]

    final = pd.concat([updated, new_rows], ignore_index=True)[final_cols]

    final.to_csv(OUT_MASTER, index=False, encoding="utf-8")
    new_rows.to_csv(OUT_NEW, index=False, encoding="utf-8")
    cur_only.to_csv(OUT_CUR_ONLY, index=False, encoding="utf-8")

    changed_df = pd.DataFrame(changed_records)
    summary = pd.DataFrame(
        [
            ("Current master rows", len(cur)),
            ("New master rows", len(new)),
            ("Common rows (same _id)", int(common_mask.sum())),
            ("  common, identical", int(common_mask.sum()) - len(changed_records)),
            ("  common, with differences", len(changed_records)),
            *[(f"    {c} changed", n) for c, n in change_counts.items()],
            ("New rows (only in new master)", len(new_rows)),
            ("Rows only in current master (kept)", len(cur_only)),
            ("Final updated master rows", len(final)),
        ],
        columns=["metric", "count"],
    )

    with pd.ExcelWriter(OUT_REPORT, engine="openpyxl") as xw:
        summary.to_excel(xw, sheet_name="Summary", index=False)
        if not changed_df.empty:
            changed_df.to_excel(xw, sheet_name="Changed Rows", index=False)
        new_rows.to_excel(xw, sheet_name="New Rows", index=False)
        cur_only.to_excel(xw, sheet_name="Only In Current", index=False)
        highlight_changes(xw, changed_df)
        autosize(xw)

    for metric, count in summary.itertuples(index=False):
        print(f"{metric:<40} {count}")
    print("-" * 50)
    for p in (OUT_MASTER, OUT_NEW, OUT_CUR_ONLY, OUT_REPORT):
        print("written:", p)


def highlight_changes(xw, changed_df):
    if changed_df.empty:
        return
    from openpyxl.styles import PatternFill

    old_fill = PatternFill("solid", fgColor="F8CBAD")
    new_fill = PatternFill("solid", fgColor="C6EFCE")
    ws = xw.sheets["Changed Rows"]
    col_pos = {name: i + 1 for i, name in enumerate(changed_df.columns)}
    for r, cols in enumerate(changed_df["changed_columns"], start=2):
        for c in cols.split(", "):
            ws.cell(row=r, column=col_pos[f"{c}_old"]).fill = old_fill
            ws.cell(row=r, column=col_pos[f"{c}_new"]).fill = new_fill
    ws.freeze_panes = "C2"


def autosize(xw):
    for ws in xw.sheets.values():
        for col in ws.columns:
            width = max(len(str(c.value)) if c.value is not None else 0 for c in col[:500])
            ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 8), 45)
        if ws.freeze_panes is None:
            ws.freeze_panes = "A2"


if __name__ == "__main__":
    main()
