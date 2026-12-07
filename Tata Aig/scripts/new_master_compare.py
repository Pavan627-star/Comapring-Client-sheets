"""
Tata AIG master comparison.

Compares the current master (CSV or XLSX, keyed on `_id`) against the new BRE master
(Excel, keyed on `NUM_MODEL_VARIANT_CODE`) and produces:

  1. A difference report (Excel) with sheets:
       - summary       : counts of new / deleted / changed rows and changes per column
       - new_rows      : ids present only in the new master
       - deleted_rows  : ids present only in the current master
       - changed_rows  : common ids where any mapped column differs (old/new side by side,
                         differing cells highlighted)
       - change_log    : one row per (_id, column) change - easy to filter
       - rule_unmatched: new-master rows whose PRODUCT / sub-class matched no gvw/vehicleType rule
  2. The final updated master (CSV + XLSX):
       - ids already in the current master -> data exactly as in the current master
       - new ids                           -> data exactly as in the new master
       - gvw / vehicleType rules applied to all rows where a rule matches
       - fuel BATTERY -> ELECTRIC for new rows
       - PRODUCT + TXT_VEHICLE_SUB_CLASS added from the new master
     The XLSX stores every cell as text so Excel shows values like "4/47" exactly
     (opening the CSV directly in Excel turns them into dates such as "Apr-47").

Usage:
    python new_master_compare.py
    python new_master_compare.py --current <csv|xlsx> --new <xlsx> --out-dir <folder>
"""

import argparse
import os
import re
from datetime import datetime

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

DEFAULT_CURRENT = r"C:\Users\Mansi\Downloads\61555d800552cf001eb05165 - 61555d800552cf001eb05165.csv (5).csv"
DEFAULT_NEW = r"C:\Users\Mansi\Downloads\BRE Master (2).xlsx"
DEFAULT_OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "output")

# current-master column -> new-master column
COLUMN_MAP = {
    "_id": "NUM_MODEL_VARIANT_CODE",
    "make": "TXT_MANUFACTURER",
    "make_id": "NUM_MANUFACTURE_CD",
    "model": "TXT_MODEL",
    "model_id": "NUM_MODEL_CODE",
    "variant": "TXT_MODEL_VARIANT",
    "cc": "NUM_CUBIC_CAPACITY",
    "seatingCapacity": "NUM_SEATING_CAPACITY",
    "gvw": "NUM_GROSS_VEHICLE_WEIGHT",
    "fuel": "TXT_FUEL_TYPE",
}
# EXTRA_COLUMNS = ["PRODUCT", "TXT_VEHICLE_SUB_CLASS"]

EXTRA_COLUMNS = ["NUM_PRODUCT_CODE", "TXT_BODY_TYPE","TXT_SEGMENT"]

# Columns compared between the two masters.
# vehicleType is not compared: the new master has no such column and the final
# master keeps vehicleType exactly as in the current master.
COMPARE_COLUMNS = ["make", "make_id", "model", "model_id", "variant", "cc",
                   "seatingCapacity", "gvw", "fuel"]

# FINAL_COLUMNS = ["_id", "make", "make_id", "model", "model_id", "variant", "cc",
#                  "fuel", "seatingCapacity", "gvw", "vehicleType",
#                  "PRODUCT", "TXT_VEHICLE_SUB_CLASS"]

FINAL_COLUMNS = ["_id", "make", "make_id", "model", "model_id", "variant", "cc",
                 "fuel", "seatingCapacity", "gvw", "vehicleType",
                 "NUM_PRODUCT_CODE", "TXT_BODY_TYPE","TXT_SEGMENT"]

# PRODUCT-level rules: PRODUCT -> (gvw, vehicleType)
PRODUCT_RULES = {
    "PRIVATE CAR": ("0", ""),
    "TW": ("0", ""),
    "MISD": ("2", "M"),
}

# PCV sub-class rules: TXT_VEHICLE_SUB_CLASS -> (gvw, vehicleType)
PCV_SUBCLASS_RULES = {
    "C1A PCV 4 WHEELER NOT EXCEEDING 6 PASSENGERS": ("0", "T"),
    "C1B PCV 3 WHEELER NOT EXCEEDING 6 PASSENGERS": ("1", ""),
    "C2 PCV 4 WHEELER EXCEEDING 6 PASSENGER": ("0", "T"),
    "C3 PCV 3 WHEELER EXCEEDING 6 BUT NOT EXCEEDING 17 PASSANGERS": ("1", ""),
    "C4 PCV 2 WHEELER": ("0", "TWT"),
}

# Products with no explicit rule that keep the master's actual GVW and a blank
# vehicleType (this is how the current master already treats GCV rows).
KEEP_ACTUAL_GVW_PRODUCTS = {"GCV"}

# Text columns in the new master where Excel stored values as dates (e.g. variant "Nov-13").
# These are written as Excel displays them instead of "2013-11-01 00:00:00".
DATE_FIX_COLUMNS = ["TXT_MANUFACTURER", "TXT_MODEL", "TXT_MODEL_VARIANT"]

# Fuel value mapping applied to the new master (key is upper-cased TXT_FUEL_TYPE)
FUEL_MAP = {
    "BATTERY": "ELECTRIC",
}

RED_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
HEADER_FONT = Font(bold=True)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def clean_illegal_chars(val):
    """Remove control characters that openpyxl refuses to write."""
    if isinstance(val, str):
        return re.sub(r"[\x00-\x1F\x7F]", "", val)
    return val


def normalize(val):
    """Normalise a cell for comparison only: trim, collapse spaces, '1497.0' -> '1497', NaN -> ''."""
    if pd.isna(val):
        return ""
    s = re.sub(r"\s+", " ", str(val)).strip()
    if s.lower() in ("nan", "none", "null"):
        return ""
    if re.fullmatch(r"-?\d+\.0+", s):
        s = s.split(".")[0]
    return s


def norm_key(val):
    """Upper-case, whitespace-collapsed key for rule matching."""
    return normalize(val).upper()


def read_master(path):
    """Read a master (CSV or Excel) with every value as text, exactly as stored."""
    if path.lower().endswith((".xlsx", ".xls")):
        return pd.read_excel(path, dtype=str, keep_default_na=False)
    return pd.read_csv(path, dtype=str, keep_default_na=False)


def excel_date_text(value, number_format):
    """Render a date cell the way Excel displays it (supports d/dd, mmm, mm, yy/yyyy formats)."""
    fmt = number_format.lower().replace("\\", "").replace('"', "")
    tokens = [("yyyy", "%Y"), ("yy", "%y"), ("mmm", "%b"), ("mm", "%m"),
              ("dd", "%d"), ("d", "%#d" if os.name == "nt" else "%-d")]
    out, i = "", 0
    while i < len(fmt):
        for tok, code in tokens:
            if fmt.startswith(tok, i):
                out += value.strftime(code)
                i += len(tok)
                break
        else:
            out += fmt[i]
            i += 1
    return out


def fix_excel_dates(path, df, columns):
    """Replace date cells in text columns with the text Excel shows (e.g. 'Nov-13')."""
    wb = load_workbook(path, read_only=True)
    ws = wb.active
    header = [c.value for c in next(ws.iter_rows(max_row=1))]
    id_pos = header.index("NUM_MODEL_VARIANT_CODE")
    col_pos = {c: header.index(c) for c in columns if c in header}
    fixes = {c: {} for c in col_pos}
    for row in ws.iter_rows(min_row=2):
        for c, p in col_pos.items():
            cell = row[p]
            if hasattr(cell.value, "year"):
                fixes[c][normalize(row[id_pos].value)] = excel_date_text(cell.value, cell.number_format)
    wb.close()
    ids = df["NUM_MODEL_VARIANT_CODE"].map(normalize)
    for c, m in fixes.items():
        if m:
            mask = ids.isin(m)
            df.loc[mask, c] = ids[mask].map(m)
            print(f"  {c}: {mask.sum()} date-formatted cells converted to text "
                  f"(e.g. {next(iter(m.values()))})")


def apply_rules(df):
    """Apply gvw / vehicleType rules. Returns df plus a boolean mask of rows no rule matched."""
    product = df["PRODUCT"].map(norm_key)
    sub_class = df["TXT_VEHICLE_SUB_CLASS"].map(norm_key)

    gvw_out = df["gvw"].copy()
    vt_out = pd.Series("", index=df.index, dtype=object)
    unmatched = pd.Series(False, index=df.index)

    for idx in df.index:
        p, sc = product[idx], sub_class[idx]
        if p in PRODUCT_RULES:
            gvw_out[idx], vt_out[idx] = PRODUCT_RULES[p]
        elif p == "PCV" and sc in PCV_SUBCLASS_RULES:
            gvw_out[idx], vt_out[idx] = PCV_SUBCLASS_RULES[sc]
        elif p in KEEP_ACTUAL_GVW_PRODUCTS:
            pass  # keep actual GVW, vehicleType blank
        else:
            unmatched[idx] = True  # keep actual GVW, vehicleType blank, but flag it

    out = df.copy()
    out["gvw"] = gvw_out
    out["vehicleType"] = vt_out
    return out, unmatched


def autosize(ws, max_width=50):
    for col_cells in ws.columns:
        length = max((len(str(c.value)) if c.value is not None else 0) for c in col_cells[:500])
        ws.column_dimensions[col_cells[0].column_letter].width = min(max(length + 2, 8), max_width)
    for cell in ws[1]:
        cell.font = HEADER_FONT
    ws.freeze_panes = "B2"


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def run(current_path, new_path, out_dir):
    os.makedirs(out_dir, exist_ok=True)
    stamp = datetime.now().strftime("%d_%b_%Y")
    report_path = os.path.join(out_dir, f"tata_aig_difference_report_{stamp}.xlsx")
    final_path = os.path.join(out_dir, f"tata_aig_updated_master_{stamp}.csv")
    final_xlsx_path = os.path.join(out_dir, f"tata_aig_updated_master_{stamp}.xlsx")

    print("Loading masters...")
    current = read_master(current_path)
    current_exact = current.copy()  # untouched current-master values for the final master
    new_raw = pd.read_excel(new_path, dtype=str, keep_default_na=False)
    fix_excel_dates(new_path, new_raw, DATE_FIX_COLUMNS)
    print(f"  current master rows: {len(current)}")
    print(f"  new master rows    : {len(new_raw)}")

    missing = [c for c in list(COLUMN_MAP.values()) + EXTRA_COLUMNS if c not in new_raw.columns]
    if missing:
        raise KeyError(f"Columns missing from new master: {missing}")

    # Map new master onto current-master column names
    new = pd.DataFrame({cur: new_raw[src] for cur, src in COLUMN_MAP.items()})
    for c in EXTRA_COLUMNS:
        new[c] = new_raw[c]

    # Values written to the final master are kept EXACTLY as in the source files.
    # Normalised copies are used only for matching ids and comparing values.
    new = new.fillna("")
    current = current.apply(lambda s: s.map(normalize))
    if "vehicleType" not in current.columns:
        current["vehicleType"] = ""
    new["_id"] = new["_id"].map(normalize)

    # Drop blank / duplicate ids
    for name, df in (("current", current), ("new", new)):
        blank = (df["_id"] == "").sum()
        dups = df["_id"].duplicated().sum()
        if blank or dups:
            print(f"  {name}: dropping {blank} blank ids and {dups} duplicate ids")
    current = current[current["_id"] != ""].drop_duplicates("_id", keep="first")
    new = new[new["_id"] != ""].drop_duplicates("_id", keep="first")

    # Fuel mapping: BATTERY (any case) -> ELECTRIC
    fuel_mask = new["fuel"].map(norm_key).isin(FUEL_MAP)
    new.loc[fuel_mask, "fuel"] = new.loc[fuel_mask, "fuel"].map(lambda v: FUEL_MAP[norm_key(v)])
    print(f"  fuel mapped BATTERY -> ELECTRIC: {fuel_mask.sum()} rows")

    # PRODUCT rules disabled (new master has no PRODUCT / TXT_VEHICLE_SUB_CLASS columns).
    # print("Applying gvw / vehicleType rules...")
    # new_raw_ruled, unmatched_mask = apply_rules(new)          # exact new-master values
    # rule_unmatched = new_raw_ruled[unmatched_mask]
    new["vehicleType"] = ""   # new ids: no vehicleType source in the new master -> blank
    new_raw_ruled = new                                       # exact new-master values
    new = new_raw_ruled.apply(lambda s: s.map(normalize))     # normalised, for comparison only

    print("Comparing on _id...")
    cur_ids, new_ids = set(current["_id"]), set(new["_id"])
    new_rows = new_raw_ruled[~new_raw_ruled["_id"].isin(cur_ids)].reset_index(drop=True)
    deleted_rows = current[~current["_id"].isin(new_ids)].reset_index(drop=True)

    merged = current[["_id"] + COMPARE_COLUMNS].merge(
        new[["_id"] + COMPARE_COLUMNS + EXTRA_COLUMNS], on="_id", suffixes=("_old", "_new"))

    diff_flags = pd.DataFrame({c: merged[f"{c}_old"] != merged[f"{c}_new"] for c in COMPARE_COLUMNS})
    changed_mask = diff_flags.any(axis=1)
    changed = merged[changed_mask].copy()
    changed_flags = diff_flags[changed_mask]
    changed.insert(1, "changed_columns",
                   changed_flags.apply(lambda r: ", ".join(r.index[r]), axis=1))

    ordered = (["_id", "changed_columns"]
               + [f"{c}_{s}" for c in COMPARE_COLUMNS for s in ("old", "new")]
               + EXTRA_COLUMNS)
    changed = changed[ordered].reset_index(drop=True)
    changed_flags = changed_flags.reset_index(drop=True)

    # Long-format change log
    log_parts = []
    for c in COMPARE_COLUMNS:
        sub = merged[diff_flags[c]]
        if len(sub):
            log_parts.append(pd.DataFrame({
                "_id": sub["_id"], "column": c,
                "old_value": sub[f"{c}_old"], "new_value": sub[f"{c}_new"],
                **{e: sub[e] for e in EXTRA_COLUMNS},
            }))
    change_log = (pd.concat(log_parts, ignore_index=True) if log_parts
                  else pd.DataFrame(columns=["_id", "column", "old_value", "new_value"] + EXTRA_COLUMNS))

    # ------------------------------------------------------------------
    # Final master:
    #   - ids already in the current master -> row exactly as in the current master
    #     (incl. gvw and vehicleType) + EXTRA_COLUMNS from the new master
    #   - new ids -> row exactly as in the new master (+ fuel mapping), vehicleType blank
    # ------------------------------------------------------------------
    current_exact["_key"] = current_exact["_id"].map(normalize)
    current_exact = current_exact[current_exact["_key"] != ""].drop_duplicates("_key", keep="first")
    current_exact = current_exact[current_exact["_key"].isin(new_ids)].copy()  # deleted ids dropped
    if "vehicleType" not in current_exact.columns:
        current_exact["vehicleType"] = ""

    ruled = new_raw_ruled.set_index("_id")
    for c in EXTRA_COLUMNS:
        current_exact[c] = current_exact["_key"].map(ruled[c])

    # PRODUCT rules on existing rows disabled - gvw / vehicleType stay as in the current master.
    # prod = ruled["PRODUCT"].map(norm_key)
    # sub = ruled["TXT_VEHICLE_SUB_CLASS"].map(norm_key)
    # rule_hit = prod.isin(PRODUCT_RULES) | ((prod == "PCV") & sub.isin(PCV_SUBCLASS_RULES))
    # hit = current_exact["_key"].isin(rule_hit[rule_hit].index)
    # for c in ("gvw", "vehicleType"):
    #     new_vals = current_exact.loc[hit, "_key"].map(ruled[c])
    #     print(f"  rules: {c} updated on {(current_exact.loc[hit, c] != new_vals).sum()} existing rows")
    #     current_exact.loc[hit, c] = new_vals

    existing_part = current_exact[FINAL_COLUMNS]
    new_part = new_raw_ruled[~new_raw_ruled["_id"].isin(cur_ids)][FINAL_COLUMNS]
    final_master = pd.concat([existing_part, new_part], ignore_index=True)
    final_master = final_master.map(clean_illegal_chars)
    print(f"  final master: {len(existing_part)} rows from current master + {len(new_part)} new rows")

    # Summary
    summary_rows = [
        ("Current master rows", len(current)),
        ("New master rows", len(new)),
        ("Common _ids", len(merged)),
        ("New rows added", len(new_rows)),
        ("Rows deleted", len(deleted_rows)),
        ("Common rows with changes", len(changed)),
        ("Common rows unchanged", len(merged) - len(changed)),
        ("Final master rows", len(final_master)),
        ("", ""),
        ("Changes per column", ""),
    ] + [(f"  {c}", int(diff_flags[c].sum())) for c in COMPARE_COLUMNS] + [
        ("", ""),
        (f"New rows by {EXTRA_COLUMNS[0]}", ""),
    ] + [(f"  {k or '(blank)'}", v) for k, v in new_rows[EXTRA_COLUMNS[0]].value_counts().items()]
    summary = pd.DataFrame(summary_rows, columns=["metric", "value"])

    print("Writing outputs...")
    # CSV (for upload). Do not open-and-save it in Excel: Excel turns "4/47" into dates.
    final_master.to_csv(final_path, index=False)

    # Same data as .xlsx with every cell stored as TEXT, so Excel shows it exactly.
    with pd.ExcelWriter(final_xlsx_path, engine="openpyxl") as writer:
        final_master.to_excel(writer, sheet_name="master", index=False)
        ws = writer.sheets["master"]
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.number_format = "@"
        autosize(ws)

    # Difference report
    with pd.ExcelWriter(report_path, engine="openpyxl") as writer:
        sheets = {
            "summary": summary,
            "new_rows": new_rows[FINAL_COLUMNS],
            "deleted_rows": deleted_rows,
            "changed_rows": changed,
            "change_log": change_log,
            # "rule_unmatched": rule_unmatched[FINAL_COLUMNS],   # PRODUCT rules disabled
        }
        for name, df in sheets.items():
            df.map(clean_illegal_chars).to_excel(writer, sheet_name=name, index=False)
            autosize(writer.sheets[name])

        # Highlight differing old/new cells in changed_rows
        ws = writer.sheets["changed_rows"]
        col_pos = {name: i + 1 for i, name in enumerate(changed.columns)}
        for r, flags in enumerate(changed_flags.itertuples(index=False), start=2):
            for c, is_diff in zip(COMPARE_COLUMNS, flags):
                if is_diff:
                    ws.cell(row=r, column=col_pos[f"{c}_old"]).fill = RED_FILL
                    ws.cell(row=r, column=col_pos[f"{c}_new"]).fill = RED_FILL

    print("\n--- Summary ---")
    print(summary.to_string(index=False))

    print("\n--- Final Counts ---")
    print(f"Current master records      : {len(current)}")
    print(f"New master records          : {len(new)}")
    print(f"Final updated master records: {len(final_master)}")
    print(f"New records added           : {len(new_rows)}")
    print(f"Deleted records             : {len(deleted_rows)}")
    expected = len(current) - len(deleted_rows) + len(new_rows)
    status = "OK" if expected == len(final_master) else "MISMATCH"
    print(f"Check (current - deleted + added = {expected}): {status}")

    print(f"\nReport saved to      : {report_path}")
    print(f"Final master saved to: {final_path}")
    print(f"Final master (Excel) : {final_xlsx_path}  <- open this one in Excel")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Compare Tata AIG current master with the new BRE master.")
    parser.add_argument("--current", default=DEFAULT_CURRENT, help="Current master (CSV or XLSX)")
    parser.add_argument("--new", default=DEFAULT_NEW, help="New BRE master XLSX")
    parser.add_argument("--out-dir", default=DEFAULT_OUT_DIR, help="Output folder")
    args = parser.parse_args()
    run(args.current, args.new, args.out_dir)
