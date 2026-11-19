"""
Chola O2M - build combined vehicle master.

Current master (2W)  -> _id gets a "2w_" prefix, kept as-is otherwise.
New master (4W cars)  -> _id gets a "4w_" prefix, columns mapped onto the
                         current master's schema.

Output schema is the current master's schema:
    _id, make, model, variant, cc, fuel, seatingCapacity, gvw, vehicleType

Also writes a comparison report showing which 4W rows already exist in the
current master (by make/model/variant/cc/fuel/seatingCapacity).
"""

import collections
import csv
import os
import sys

CURRENT_MASTER = r"C:\Users\Mansi\Downloads\6a620fc2355917937e9cdc99 - 6a620fc2355917937e9cdc99.csv"
NEW_MASTER = r"C:\Users\Mansi\Downloads\car_cholas.csv"

OUT_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_MASTER = os.path.join(OUT_DIR, "chola_updated_master_5th_Aug.csv")
OUT_REPORT = os.path.join(OUT_DIR, "chola_comparison_report_5th_Aug.csv")

# current master column order - the new master is built to match this
MASTER_COLUMNS = [
    "_id", "make", "model", "variant", "cc", "fuel",
    "seatingCapacity", "gvw", "vehicleType",
]

# new master column -> current master column
COLUMN_MAP = {
    "_id": "id",
    "make": "make",
    "model": "vehicleModel",
    "variant": "vehicleModel",
    "cc": "cubic_capacity",
    "fuel": "fuelType",
    "seatingCapacity": "seatingCapacity",
}

# columns present in the current master but absent in the new master
DEFAULTS_FOR_NEW = {
    "gvw": "0",
    "vehicleType": "",
}

# fuelType values in the new master that need to be normalised.
# anything not listed here is carried over unchanged.
FUEL_MAP = {
    "ELECTRICAL": "ELECTRIC",
    "BUILT IN CNG KIT": "CNG",
    "BUILT IN LPG KIT": "LPG",
    "LPG KIT": "LPG",
    "CNG KIT": "CNG",
}


def clean(value):
    """Trim whitespace and stray quotes coming from the source CSVs."""
    if value is None:
        return ""
    return str(value).strip().strip('"').strip()


def read_csv(path):
    if not os.path.exists(path):
        sys.exit(f"File not found: {path}")
    # utf-8-sig strips the BOM some exports add to the first header name
    with open(path, "r", encoding="utf-8-sig", newline="") as fh:
        return list(csv.DictReader(fh))


def normalise_fuel(value):
    """Map the new master's fuel labels onto the current master's wording."""
    fuel = clean(value).upper()
    return FUEL_MAP.get(fuel, fuel)


def spec_key(row):
    """Vehicle spec of a row - used to spot rows describing the same vehicle.

    NOTE: this is NOT an identity check. Two rows with the same spec but
    different _id are two distinct records, not duplicates.
    """
    return (
        clean(row["make"]).upper(),
        clean(row["model"]).upper(),
        clean(row["variant"]).upper(),
        clean(row["cc"]),
        clean(row["fuel"]).upper(),
        clean(row["seatingCapacity"]),
    )


def build_current_rows(rows):
    """Current master rows, unchanged except for the 2w_ prefix on _id."""
    out = []
    for row in rows:
        new_row = {col: clean(row.get(col, "")) for col in MASTER_COLUMNS}
        new_row["_id"] = "2w_" + clean(row.get("_id", ""))
        out.append(new_row)
    return out


def build_new_rows(rows):
    """New master rows mapped onto the current master schema, 4w_ prefixed."""
    out = []
    for row in rows:
        new_row = {}
        for master_col, source_col in COLUMN_MAP.items():
            new_row[master_col] = clean(row.get(source_col, ""))
        for master_col, default in DEFAULTS_FOR_NEW.items():
            new_row[master_col] = default
        new_row["fuel"] = normalise_fuel(new_row["fuel"])
        new_row["_id"] = "4w_" + new_row["_id"]
        out.append(new_row)
    return out


def write_csv(path, columns, rows):
    with open(path, "w", encoding="utf-8", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=columns)
        writer.writeheader()
        writer.writerows(rows)


def main():
    current_raw = read_csv(CURRENT_MASTER)
    new_raw = read_csv(NEW_MASTER)

    current_rows = build_current_rows(current_raw)
    new_rows = build_new_rows(new_raw)

    combined = current_rows + new_rows

    # ---- _id must be unique --------------------------------------------
    # the 2w_/4w_ prefixes keep the two sources apart, so a repeat here means
    # a repeated id inside one of the source files.
    id_counts = collections.Counter(row["_id"] for row in combined)
    repeated_ids = {i for i, n in id_counts.items() if n > 1}
    blank_ids = [r for r in combined if r["_id"] in ("2w_", "4w_")]
    if repeated_ids or blank_ids:
        sys.exit(
            f"ABORTED - _id is not unique.\n"
            f"  repeated ids : {len(repeated_ids)} -> {sorted(repeated_ids)[:10]}\n"
            f"  blank ids    : {len(blank_ids)}\n"
            f"Nothing was written."
        )

    # ---- compare -------------------------------------------------------
    # every 4W row carries its own id, so every one of them is a distinct
    # record. the spec check below is informational only - it flags rows that
    # describe the same vehicle, it does not mark them as duplicates.
    current_specs = {spec_key(r) for r in current_rows}

    seen_specs = set()
    report = []
    matched = same_spec = added = 0

    for row in new_rows:
        key = spec_key(row)
        if key in current_specs:
            status = "SAME_SPEC_AS_CURRENT_MASTER"
            matched += 1
        elif key in seen_specs:
            status = "SAME_SPEC_DIFFERENT_ID"
            same_spec += 1
        else:
            status = "NEW"
            added += 1
        seen_specs.add(key)
        report.append({"status": status, **row})

    write_csv(OUT_MASTER, MASTER_COLUMNS, combined)
    write_csv(OUT_REPORT, ["status"] + MASTER_COLUMNS, report)

    # ---- summary -------------------------------------------------------
    print(f"Current master (2w_) rows : {len(current_rows)}")
    print(f"New master (4w_) rows     : {len(new_rows)}")
    print(f"Combined master rows      : {len(combined)}")
    print(f"Unique _id values         : {len(id_counts)}  (no duplicates)")
    print("-" * 40)
    print(f"  spec already in current master : {matched}")
    print(f"  same spec, different id        : {same_spec}  (kept - distinct records)")
    print(f"  new spec                       : {added}")
    print("-" * 40)
    print(f"Master written to : {OUT_MASTER}")
    print(f"Report written to : {OUT_REPORT}")


if __name__ == "__main__":
    main()
