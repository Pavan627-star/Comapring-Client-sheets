"""Build a new Kotak master from the latest workbook and compare it with the current master.

Outputs (written to ./output):
    - kotak_new_master.csv         : the freshly built master from the new workbook
    - status_flag_summary.csv      : per-sheet count of TXT_STATUS_FLAG values (A, I, ...)
    - new_rows.csv                 : ids present in new master but not in current master
    - deleted_rows.csv             : ids present in current master but missing from new master
    - mismatch_rows.csv            : ids present in both, but with at least one differing field
    - duplicate_rows_current.csv   : duplicate _id rows inside the current master
    - duplicate_rows_new.csv       : duplicate _id rows inside the new master
    - mismatch_report.csv          : long-format report listing each (id, column) that differs
    - mismatch_summary.csv         : per-column count of mismatches
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd

CURRENT_MASTER_FILE = Path(r"C:\Users\Mansi\Downloads\Kotak_current.csv")
NEW_MASTER_FILE = Path(r"C:\Users\Mansi\Downloads\25 May Model Master.xlsx")

OUTPUT_DIR = Path(__file__).resolve().parent / "output"

SHEETS = ["Pvt Car", "Misc D", "GCV", "PCV", "TW"]

COLUMN_MAP = {
    "VEHICLEMODELCODE": "_id",
    "MANUFACTURERCODE": "make_id",
    "MANUFACTURER": "make",
    "VEHICLEMODEL": "model",
    "TXT_VARIANT": "variant",
    "CUBICCAPACITY": "cc",
    "GROSSVEHICLEWEIGHT": "gvw",
    "SEATINGCAPACITY": "seatingCapacity",
    "TXT_FUEL": "fuel",
    "NUMBEROFWHEELS": "NO_OF_WHEELS",
    "VEHICLECLASSCODE": "class_code",
    "TXT_STATUS_FLAG": "status_flag",
}

# Columns used for the field-by-field mismatch check (intersection of what
# current master carries and what we map from the new workbook).
COMPARE_COLUMNS = [
    "make",
    "model",
    "variant",
    "cc",
    "fuel",
    "gvw",
    "seatingCapacity",
    "vehicleType",
]


def _compute_vehicle_type(source_sheet: str, no_of_wheels) -> str:
    """Apply the vehicleType rules described in the task."""
    if source_sheet == "Misc D":
        return "M"
    if source_sheet == "PCV":
        try:
            wheels = float(no_of_wheels)
        except (TypeError, ValueError):
            return ""
        if pd.isna(wheels):
            return ""
        if wheels >= 4:
            return "T"
    return ""


def _compute_gvw(source_sheet: str, no_of_wheels, original_gvw):
    """Apply the gvw rules described in the task.

    Misc D -> 2, Pvt Car -> 0, TW -> 0,
    PCV with 3 wheels -> 1, PCV with >=4 wheels -> 0.
    GCV (and any other sheet) keeps the original gvw.
    """
    if source_sheet == "Misc D":
        return 2
    if source_sheet == "Pvt Car":
        return 0
    if source_sheet == "TW":
        return 0
    if source_sheet == "PCV":
        try:
            wheels = float(no_of_wheels)
        except (TypeError, ValueError):
            return original_gvw
        if pd.isna(wheels):
            return original_gvw
        if wheels == 3:
            return 1
        if wheels >= 4:
            return 0
    return original_gvw


def build_new_master(excel_path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Return (combined master, status_flag summary)."""
    frames = []
    status_counts: list[dict] = []
    with pd.ExcelFile(excel_path) as xls:
        available = set(xls.sheet_names)
        for sheet in SHEETS:
            if sheet not in available:
                print(f"[warn] sheet not found in workbook: {sheet}")
                continue
            df = pd.read_excel(xls, sheet_name=sheet)
            missing = [c for c in COLUMN_MAP if c not in df.columns]
            if missing:
                print(f"[warn] sheet '{sheet}' missing source columns: {missing}")
            df = df[[c for c in COLUMN_MAP if c in df.columns]].rename(columns=COLUMN_MAP)

            if "status_flag" in df.columns:
                normalized = df["status_flag"].astype(str).str.strip().str.upper()
                normalized = normalized.replace({"NAN": "(blank)", "": "(blank)"})
                vc = normalized.value_counts(dropna=False).to_dict()
            else:
                vc = {}
            status_counts.append(
                {
                    "source_file": sheet,
                    "A": int(vc.get("A", 0)),
                    "I": int(vc.get("I", 0)),
                    "other": int(sum(v for k, v in vc.items() if k not in ("A", "I"))),
                    "total": int(sum(vc.values())),
                }
            )

            if "status_flag" in df.columns:
                df = df[df["status_flag"].astype(str).str.strip().str.upper() == "A"].copy()

            df["source_file"] = sheet
            df["vehicleType"] = df.apply(
                lambda row: _compute_vehicle_type(row["source_file"], row.get("NO_OF_WHEELS")),
                axis=1,
            )
            df["gvw"] = df.apply(
                lambda row: _compute_gvw(row["source_file"], row.get("NO_OF_WHEELS"), row.get("gvw")),
                axis=1,
            )
            frames.append(df)

    status_summary = pd.DataFrame(status_counts, columns=["source_file", "A", "I", "other", "total"])
    if not status_summary.empty:
        totals = {
            "source_file": "TOTAL",
            "A": int(status_summary["A"].sum()),
            "I": int(status_summary["I"].sum()),
            "other": int(status_summary["other"].sum()),
            "total": int(status_summary["total"].sum()),
        }
        status_summary = pd.concat([status_summary, pd.DataFrame([totals])], ignore_index=True)

    if not frames:
        return pd.DataFrame(), status_summary

    combined = pd.concat(frames, ignore_index=True)

    ordered = [
        "_id",
        "make_id",
        "make",
        "model",
        "variant",
        "cc",
        "gvw",
        "seatingCapacity",
        "fuel",
        "NO_OF_WHEELS",
        "class_code",
        "status_flag",
        "vehicleType",
        "source_file",
    ]
    ordered = [c for c in ordered if c in combined.columns]
    return combined[ordered], status_summary


def _normalize_id_series(series: pd.Series) -> pd.Series:
    """Coerce ids to a comparable string form (integers without trailing .0)."""
    def _one(v):
        if pd.isna(v):
            return ""
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        return str(v).strip()
    return series.map(_one)


def _normalize_cell(v) -> str:
    """Stringify a value for cell-level comparison so 5 vs 5.0 vs '5' match."""
    if pd.isna(v):
        return ""
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return str(v)
    return str(v).strip()


def compare_masters(current: pd.DataFrame, new: pd.DataFrame) -> dict[str, pd.DataFrame]:
    current = current.copy()
    new = new.copy()

    current["_id_key"] = _normalize_id_series(current["_id"])
    new["_id_key"] = _normalize_id_series(new["_id"])

    dup_current = current[current["_id_key"].duplicated(keep=False)].sort_values("_id_key")
    dup_new = new[new["_id_key"].duplicated(keep=False)].sort_values("_id_key")

    current_unique = current.drop_duplicates(subset="_id_key", keep="first")
    new_unique = new.drop_duplicates(subset="_id_key", keep="first")

    current_ids = set(current_unique["_id_key"])
    new_ids = set(new_unique["_id_key"])

    new_rows = new_unique[new_unique["_id_key"].isin(new_ids - current_ids)].copy()
    deleted_rows = current_unique[current_unique["_id_key"].isin(current_ids - new_ids)].copy()

    common_ids = current_ids & new_ids
    cur_common = current_unique[current_unique["_id_key"].isin(common_ids)].set_index("_id_key")
    new_common = new_unique[new_unique["_id_key"].isin(common_ids)].set_index("_id_key")

    compare_cols = [c for c in COMPARE_COLUMNS if c in cur_common.columns and c in new_common.columns]

    mismatch_records = []
    mismatch_ids: set[str] = set()
    for col in compare_cols:
        cur_vals = cur_common[col].map(_normalize_cell)
        new_vals = new_common[col].reindex(cur_common.index).map(_normalize_cell)
        diff_mask = cur_vals != new_vals
        diff_ids = cur_common.index[diff_mask]
        for _id in diff_ids:
            mismatch_records.append(
                {
                    "_id": _id,
                    "column": col,
                    "current_value": cur_vals.loc[_id],
                    "new_value": new_vals.loc[_id],
                }
            )
            mismatch_ids.add(_id)

    mismatch_report = pd.DataFrame(mismatch_records, columns=["_id", "column", "current_value", "new_value"])
    if not mismatch_report.empty:
        mismatch_summary = (
            mismatch_report.groupby("column").size().reset_index(name="mismatch_count").sort_values(
                "mismatch_count", ascending=False
            )
        )
    else:
        mismatch_summary = pd.DataFrame(columns=["column", "mismatch_count"])

    if mismatch_ids:
        cur_mis = cur_common.loc[list(mismatch_ids), compare_cols].add_prefix("current_")
        new_mis = new_common.loc[list(mismatch_ids), compare_cols].add_prefix("new_")
        mismatch_rows = pd.concat([cur_mis, new_mis], axis=1).reset_index().rename(columns={"_id_key": "_id"})
    else:
        cols = ["_id"] + [f"current_{c}" for c in compare_cols] + [f"new_{c}" for c in compare_cols]
        mismatch_rows = pd.DataFrame(columns=cols)

    for df in (new_rows, deleted_rows, dup_current, dup_new):
        df.drop(columns=["_id_key"], inplace=True, errors="ignore")

    return {
        "new_rows": new_rows,
        "deleted_rows": deleted_rows,
        "mismatch_rows": mismatch_rows,
        "mismatch_report": mismatch_report,
        "mismatch_summary": mismatch_summary,
        "duplicate_rows_current": dup_current,
        "duplicate_rows_new": dup_new,
    }


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    if not CURRENT_MASTER_FILE.exists():
        raise FileNotFoundError(CURRENT_MASTER_FILE)
    if not NEW_MASTER_FILE.exists():
        raise FileNotFoundError(NEW_MASTER_FILE)

    current_master = pd.read_csv(CURRENT_MASTER_FILE, low_memory=False)
    print(f"Loaded current master: {len(current_master)} rows")

    new_master, status_summary = build_new_master(NEW_MASTER_FILE)
    print(f"Built new master:      {len(new_master)} rows")

    new_master_path = OUTPUT_DIR / "kotak_new_master.csv"
    new_master.to_csv(new_master_path, index=False)
    print(f"  -> {new_master_path}")

    status_path = OUTPUT_DIR / "status_flag_summary.csv"
    status_summary.to_csv(status_path, index=False)
    print(f"  -> {status_path}")

    results = compare_masters(current_master, new_master)

    for name, df in results.items():
        path = OUTPUT_DIR / f"{name}.csv"
        df.to_csv(path, index=False)
        print(f"  -> {path}  ({len(df)} rows)")

    print("\nSummary")
    print(f"  current master rows         : {len(current_master)}")
    print(f"  new master rows             : {len(new_master)}")
    print(f"  new rows (added)            : {len(results['new_rows'])}")
    print(f"  deleted rows                : {len(results['deleted_rows'])}")
    print(f"  mismatch rows               : {len(results['mismatch_rows'])}")
    print(f"  duplicate ids in current    : {len(results['duplicate_rows_current'])}")
    print(f"  duplicate ids in new        : {len(results['duplicate_rows_new'])}")
    print("\n  TXT_STATUS_FLAG counts per source sheet:")
    print(status_summary.to_string(index=False))


if __name__ == "__main__":
    main()
