"""Build the final FG master from the FG prod API pull + our current master.

Usage:
    python scripts/fg_build_final_master.py [api_pull.(json|csv)] [current_master.csv]

Defaults: data/new_master_fg_prod_01Dec2026.csv and data/final_fg_master.csv.
The API pull can be the raw Apidog/API response JSON ({"Data": [...]}) or the
CSV written by fetch_data_prod_api.py.

Rules (known FG data defects handled here):
  * Only Active rows (status compared case-insensitively) go into the master.
  * Duplicate IDs: keep the row whose vehicleType class matches the class the
    ID prefix (first 2 digits) carries everywhere else; then prefer gvw > 0.
  * model: FG sends Variant in the model column. Keep our master's model for
    known IDs, else take the model name our master uses for that model_id,
    else fall back to FG's value (flagged).
  * variant_id: our convention = ID without its 2-digit class prefix.
  * fuel: trim, fix typos/codes; NA -> blank.
  * vehicleType -> short code + gvw override via VEHICLE_RULES (A4/AB added).
  * Text trimmed and repeated spaces collapsed.

Outputs (output/):
  final_fg_master_<TAG>.csv
  fg_final_master_report_<TAG>.xlsx
"""

import json
import sys
from datetime import date
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = ROOT / "data"
OUTPUT_DIR = ROOT / "output"
TAG = date.today().strftime("%d%b%Y")

API_PULL = Path(sys.argv[1]) if len(sys.argv) > 1 else DATA_DIR / "new_master_fg_prod_01Dec2026.csv"
CURRENT_MASTER = Path(sys.argv[2]) if len(sys.argv) > 2 else DATA_DIR / "final_fg_master.csv"

FINAL_COLS = [
    "_id", "make", "make_id", "model", "model_id", "variant", "variant_id",
    "seatingCapacity", "cc", "fuel", "gvw", "vehicleType",
]
COMPARE_COLS = [c for c in FINAL_COLS if c != "_id"]
NUMERIC_COLS = ["make_id", "model_id", "variant_id", "seatingCapacity", "cc", "gvw"]
ZERO_FILL_COLS = ["seatingCapacity", "cc", "gvw"]
TEXT_COLS = ["make", "model", "variant", "fuel", "vehicleType"]

FUEL_MAP = {
    "BATTERY(B)": "ELECTRIC",
    "BATTEY(B)": "ELECTRIC",
    "PH": "PETROL/HYBRID",
    "DH": "DIESEL/HYBRID",
    "NA": "",
}

# vehicleType class -> (short code, gvw override; None keeps FG's gvw)
VEHICLE_RULES = {
    "PV": ("", 0), "PE": ("", 0), "HY": ("", 0), "TW": ("", 0), "3W": ("", 1),
    "CA": ("T", 0), "C2": ("T", 0), "C3": ("T", 0), "C4": ("TWT", 0), "QP": ("T", 0),
    "A1": ("", None), "A2": ("", None), "A3": ("", None),
    "A4": ("", None),   # NEW: goods 3W private carrier, treated like A3
    "M1": ("M", 2), "M2": ("M", 2), "B": ("M", 2),
    "CC": ("", 1), "CB": ("", 1), "AA": ("", 1),
    "AB": ("", None),   # NEW: e-cart goods 3W private carrier; keep FG gvw (as our master does)
}


def clean_text(s: pd.Series) -> pd.Series:
    return (s.fillna("").astype(str).str.strip().str.upper()
            .str.replace(r"\s+", " ", regex=True))


def to_int_str(s: pd.Series) -> pd.Series:
    n = pd.to_numeric(s, errors="coerce")
    return n.map(lambda v: "" if pd.isna(v) else str(int(v)))


def vclass(vt: pd.Series) -> pd.Series:
    return vt.fillna("").astype(str).str.strip().str.extract(r"^([A-Z0-9]+)", expand=False).fillna("")


def load_api(path: Path) -> pd.DataFrame:
    if path.suffix.lower() == ".json":
        with open(path, encoding="utf-8") as f:
            payload = json.load(f)
        if str(payload.get("StatusCode")) != "0":
            raise ValueError(f"API error in file: {payload.get('ErrorMessage')}")
        df = pd.DataFrame(payload["Data"])
    else:
        df = pd.read_csv(path, dtype=str, keep_default_na=False)
    return df.fillna("").astype(str)


def load_ours(path: Path) -> pd.DataFrame:
    df = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="latin1")
    df.columns = df.columns.str.strip()
    df["_id"] = df["_id"].str.strip().str.lstrip("0")
    df = df[df["_id"] != ""].drop_duplicates("_id", keep="last")
    for c in TEXT_COLS:
        df[c] = clean_text(df[c])
    for c in NUMERIC_COLS:
        df[c] = to_int_str(df[c])
    for c in ZERO_FILL_COLS:
        df[c] = df[c].replace("", "0")
    return df[FINAL_COLS].reset_index(drop=True)


def resolve_duplicates(api: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """One row per ID; returns (deduped, dropped rows with reason)."""
    api = api.copy()
    api["_cls"] = vclass(api["vehicleType"])
    api["_pfx"] = api["ID"].str[:2]
    single = api[~api["ID"].duplicated(keep=False)]
    pfx_cls = single.groupby("_pfx")["_cls"].agg(lambda s: s.mode().iat[0])

    api["_cls_ok"] = (api["_cls"] == api["_pfx"].map(pfx_cls)).astype(int)
    api["_gvw_ok"] = (pd.to_numeric(api["gvw"], errors="coerce").fillna(0) > 0).astype(int)
    api["_row"] = range(len(api))
    api = api.sort_values(["ID", "_cls_ok", "_gvw_ok", "_row"], ascending=[True, False, False, True])
    keep = ~api["ID"].duplicated(keep="first")
    dropped = api[~keep].copy()
    dropped["drop_reason"] = (dropped["_cls_ok"].map({0: "vehicleType does not match ID class", 1: ""})
                              + dropped["_gvw_ok"].map({0: " / gvw 0", 1: ""})).str.strip(" /")
    dropped.loc[dropped["drop_reason"] == "", "drop_reason"] = "same class & gvw; kept first row (check name)"
    cols = [c for c in api.columns if not c.startswith("_")]
    return api[keep][cols].sort_values("ID").reset_index(drop=True), dropped[cols + ["drop_reason"]]


def normalise_api(api: pd.DataFrame) -> pd.DataFrame:
    df = api.rename(columns={"ID": "_id", "Variant": "variant", "CC": "cc"}).copy()
    df["_id"] = df["_id"].str.strip().str.lstrip("0")
    df["vehicleType_raw"] = df["vehicleType"].str.strip()
    df["fg_model_raw"] = clean_text(df["model"])
    df["variant_id"] = df["_id"].str[2:]
    df["fuel"] = clean_text(df["fuel"]).replace(FUEL_MAP)

    cls = vclass(df["vehicleType"])
    for k, (vt, gvw) in VEHICLE_RULES.items():
        m = cls == k
        df.loc[m, "vehicleType"] = vt
        if gvw is not None:
            df.loc[m, "gvw"] = str(gvw)
    df["unmapped_vehicleType"] = ~cls.isin(VEHICLE_RULES)

    for c in TEXT_COLS:
        df[c] = clean_text(df[c])
    for c in NUMERIC_COLS:
        df[c] = to_int_str(df[c])
    for c in ZERO_FILL_COLS:  # our master stores blank cc/gvw/seats as 0
        df[c] = df[c].replace("", "0")
    return df


def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    print(f"API pull       : {API_PULL}")
    print(f"Current master : {CURRENT_MASTER}")

    raw = load_api(API_PULL)
    ours = load_ours(CURRENT_MASTER)
    print(f"API rows {len(raw):,} | unique IDs {raw['ID'].nunique():,} | our master {len(ours):,}")

    status = raw["VehicleStatus"].str.strip().str.lower()
    inactive = raw[status != "active"].copy()
    active = raw[status == "active"].copy()

    deduped, dup_dropped = resolve_duplicates(active)
    print(f"Inactive rows dropped  : {len(inactive):,}")
    print(f"Duplicate rows dropped : {len(dup_dropped):,} ({dup_dropped['ID'].nunique():,} IDs)")

    new = normalise_api(deduped)

    # ---- model: FG model == Variant, so recover the base model name ----------
    our_model_by_id = ours.set_index("_id")["model"]
    our_model_by_mid = ours[ours["model"] != ""].groupby("model_id")["model"].agg(lambda s: s.mode().iat[0])
    by_id = new["_id"].map(our_model_by_id)
    by_mid = new["model_id"].map(our_model_by_mid)
    new["model"] = by_id.fillna(by_mid).fillna(new["fg_model_raw"])
    new["model_source"] = "our_master_id"
    new.loc[by_id.isna() & by_mid.notna(), "model_source"] = "our_master_model_id"
    new.loc[by_id.isna() & by_mid.isna(), "model_source"] = "FG_value_(=variant)_CHECK"

    # variant_id: keep ours where present so existing ids don't change
    our_vid = ours.set_index("_id")["variant_id"].replace("", pd.NA)
    new["variant_id"] = new["_id"].map(our_vid).fillna(new["variant_id"])

    # Duplicate IDs FG sends with two classes (e.g. HY + CA): for IDs already in
    # our master, keep our vehicleType/gvw until FG fixes the duplicate.
    conflict_ids = set(dup_dropped["ID"].str.lstrip("0"))
    keep_ours = new["_id"].isin(conflict_ids) & new["_id"].isin(set(ours["_id"]))
    ours_idx = ours.set_index("_id")
    for c in ["vehicleType", "gvw"]:
        new.loc[keep_ours, c] = new.loc[keep_ours, "_id"].map(ours_idx[c])
    print(f"Duplicate IDs kept as in our master: {int(keep_ours.sum()):,}")

    final = new[FINAL_COLS].copy()

    # ---- diff vs our master ---------------------------------------------------
    our_ids, new_ids = set(ours["_id"]), set(final["_id"])
    added = new[~new["_id"].isin(our_ids)]
    removed = ours[~ours["_id"].isin(new_ids)].copy()
    raw_ids = set(raw["ID"].str.lstrip("0"))
    inactive_ids = set(inactive["ID"].str.lstrip("0"))
    removed["reason"] = removed["_id"].map(
        lambda i: "INACTIVE in FG" if i in inactive_ids else ("not in FG pull" if i not in raw_ids else "other"))

    m = ours.merge(new, on="_id", suffixes=("_ours", "_fg"))
    changes = []
    for c in COMPARE_COLS:
        d = m[m[f"{c}_ours"] != m[f"{c}_fg"]]
        if len(d):
            changes.append(pd.DataFrame({
                "_id": d["_id"], "make": d["make_fg"], "model": d["model_ours"],
                "variant": d["variant_fg"], "column": c, "our_value": d[f"{c}_ours"],
                "new_value": d[f"{c}_fg"], "fg_vehicleType_raw": d["vehicleType_raw"]}))
    changes = pd.concat(changes, ignore_index=True) if changes else pd.DataFrame(
        columns=["_id", "make", "model", "variant", "column", "our_value", "new_value", "fg_vehicleType_raw"])

    # ---- data-quality flags on FG data ---------------------------------------
    num = lambda c: pd.to_numeric(new[c], errors="coerce").fillna(0)
    rc = vclass(new["vehicleType_raw"])
    flags = []
    def flag(mask, issue):
        if mask.any():
            x = new.loc[mask, ["_id", "make", "fg_model_raw", "variant", "seatingCapacity", "cc", "fuel", "gvw", "vehicleType_raw"]].copy()
            x.insert(0, "issue", issue)
            flags.append(x)
    flag(new["unmapped_vehicleType"], "vehicleType class not in VEHICLE_RULES")
    flag(new["model_source"].str.startswith("FG"), "no base model name available (FG model = variant)")
    flag(rc.isin(["TW", "C4"]) & (num("seatingCapacity") > 3), "two-wheeler with > 3 seats")
    flag(rc.isin(["A1", "A2", "A3", "A4"]) & (num("gvw") == 0), "goods vehicle with gvw 0")
    flag((new["fuel"] == "ELECTRIC") & (num("cc") > 0), "electric vehicle with cc > 0")
    flag(rc.isin(["PV"]) & (new["fuel"] != "ELECTRIC") & (num("cc") == 0), "private car non-EV with cc 0/blank")
    flag(new["fuel"] == "", "fuel blank / NA")
    flag(new["_id"].str.len() != 12, "ID length not 12")
    flags = pd.concat(flags, ignore_index=True) if flags else pd.DataFrame()

    # ---- write ---------------------------------------------------------------
    final_csv = OUTPUT_DIR / f"final_fg_master_{TAG}.csv"
    report = OUTPUT_DIR / f"fg_final_master_report_{TAG}.xlsx"
    final.to_csv(final_csv, index=False)

    summary = pd.DataFrame([
        ("API rows", len(raw)), ("API unique IDs", raw["ID"].nunique()),
        ("inactive rows dropped", len(inactive)), ("duplicate rows dropped", len(dup_dropped)),
        ("our master rows", len(ours)), ("final master rows", len(final)),
        ("new IDs (not in our master)", len(added)), ("IDs removed from our master", len(removed)),
        ("IDs with >=1 changed value", changes["_id"].nunique()), ("total changed values", len(changes)),
        ("model from our master (by id)", int((new["model_source"] == "our_master_id").sum())),
        ("model from our master (by model_id)", int((new["model_source"] == "our_master_model_id").sum())),
        ("model fallback to FG value", int(new["model_source"].str.startswith("FG").sum())),
        ("FG data-quality flags", len(flags)),
    ], columns=["metric", "value"])

    with pd.ExcelWriter(report, engine="openpyxl") as w:
        summary.to_excel(w, sheet_name="summary", index=False)
        changes["column"].value_counts().rename_axis("column").reset_index(name="count").to_excel(
            w, sheet_name="changes_by_column", index=False)
        changes.to_excel(w, sheet_name="changed_values", index=False)
        added[FINAL_COLS + ["model_source", "vehicleType_raw"]].to_excel(w, sheet_name="new_ids", index=False)
        removed.to_excel(w, sheet_name="removed_ids", index=False)
        dup_dropped.to_excel(w, sheet_name="duplicate_rows_dropped", index=False)
        inactive.to_excel(w, sheet_name="inactive_rows", index=False)
        if len(flags):
            flags.groupby("issue").size().rename("count").reset_index().to_excel(w, sheet_name="fg_issue_counts", index=False)
            flags.to_excel(w, sheet_name="fg_data_issues", index=False)

    print(summary.to_string(index=False))
    if len(changes):
        print("changes by column:", changes["column"].value_counts().to_dict())
    if len(flags):
        print("FG issues:", flags["issue"].value_counts().to_dict())
    print(f"Saved: {final_csv}\nSaved: {report}")


if __name__ == "__main__":
    main()
