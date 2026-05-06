from pathlib import Path

import pandas as pd

OUTPUT_DIR = Path(__file__).resolve().parent.parent / "output"
# COMBINED_FILE = OUTPUT_DIR / "SBI_master_with IDS.csv"
COMBINED_FILE = OUTPUT_DIR / "SBI_master_with IDS_5th_May.csv"

MASTER_FILES = [
    "PrivateCar_master_5th_May.csv",
    "Two_wheeler_master_5th_May.csv",
    "GCV_master_5th_May.csv",
    "PCV_master_5th_May.csv",
    "MISC_master_5th_May.csv",
]

PREFIX_MAP = {
    "PrivateCar": "4W_",
    "GCV": "CV_",
    "MISC": "MISC_",
    "Two_Wheeler": "TW_",
    "PCV": "PCV_",
}


def _fmt_id(v):
    if pd.isna(v):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def add_id_column(df: pd.DataFrame) -> pd.DataFrame:
    prefixes = df["source_file"].map(PREFIX_MAP).fillna("")
    df["_id"] = (
        prefixes
        + df["make_id"].map(_fmt_id)
        + df["model_id"].map(_fmt_id)
        + df["variant_id"].map(_fmt_id)
    )
    cols = ["_id"] + [c for c in df.columns if c != "_id"]
    return df[cols]


def combine():
    frames = []
    for name in MASTER_FILES:
        path = OUTPUT_DIR / name
        if not path.exists():
            print(f"Skipping missing file: {path}")
            continue
        df = pd.read_csv(path)
        print(f"{name}: {len(df)} rows")
        frames.append(df)

    if not frames:
        raise FileNotFoundError(f"No master CSVs found in {OUTPUT_DIR}")

    combined = pd.concat(frames, ignore_index=True)
    print(f"Combined rows: {len(combined)}")
    return combined


def main():
    combined = combine()
    combined = add_id_column(combined)
    COMBINED_FILE.parent.mkdir(parents=True, exist_ok=True)
    combined.to_csv(COMBINED_FILE, index=False)
    print(f"Saved combined master to {COMBINED_FILE}")


if __name__ == "__main__":
    main()
