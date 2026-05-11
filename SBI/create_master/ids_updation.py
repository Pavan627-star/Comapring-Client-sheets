from pathlib import Path

import pandas as pd

INPUT_FILE = Path(r"C:\Users\Mansi\Downloads\SBI Updated master sheet 1.csv")
OUTPUT_DIR = Path(__file__).resolve().parent.parent / "output"
OUTPUT_FILE = OUTPUT_DIR / "updated_SBI_Master_IDs_ch_8th_May.csv"


def _fmt_id(v):
    if pd.isna(v):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def update_id_column(df: pd.DataFrame) -> pd.DataFrame:
    df["_id"] = (
        df["make_id"].map(_fmt_id)
        + "_"
        + df["model_id"].map(_fmt_id)
        + "_"
        + df["variant_id"].map(_fmt_id)
    )
    cols = ["_id"] + [c for c in df.columns if c != "_id"]
    return df[cols]


def main():
    if not INPUT_FILE.exists():
        raise FileNotFoundError(f"Input file not found: {INPUT_FILE}")

    df = pd.read_csv(INPUT_FILE)
    print(f"Loaded {len(df)} rows from {INPUT_FILE}")

    df = update_id_column(df)
    print(f"Sample updated IDs: {df['_id'].head(3).tolist()}")

    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(OUTPUT_FILE, index=False)
    print(f"Saved updated master to {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
