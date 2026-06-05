from pathlib import Path

import pandas as pd

INPUT_FILE = Path(__file__).resolve().parent.parent / "output" / "updated_SBI_Master_IDs_ch_8th_May.csv"
OUTPUT_DIR = Path(__file__).resolve().parent.parent / "output"
OUTPUT_FILE = OUTPUT_DIR / "duplicate_ids_8th_may.csv"


def main():
    df = pd.read_csv(INPUT_FILE, dtype=str)

    if "_id" not in df.columns:
        raise ValueError(f"'_id' column not found in {INPUT_FILE}")

    dup_mask = df["_id"].duplicated(keep=False) & df["_id"].notna()
    duplicates = df[dup_mask].sort_values("_id")

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    duplicates.to_csv(OUTPUT_FILE, index=False)

    total_dup_rows = len(duplicates)
    unique_dup_ids = duplicates["_id"].nunique()
    print(f"Found {total_dup_rows} duplicate rows across {unique_dup_ids} unique _id values.")
    print(f"Saved to: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
