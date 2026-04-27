from pathlib import Path

import pandas as pd

OUTPUT_DIR = Path(__file__).resolve().parent.parent / "output"
COMBINED_FILE = OUTPUT_DIR / "SBI_master.csv"

MASTER_FILES = [
    "PrivateCar_master.csv",
    "Two_wheeler_master.csv",
    "GCV_master.csv",
    "PCV_master.csv",
    "MISC_master.csv",
]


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
    COMBINED_FILE.parent.mkdir(parents=True, exist_ok=True)
    combined.to_csv(COMBINED_FILE, index=False)
    print(f"Saved combined master to {COMBINED_FILE}")


if __name__ == "__main__":
    main()
