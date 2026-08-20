"""Build the new CHOLA GCV master from the insurer's raw GCV dump."""

import os

import pandas as pd

INPUT_FILE = r"C:\Users\Mansi\Downloads\INSURER_FILES 1 (1)\INSURER_FILES\CHOLA\CHOLA_INSURER_GCV.csv"
OUTPUT_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "chola_gcv_master.csv")

# new master column -> insurer file column
COLUMN_MAP = {
    "make": "MANUFACTURER",
    "model": "VEHICLEMODEL",
    "model_id": "VEHICLEMODELCODE",
    "variant": "TXT_VARIANT",
    "cc": "CUBICCAPACITY",
    "seatingCapacity": "SEATINGCAPACITY",
    "fuel": "FUELTYPE",
    "gvw": "GROSSVEHICLEWEIGHT",
    "NO_OF_WHEELS": "NUMBEROFWHEELS",
}

FUEL_MAP = {
    "ELECTRICAL": "ELECTRIC",
    "BUILT IN CNG KIT": "CNG",
    "BUILT IN LPG KIT": "LPG",
    "LPG KIT": "LPG",
    "CNG KIT": "CNG",
    "BUILT IN LNG KIT": "LNG",
}

OUTPUT_COLUMNS = [
    "_id",
    "make",
    "make_id",
    "model",
    "model_id",
    "variant",
    "cc",
    "seatingCapacity",
    "fuel",
    "gvw",
    "NO_OF_WHEELS",
]


def build_master():
    src = pd.read_csv(INPUT_FILE, dtype=str, keep_default_na=False)

    missing = [col for col in COLUMN_MAP.values() if col not in src.columns]
    if missing:
        raise ValueError(f"Missing columns in input file: {missing}")

    master = pd.DataFrame()
    for new_col, src_col in COLUMN_MAP.items():
        master[new_col] = src[src_col].str.strip()

    # normalise fuel names; anything not in the map stays as-is
    master["fuel"] = master["fuel"].replace(FUEL_MAP)

    master["_id"] = ["CV_" + str(i) for i in range(1, len(master) + 1)]
    master["make_id"] = "NA"

    master = master[OUTPUT_COLUMNS]
    master.to_csv(OUTPUT_FILE, index=False)

    print(f"Rows written : {len(master)}")
    print(f"Output file  : {OUTPUT_FILE}")
    print("\nFuel value counts in new master:")
    print(master["fuel"].value_counts())


if __name__ == "__main__":
    build_master()
