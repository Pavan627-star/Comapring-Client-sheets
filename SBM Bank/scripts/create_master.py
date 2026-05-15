import os
import pandas as pd


DIGIT_FILE = r"C:\Users\Mansi\Downloads\Vehicle Master for mapping\DIGIT_Vehicle_Master.xlsx"
TWO_WHEELER_FILE = r"C:\Users\Mansi\Downloads\Vehicle Master for mapping\TWO WHEELER PACKAGE POLICY_Make_Model_Master_icici.csv"
PVT_CAR_FILE = r"C:\Users\Mansi\Downloads\Vehicle Master for mapping\PRIVATE CAR PACKAGE POLICY_Make_Model_Master_icici.csv"
USGI_FILE = r"C:\Users\Mansi\Downloads\Vehicle Master for mapping\USGI MAKE AND MODEL MASTER - AS ON 05.05.2025.xlsb"
USGI_SHEET = "MAKE MODEL 05.05.2025"

OUTPUT_DIR = r"C:\mapper\Comapring-Client-sheets\SBM Bank\output"
OUTPUT_FILE = os.path.join(OUTPUT_DIR, "SBM_master_14th_may.csv")

MASTER_COLUMNS = [
    "_id",
    "make",
    "make_id",
    "model",
    "model_id",
    "variant",
    "bodyType",
    "seatingCapacity",
    "cc",
    "fuel",
    "gvw",
    "NO_OF_WHEELS",
    "vehicleType",
    "classCode",
    "vehClass",
    "source_file",
]


def _clean_id_part(val):
    if pd.isna(val):
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def _combined_id(row, class_col, mfr_col, model_col):
    return f"{_clean_id_part(row[class_col])}_{_clean_id_part(row[mfr_col])}_{_clean_id_part(row[model_col])}"


def _project(df, mapping, source_name):
    out = pd.DataFrame()
    for final_col in MASTER_COLUMNS:
        if final_col == "source_file":
            out[final_col] = source_name
            continue
        src = mapping.get(final_col)
        if src is None:
            out[final_col] = pd.NA
        elif callable(src):
            out[final_col] = src(df)
        else:
            out[final_col] = df[src]
    return out


def load_digit():
    print("Loading DIGIT master...")
    df = pd.read_excel(DIGIT_FILE)
    print(f"  Rows: {len(df)}")
    mapping = {
        "_id": "vehicle_code",
        "make": "make",
        "model": "model",
        "variant": "variant",
        "bodyType": "body_type",
        "seatingCapacity": "seating_capacity",
        "cc": "cubic_capacity",
        "fuel": "fuel_type",
        "NO_OF_WHEELS": "no_of_wheels",
        "vehicleType": "vehicle_type",
        "gvw": lambda d: pd.NA,
    }
    return _project(df, mapping, "DIGIT_Vehicle_Master.xlsx")


def load_icici_csv(path, source_name):
    print(f"Loading {source_name}...")
    df = pd.read_csv(path)
    print(f"  Rows: {len(df)}")
    mapping = {
        "_id": lambda d: d.apply(
            lambda r: _combined_id(r, "VehicleClassCode", "VehicleManufactureCode", "VehicleModelCode"),
            axis=1,
        ),
        "make": "Manufacture",
        "make_id": "VehicleManufactureCode",
        "model": "VehicleModel",
        "model_id": "VehicleModelCode",
        "variant": "VehicleModel",
        "cc": "CubicCapacity",
        "seatingCapacity": "SeatingCapacity",
        "fuel": "FuelType",
        "gvw": "GVW",
        "NO_OF_WHEELS": "NumberOfWheels",
        "classCode": "VehicleClassCode",
    }
    return _project(df, mapping, source_name)


def load_usgi():
    print("Loading USGI master...")
    df = pd.read_excel(USGI_FILE, sheet_name=USGI_SHEET, engine="pyxlsb")
    print(f"  Rows: {len(df)}")
    mapping = {
        "_id": lambda d: d.apply(
            lambda r: _combined_id(r, "VEHICLECLASSCODE", "MANUFACTURER CODE", "VEHICLEMODELCODE"),
            axis=1,
        ),
        "make": "MANUFACTURER",
        "make_id": "MANUFACTURER CODE",
        "model": "VEHICLEMODEL",
        "model_id": "VEHICLEMODELCODE",
        "variant": "VEHICLEMODEL",
        "NO_OF_WHEELS": "NUMBEROFWHEELS",
        "cc": "CUBICCAPACITY",
        "fuel": "FUEL_TYPE",
        "gvw": "GROSSVEHICLEWEIGHT",
        "seatingCapacity": "SEATINGCAPACITY",
        "vehicleType": "VEHICLECLASSCODE NAME",
        "classCode": "VEHICLECLASSCODE",
        "vehClass": "SUB CLASS NAME",
        "bodyType": "BODYTYPE",
    }
    return _project(df, mapping, "USGI MAKE AND MODEL MASTER - AS ON 05.05.2025.xlsb")


def run():
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    parts = [
        load_digit(),
        load_icici_csv(TWO_WHEELER_FILE, "TWO WHEELER PACKAGE POLICY_Make_Model_Master_icici.csv"),
        load_icici_csv(PVT_CAR_FILE, "PRIVATE CAR PACKAGE POLICY_Make_Model_Master_icici.csv"),
        load_usgi(),
    ]

    master = pd.concat(parts, ignore_index=True)
    master = master[MASTER_COLUMNS]

    print("\nWriting output...")
    master.to_csv(OUTPUT_FILE, index=False)

    print("\n--- Summary ---")
    for p, name in zip(parts, ["DIGIT", "TWO_WHEELER", "PVT_CAR", "USGI"]):
        print(f"  {name:<12}: {len(p)} rows")
    print(f"  {'TOTAL':<12}: {len(master)} rows")
    print(f"\nOutput: {OUTPUT_FILE}")


if __name__ == "__main__":
    run()
