"""
Build the NATIONAL vehicle master from the four insurer source files.

Sources
    NATIONAL_PRIVATE_CAR.xlsx  -> private car   (gvw forced to 0)
    NATIONAL_TWV.xlsx          -> two wheeler   (gvw forced to 0)
    National GCCV.xlsx         -> GCCV          (gvw = VEHICLE_WEIGHT)
    NATIONAL_PCV.xlsx          -> PCV           (gvw = VEHICLE_WEIGHT)

Output
    NATIONAL_MASTER.xlsx with the columns
    _id, make_id, make, model_id, model, variant_id, variant, cc, fuel,
    seatingCapacity, gvw, vehicleType, source_file
"""

import os

import pandas as pd

SOURCE_DIR = r"C:\Users\Mansi\Downloads\INSURER_FILES 1 (1)\INSURER_FILES\NATIONAL"
OUTPUT_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "NATIONAL_MASTER.csv")

# Final master column order.
MASTER_COLUMNS = [
    "_id",
    "make_id",
    "make",
    "model_id",
    "model",
    "variant_id",
    "variant",
    "cc",
    "fuel",
    "seatingCapacity",
    "gvw",
    "vehicleType",
    "source_file",
]

# Fuel description -> fuel id (T_NIC_MOTOR_VEH_FUEL_TYPE).
FUEL_MAP = {
    "LPG": 3,
    "PETROL": 1,
    "HYBRID ELECTRIC": 8,
    "BIO DIESEL": 6,
    "CNG": 5,
    "DUO": 7,
    "DIESEL": 2,
    "BATTERY/ELECTRIC": 4,
    "MUV": 9,
    "PHEV": 12,
}

# The source files store fuel as the numeric code, and the master carries the
# description, so the lookup used while building is code -> description.
FUEL_CODE_TO_NAME = {code: name for name, code in FUEL_MAP.items()}

# Column mapping per source file. A tuple of names means "use the first one present"
# (GCCV / PCV ship the fuel column as FUEL_CODE, some extracts use FUEL_TYPE_CODE).
SOURCES = [
    {
        "file": "NATIONAL_PRIVATE_CAR.xlsx",
        "label": "PRIVATE CAR",
        "mapping": {
            "_id": "SERIAL_NO",
            "make_id": "NIC_MAKE_CODE",
            "make": "NIC_MAKE_NAME",
            "model_id": "NIC_MODEL_CODE",
            "model": "NIC_MODEL_NAME",
            "variant_id": "NIC_VARIANT_CODE",
            "variant": "NIC_VARIANT_NAME",
            "cc": "CUBIC_CAPACITY",
            "fuel": "NIC_FUEL_TYPE_CODE",
            "seatingCapacity": "SEATING_CAPACITY",
        },
        "gvw": 0,  # constant
    },
    {
        "file": "NATIONAL_TWV.xlsx",
        "label": "TWO WHEELER",
        "mapping": {
            "_id": "SERIAL_NO",
            "make_id": "NIC_MAKE_CODE",
            "make": "NIC_MAKE_NAME",
            "model_id": "NIC_MODEL_CODE",
            "model": "NIC_MODEL_NAME",
            "variant_id": "NIC_VARIANT_CODE",
            "variant": "NIC_VARIANT_NAME",
            "cc": "CUBIC_CAPACITY",
            "fuel": "NIC_FUEL_TYPE_CODE",
            "seatingCapacity": "SEATING_CAPACITY",
        },
        "gvw": 0,  # constant
    },
    {
        "file": "National GCCV.xlsx",
        "label": "GCCV",
        "mapping": {
            "_id": "SERIAL_NO",
            "make_id": "MAKE_CODE",
            "make": "MAKE_NAME",
            "model_id": "MODEL_CODE",
            "model": "MODEL_NAME",
            "variant_id": "VARIANT_CODE",
            "variant": "VARIANT_NAME",
            "cc": "CUBIC_CAPACITY",
            "fuel": ("FUEL_TYPE_CODE", "FUEL_CODE"),
            "seatingCapacity": "SEATING_CAPACITY",
            "gvw": "VEHICLE_WEIGHT",
        },
    },
    {
        "file": "NATIONAL_PCV.xlsx",
        "label": "PCV",
        "mapping": {
            "_id": "SERIAL_NO",
            "make_id": "MAKE_CODE",
            "make": "MAKE_NAME",
            "model_id": "MODEL_CODE",
            "model": "MODEL_NAME",
            "variant_id": "VARIANT_CODE",
            "variant": "VARIANT_NAME",
            "cc": "CUBIC_CAPACITY",
            "fuel": ("FUEL_TYPE_CODE", "FUEL_CODE"),
            "seatingCapacity": "SEATING_CAPACITY",
        },
        # PCV ships weight under VEHICLE_WEIGHT as well.
        "gvw_column": "VEHICLE_WEIGHT",
    },
]


def resolve_column(df, candidates, file_name, target):
    """Return the first candidate column present in df, else raise."""
    if isinstance(candidates, str):
        candidates = (candidates,)
    for name in candidates:
        if name in df.columns:
            return name
    raise KeyError(
        "{}: none of the columns {} (needed for '{}') exist. Available: {}".format(
            file_name, list(candidates), target, list(df.columns)
        )
    )


def clean_id(series):
    """Codes read as floats (1234.0) get written back as clean integers/strings."""
    def convert(value):
        if pd.isna(value):
            return ""
        if isinstance(value, float) and value.is_integer():
            return int(value)
        return value

    return series.map(convert)


def clean_number(series):
    """Numeric fields: blank when missing, int when whole."""
    numeric = pd.to_numeric(series, errors="coerce")

    def convert(value):
        if pd.isna(value):
            return ""
        if float(value).is_integer():
            return int(value)
        return value

    return numeric.map(convert)


def clean_text(series):
    return series.fillna("").astype(str).str.strip()


def map_fuel(series, file_name):
    """
    Resolve the source fuel value to its description for the master.

    Numeric codes are looked up in FUEL_CODE_TO_NAME (1 -> PETROL, 2 -> DIESEL,
    ...). A value that is already a description is kept, normalised to the
    spelling in FUEL_MAP. Anything unrecognised becomes blank and is reported.
    """
    unmapped = {}

    def convert(value):
        if pd.isna(value) or str(value).strip() == "":
            return ""
        # Numeric code -> description.
        try:
            code = int(float(value))
        except (TypeError, ValueError):
            code = None
        if code is not None:
            if code in FUEL_CODE_TO_NAME:
                return FUEL_CODE_TO_NAME[code]
            unmapped[code] = unmapped.get(code, 0) + 1
            return ""
        # Already a description -> keep it, using the canonical spelling.
        key = str(value).strip().upper()
        if key in FUEL_MAP:
            return key
        unmapped[key] = unmapped.get(key, 0) + 1
        return ""

    mapped = series.map(convert)
    if unmapped:
        details = ", ".join(
            "{!r} x{}".format(k, v) for k, v in sorted(unmapped.items(), key=lambda kv: -kv[1])
        )
        print("    ! unmapped fuel values blanked in {}: {}".format(file_name, details))
    return mapped


def write_master(master, path):
    """Write to CSV or Excel, whichever the OUTPUT_FILE extension asks for."""
    extension = os.path.splitext(path)[1].lower()
    if extension == ".csv":
        master.to_csv(path, index=False, encoding="utf-8-sig")
    elif extension in (".xlsx", ".xlsm"):
        master.to_excel(path, index=False, sheet_name="MASTER")
    else:
        raise ValueError(
            "unsupported output extension {!r} - use .csv or .xlsx".format(extension)
        )


def build_segment(config):
    """Read one source file and return it shaped to MASTER_COLUMNS."""
    path = os.path.join(SOURCE_DIR, config["file"])
    print("-> reading {}".format(config["file"]))
    source = pd.read_excel(path, sheet_name=0)
    print("    rows: {}".format(len(source)))

    out = pd.DataFrame(index=source.index)
    mapping = config["mapping"]

    for target in ["_id", "make_id", "model_id", "variant_id"]:
        column = resolve_column(source, mapping[target], config["file"], target)
        out[target] = clean_id(source[column])

    for target in ["make", "model", "variant"]:
        column = resolve_column(source, mapping[target], config["file"], target)
        out[target] = clean_text(source[column])

    for target in ["cc", "seatingCapacity"]:
        column = resolve_column(source, mapping[target], config["file"], target)
        out[target] = clean_number(source[column])

    fuel_column = resolve_column(source, mapping["fuel"], config["file"], "fuel")
    out["fuel"] = map_fuel(source[fuel_column], config["file"])

    # gvw: a fixed constant for private car / two wheeler, VEHICLE_WEIGHT otherwise.
    if "gvw" in config:
        out["gvw"] = config["gvw"]
    else:
        gvw_column = resolve_column(
            source, config.get("gvw_column", mapping.get("gvw")), config["file"], "gvw"
        )
        out["gvw"] = clean_number(source[gvw_column])

    out["vehicleType"] = ""  # kept blank by design
    out["source_file"] = config["file"]

    return out[MASTER_COLUMNS]


def main():
    segments = []
    for config in SOURCES:
        segment = build_segment(config)
        segments.append(segment)
        print("    mapped: {} rows\n".format(len(segment)))

    master = pd.concat(segments, ignore_index=True)

    print("=" * 60)
    print("total master rows: {}".format(len(master)))
    print(master["source_file"].value_counts().to_string())

    duplicate_ids = master["_id"].duplicated(keep=False).sum()
    if duplicate_ids:
        print("note: {} rows share an _id with another row (SERIAL_NO repeats "
              "across source files)".format(duplicate_ids))

    write_master(master, OUTPUT_FILE)
    print("written: {}".format(OUTPUT_FILE))


if __name__ == "__main__":
    main()
