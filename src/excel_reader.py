import pandas as pd
from pathlib import Path

REQUIRED_COLUMNS = [
    "Part_Number",
    "Net_Quantity",
    "Origin",
    "MRP",
    "EAN_No",
    "Qty",
    "Manufactured_By",
]

OPTIONAL_COLUMNS = [
    "Color",
]


def read_excel(path, sheet_name):
    """
    Reads the Excel file and returns validated rows as dictionaries.
    Invalid rows are skipped safely.
    """

    file_path = Path(path)

    if not file_path.exists():
        raise FileNotFoundError(f"Excel file not found: {file_path}")

    df = pd.read_excel(file_path, sheet_name=sheet_name)
    df.columns = df.columns.str.strip()

    missing = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")

    records = []

    for idx, row in df.iterrows():
        record = {}

        try:
            # Required fields
            for col in REQUIRED_COLUMNS:
                value = str(row[col]).strip()
                if value == "" or value.lower() == "nan":
                    raise ValueError(f"Empty value in column '{col}'")
                record[col] = value

            # Optional fields
            for col in OPTIONAL_COLUMNS:
                if col in df.columns:
                    val = str(row[col]).strip()
                    record[col] = "" if val.lower() == "nan" else val
                else:
                    record[col] = ""

            # Clean MRP
            mrp_raw = record["MRP"]
            mrp_clean = (
                mrp_raw
                .replace("Rs.", "")
                .replace("₹", "")
                .replace("/-", "")
                .strip()
            )
            record["MRP"] = int(float(mrp_clean))

            # Clean Qty
            record["Qty"] = int(float(record["Qty"]))

            # Validate Qty
            if record["Qty"] != 8:
                print(f"[WARNING] Row {idx + 2}: Qty is {record['Qty']} (expected 8)")

            # Clean EAN
            record["EAN_No"] = record["EAN_No"].replace(" ", "")

            records.append(record)

        except Exception as e:
            print(f"[SKIPPED ROW {idx + 2}] {e}")

    return records
