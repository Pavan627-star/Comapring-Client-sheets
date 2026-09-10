from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd
import requests
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

TOKEN_URL = "https://apim.generalicentralinsurance.com/oauth2/token"
TOKEN_BASIC_AUTH = "Basic YjNzS1d3RzRfZktGZlB1T1FNeVN0QjlWZWp3YTpHZWhBNFFOMG82c0NLdW9sdzRDSGdTOEhHVVFh"
TOKEN_CREDS = {"grant_type": "password", "username": "GCNLCommon", "password": "R0NOTA@2o"}

VEHICLE_DATA_URL = (
    "https://apigw.generalicentralinsurance.com:443"
    "/GCNLCommon/1.0/Common/GetZoopVehicleData"
)

DATA_DIR = Path(__file__).parent.parent / "data"


def get_token() -> str:
    headers = {
        "Authorization": TOKEN_BASIC_AUTH,
        "Content-Type": "application/x-www-form-urlencoded",
        "User-Agent": "PostmanRuntime/7.44.0",
        "Accept": "*/*",
    }
    resp = requests.post(TOKEN_URL, data=TOKEN_CREDS, headers=headers, verify=False, timeout=30)
    if not resp.ok:
        print(f"Token request failed {resp.status_code}: {resp.text[:300]}")
        resp.raise_for_status()
    return resp.json()["access_token"]


def fetch_vehicle_data(start_date: str = None, end_date: str = None) -> list:
    token = get_token()
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
        "User-Agent": "PostmanRuntime/7.44.0",
        "Accept": "*/*",
    }
    payload = {"SystemName": "Zoop"}
    if start_date and end_date:
        payload["StartDate"] = start_date
        payload["EndDate"] = end_date

    resp = requests.post(VEHICLE_DATA_URL, json=payload, headers=headers, verify=False, timeout=120)
    if not resp.ok:
        print(f"Data request failed {resp.status_code}: {resp.text[:300]}")
        resp.raise_for_status()

    data = resp.json()
    if data.get("StatusCode", "1") != "0":
        raise ValueError(f"API error: {data.get('ErrorMessage', 'Unknown error')}")

    return data.get("Data", [])


def save_data(records: list, start_date: str = None, end_date: str = None) -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    df = pd.DataFrame(records)

    csv_path = DATA_DIR / "new_master_fg_prod.csv"
    df.to_csv(csv_path, index=False)

    window = f"{start_date} to {end_date}" if start_date and end_date else "full pull"
    print(f"Total records fetched ({window}): {len(df)}")
    print(f"Saved to: {csv_path}")


def main():
    # The prod contract only requires SystemName. Set USE_DATE_RANGE = True to
    # send the same StartDate/EndDate window the dev script uses.
    USE_DATE_RANGE = False

    start = end = None
    if USE_DATE_RANGE:
        today = datetime.today()
        start = (today - timedelta(days=1)).strftime("%Y-%m-%d")
        end   = today.strftime("%Y-%m-%d")
        print(f"Fetching FG prod vehicle data from {start} to {end} ...")
    else:
        print("Fetching FG prod vehicle data (no date filter) ...")

    records = fetch_vehicle_data(start, end)

    if not records:
        print("No data returned from API.")
        return

    save_data(records, start, end)


if __name__ == "__main__":
    main()
