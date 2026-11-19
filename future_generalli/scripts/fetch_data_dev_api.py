from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd
import requests
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

TOKEN_URL = "https://uat-internal-apim.futuregenerali.in:9443/oauth2/token"
TOKEN_BASIC_AUTH = "Basic SjNVVTZMRmRSUUVEaGVkNGpJWXdaU1JIZ2RBYTpqV0Rhczlsd1AwUDZITFl0SGpwZnY3bTZVWVlh"
TOKEN_CREDS = {"grant_type": "password", "username": "Zoop", "password": "Wm9vcFVz@26"}

VEHICLE_DATA_URL = (
    "https://uat-internal-apigw.generalicentralinsurance.com:8243"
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


def fetch_vehicle_data(start_date: str, end_date: str) -> list:
    token = get_token()
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
        "User-Agent": "PostmanRuntime/7.44.0",
        "Accept": "*/*",
    }
    payload = {"SystemName": "Zoop", "StartDate": start_date, "EndDate": end_date}
    resp = requests.post(VEHICLE_DATA_URL, json=payload, headers=headers, verify=False, timeout=60)
    if not resp.ok:
        print(f"Data request failed {resp.status_code}: {resp.text[:300]}")
        resp.raise_for_status()

    data = resp.json()
    if data.get("StatusCode", "1") != "0":
        raise ValueError(f"API error: {data.get('ErrorMessage', 'Unknown error')}")

    return data.get("Data", [])


def save_data(records: list, start_date: str, end_date: str) -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    df = pd.DataFrame(records)

    csv_path = DATA_DIR / "new_master_fg.csv"
    df.to_csv(csv_path, index=False)

    print(f"Total records fetched ({start_date} to {end_date}): {len(df)}")
    print(f"Saved to: {csv_path}")


def main():
    today = datetime.today()
    start = (today - timedelta(days=1)).strftime("%Y-%m-%d")
    end   = today.strftime("%Y-%m-%d")

    print(f"Fetching FG vehicle data from {start} to {end} ...")
    records = fetch_vehicle_data(start, end)

    if not records:
        print("No data returned from API.")
        return

    save_data(records, start, end)


if __name__ == "__main__":
    main()
