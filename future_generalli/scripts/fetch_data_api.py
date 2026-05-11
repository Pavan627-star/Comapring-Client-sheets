import requests
import csv

url = "https://nysa-services.icicilombard.com/nysavahaanmaster/api/Data/GetVehicleMakeMaster"
headers = {
    "Zoop_Id": "iwqIU6Z/t8o=",
    "Zoop_Token": "VYxkVlge5rq0WHkO7bucmQ=="
}

response = requests.get(url, headers=headers)

if response.status_code != 200:
    print("Error:", response.status_code, response.text)
    exit()

data = response.json()

# Save raw JSON to inspect
with open("output.json", "w", encoding="utf-8") as f:
    f.write(response.text)

# Try to extract actual list of rows
if isinstance(data, dict):
    if "data" in data:
        data = data["data"]
    elif "VehicleMakes" in data:
        data = data["VehicleMakes"]

# Now save to CSV
if isinstance(data, list) and len(data) > 0:
    keys = data[0].keys()
    with open("new_master.csv", "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=keys)
        writer.writeheader()
        writer.writerows(data)
    print("CSV saved as new_master.csv")
else:
    print("Still not a list, check new_master.json for structure.")
