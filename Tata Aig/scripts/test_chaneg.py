'''
This script compares two master files for vehicle data, identifies changes, and generates an updated master file.

Input files:
- tata_aig_current_master.csv: The current master file.
- new_master.xlsx: The new master file.

Output files:
- final_tata_aig_master.csv: The updated master file.
- new_rows_in_newmaster.csv: Rows that are present in the new master but not in the current one.
- deleted_rows_from_old_csv.csv: Rows that are present in the current master but not in the new one.
- cc_mismatch.csv: Records with mismatched cubic capacity (cc).
- fuel_mismatch.csv: Records with mismatched fuel type.
- seatingCapacity_mismatch.csv: Records with mismatched seating capacity.
- gvw_mismatch.csv: Records with mismatched gross vehicle weight (gvw).
'''

import pandas as pd

def compare_masters():
    try:
        current_master = pd.read_csv("tata_aig_current_master.csv")
        new_master = pd.read_excel("new_master.xlsx")
    except FileNotFoundError as e:
        print(f"Error reading files: {e}")
        return

    print(f"Number of records in current_master: {len(current_master)}")
    print(f"Number of records in new_master: {len(new_master)}")

    # Step 2: Prepare the new_master dataframe with the correct columns
    new_rows_filtered = pd.DataFrame({
        '_id': new_master['NUM_MODEL_VARIANT_CODE'],
        'make': new_master['TXT_MANUFACTURERNAME'],
        'model': new_master['TXT_MODEL'],
        'variant': new_master['TXT_MODEL_VARIANT'],
        'cc': new_master['NUM_CUBIC_CAPACITY'],
        'fuel': new_master['TXT_FUEL_TYPE'],
        'seatingCapacity': new_master['NUM_SEATING_CAPACITY'],
        'gvw': new_master['NUM_GROSS_VEHICLE_WEIGHT'],
        'make_id':new_master['NUM_MANUFACTURE_CD'],
        'model_id':new_master['NUM_MODEL_CODE'],
        'classCode':new_master['NUM_VEHICLE_CLASS'],
        'productType':new_master['PRODUCT_NAME'],
        "noOfWheels":new_master['NUM_NO_OF_WHEELS']
    })

    # Step 3: Check for duplicates
    print(f"Duplicate _id's in new_master: {new_rows_filtered['_id'].duplicated().sum()}")
    print(f"Duplicate _id's in current_master: {current_master['_id'].duplicated().sum()}")

    # Step 4: Identify new and deleted rows
    new_only = new_rows_filtered[~new_rows_filtered["_id"].isin(current_master["_id"])]
    new_only.to_csv("new_rows_in_newmaster.csv", index=False)
    print(f"New rows found: {len(new_only)}")

    deleted_rows = current_master[~current_master['_id'].isin(new_rows_filtered['_id'])]
    deleted_rows.to_csv("deleted_rows_from_old_csv.csv", index=False)
    print(f"Deleted rows found: {len(deleted_rows)}")

    # Step 5: Identify mismatches
    merged = pd.merge(current_master, new_rows_filtered, on="_id", suffixes=("_old", "_new"), how="inner")

    cc_mismatch = merged[merged["cc_old"] != merged["cc_new"]]
    fuel_mismatch = merged[merged["fuel_old"] != merged["fuel_new"]]
    seating_mismatch = merged[merged["seatingCapacity_old"] != merged["seatingCapacity_new"]]
    gvw_mismatch = merged[merged["gvw_old"] != merged["gvw_new"]]

    cc_mismatch.to_csv("cc_mismatch.csv", index=False)
    fuel_mismatch.to_csv("fuel_mismatch.csv", index=False)
    seating_mismatch.to_csv("seatingCapacity_mismatch.csv", index=False)
    gvw_mismatch.to_csv("gvw_mismatch.csv", index=False)

    print(f"CC mismatches: {len(cc_mismatch)}")
    print(f"Fuel mismatches: {len(fuel_mismatch)}")
    print(f"Seating capacity mismatches: {len(seating_mismatch)}")
    print(f"GVW mismatches: {len(gvw_mismatch)}")

    # Step 6: Create the final master file
    # Start with the current master
    final_master = current_master.copy()

    # Update rows that have mismatches
    for index, row in merged.iterrows():
        final_master.loc[final_master['_id'] == row['_id'], 'cc'] = row['cc_new']
        final_master.loc[final_master['_id'] == row['_id'], 'fuel'] = row['fuel_new']
        final_master.loc[final_master['_id'] == row['_id'], 'seatingCapacity'] = row['seatingCapacity_new']
        final_master.loc[final_master['_id'] == row['_id'], 'gvw'] = row['gvw_new']

    # Remove deleted rows
    final_master = final_master[~final_master['_id'].isin(deleted_rows['_id'])]

    # Add new rows
    final_master = pd.concat([final_master, new_only], ignore_index=True)
    
    # Carry over vehicleType from old master for new rows where id is present in old master
    final_master = final_master.merge(
    current_master[["_id", "vehicleType"]],
    on="_id",
    how="left",
    suffixes=("", "_old")
)
    final_master['vehicleType'] = final_master['vehicleType'].fillna(final_master['vehicleType_old'])
    final_master.drop(columns=['vehicleType_old'], inplace=True)


    # Save the final master file
    final_master.to_csv("final_tata_aig_master.csv", index=False)
    print(f"Final master file created with {len(final_master)} records.")

if __name__ == "__main__":
    compare_masters()



import pandas as pd

def main():
    # =============================
    # Step 1: Load Data
    # =============================
    current_master = pd.read_csv("current_master.csv")
    new_master = pd.read_csv("new_master.csv")

    print("Current Master Records:", len(current_master))
    print("New Master Records:", len(new_master))

    # =============================
    # Step 2: Drop Duplicates
    # =============================
    current_master = current_master.drop_duplicates(subset=["_id"], keep="first")
    new_master = new_master.drop_duplicates(subset=["NUM_MODEL_VARIANT_CODE"], keep="first")

    # =============================
    # Step 3: Prepare new_rows_filtered
    # =============================
    new_rows_filtered = pd.DataFrame({
            '_id': new_master['NUM_MODEL_VARIANT_CODE'],
            'make': new_master['TXT_MANUFACTURERNAME'],
            'model': new_master['TXT_MODEL'],
            'variant': new_master['TXT_MODEL_VARIANT'],
            'cc': new_master['NUM_CUBIC_CAPACITY'],
            'fuel': new_master['TXT_FUEL_TYPE'],
            'seatingCapacity': new_master['NUM_SEATING_CAPACITY'],
            'gvw': new_master['NUM_GROSS_VEHICLE_WEIGHT'],
            'make_id':new_master['NUM_MANUFACTURE_CD'],
            'model_id':new_master['NUM_MODEL_CODE'],
            # 'vehicleType':None,
            'classCode':new_master['NUM_VEHICLE_CLASS'],
            'productType':new_master['PRODUCT_NAME'],
            "noOfWheels":new_master['NUM_NO_OF_WHEELS']
    })

    # =============================
    # Step 4: Identify new and deleted rows
    # =============================
    new_only = new_rows_filtered[~new_rows_filtered["_id"].isin(current_master["_id"])]
    deleted_rows = current_master[~current_master["_id"].isin(new_rows_filtered["_id"])]

    print("New Records:", len(new_only))
    print("Deleted Records:", len(deleted_rows))

    # =============================
    # Step 5: Remove deleted rows from current master
    # =============================
    final_master = current_master[~current_master["_id"].isin(deleted_rows["_id"])].copy()

    # =============================
    # Step 6: Update existing records with new master values
    # =============================
    merged_update = final_master.merge(new_rows_filtered, on="_id", how="left", suffixes=("_old","_new"))

    # Update cc, fuel, seatingCapacity
    for col in ["cc", "fuel", "seatingCapacity"]:
        merged_update[col] = merged_update.apply(
            lambda row: row[f"{col}_new"] if pd.notna(row[f"{col}_new"]) and row[f"{col}_old"] != row[f"{col}_new"] else row[f"{col}_old"],
            axis=1
        )

    # GVW update logic: update if old >3 and new differs
    merged_update["gvw"] = merged_update.apply(
        lambda row: row["gvw_new"] if pd.notna(row["gvw_new"]) and float(row["gvw_old"] or 0) > 3 and row["gvw_old"] != row["gvw_new"] else row["gvw_old"],
        axis=1
    )

    # Update other columns (make, model, variant, make_id, model_id)
    for col in ["make", "model", "variant", "make_id", "model_id"]:
        merged_update[col] = merged_update.apply(
            lambda row: row[f"{col}_new"] if pd.notna(row[f"{col}_new"]) else row[f"{col}_old"],
            axis=1
        )

    # Handle classCode separately
    merged_update["classCode"] = merged_update.get("classCode_new", pd.NA)

    # Keep only required columns
    final_master = merged_update[["_id", "make", "model", "variant", "cc", "fuel",
                                  "seatingCapacity", "gvw", "make_id", "model_id", "classCode"]]

    # =============================
    # Step 7: Add new_only rows
    # =============================
    final_master = pd.concat([final_master, new_only], ignore_index=True)

    # =============================
    # Step 8: Bring back vehicleType from current_master
    # =============================
    final_master = final_master.merge(
        current_master[["_id", "vehicleType"]],
        on="_id",
        how="left"
    )

    # =============================
    # Step 9: Final counts
    # =============================
    expected_len = len(current_master) - len(deleted_rows) + len(new_only)
    print("Final Master Records:", len(final_master))
    print("Expected Final Records:", expected_len)

    # =============================
    # Step 10: Save outputs
    # =============================
    final_master.to_csv("final_master.csv", index=False)
    new_only.to_csv("new_records.csv", index=False)
    deleted_rows.to_csv("deleted_records.csv", index=False)

    print("Files saved: final_master.csv, new_records.csv, deleted_records.csv")

if __name__ == "__main__":
    main()
