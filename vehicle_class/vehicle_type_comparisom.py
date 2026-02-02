
import pandas as pd

# Load the data
try:
    target_df = pd.read_csv(r"C:\Users\Pavan\Desktop\Comparison client sheets\vehicle_class\unique_make_model_year_state_count.csv")
    mapper_master_df = pd.read_csv(r"C:\Users\Pavan\Desktop\Comparison client sheets\vehicle_class\master_make_and_model.csv")
except FileNotFoundError as e:
    print(f"Error reading CSV files: {e}")
    exit()

print(f"Number of rows in target file: {len(target_df)}")

target_df.columns = target_df.columns.str.strip()
mapper_master_df.columns = mapper_master_df.columns.str.strip()

# Handle duplicates by finding the most common vehicleType for each make/model
mapper_master_df = mapper_master_df.groupby(['make', 'model'])['vehicleType'].agg(lambda x: x.mode().iloc[0]).reset_index()


target_df.rename(
    columns={"processed_make": "make", "processed_model": "model"}, inplace=True
)

merged_df = pd.merge(
    target_df,
    mapper_master_df[["make", "model", "vehicleType"]],
    on=["make", "model"],
    how="left",
)


merged_df.rename(
    columns={"make": "processed_make", "model": "processed_model"}, inplace=True
)



final_df = merged_df[
    [
        "processed_make",
        "processed_model",
        "state_name",
        "rc_regn_year",
        "vehicle_count",
        "vehicleType",
    ]
]

# Handle 'other' makes and models
other_mask = (final_df['processed_make'].str.lower().isin(['other', 'others'])) | \
             (final_df['processed_model'].str.lower().isin(['other', 'others']))
final_df.loc[other_mask, 'vehicleType'] = ''

# Save the final dataframe to a new CSV
final_df.to_csv(r"C:\Users\Pavan\Desktop\Comparison client sheets\vehicle_class\vehicle_type_comparison.csv", index=False)

# Generate the report
blank_vehicle_types = final_df['vehicleType'].isnull().sum()
filled_vehicle_types = final_df['vehicleType'].notnull().sum()
total_rows = len(final_df)

print("Successfully created vehicle_type_comparison.csv")
print("\n--- Report ---")
print(f"Total rows: {total_rows}")
print(f"Vehicle types found: {filled_vehicle_types}")
print(f"Vehicle types not found (blank): {blank_vehicle_types}")
print("\n--- Data Preview ---")
print(final_df.head())
