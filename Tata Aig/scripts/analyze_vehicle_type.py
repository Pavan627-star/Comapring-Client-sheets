import pandas as pd

def determine_vehicle_type(row):
    """
    Determines the vehicle type based on a set of rules.
    """
    seating_capacity = pd.to_numeric(row.get('seatingCapacity'), errors='coerce')
    gvw = pd.to_numeric(row.get('gvw'), errors='coerce')
    no_of_wheels = pd.to_numeric(row.get('noOfWheels'), errors='coerce')

    if no_of_wheels == 2:
        return 'TW'
    if seating_capacity > 9:
        return 'BUS'
    if gvw > 3500:
        return 'CV'
    
    return 'PC'

def analyze_vehicle_types(input_csv, output_csv):
    """
    Analyzes the vehicleType in the master file and compares it to a calculated value.
    """
    try:
        print(f"Reading {input_csv}...")
        df = pd.read_csv(input_csv)

        print("Calculating new vehicle types based on rules...")
        df['calculated_vehicleType'] = df.apply(determine_vehicle_type, axis=1)

        # Handle blank original vehicle types for comparison
        df['vehicleType'] = df['vehicleType'].fillna('NONE')
        mismatches = df[df['vehicleType'] != df['calculated_vehicleType']]

        if mismatches.empty:
            print("No differences found between original and calculated vehicle types.")
        else:
            print(f"Found {len(mismatches)} records where vehicleType differs.")
            report_cols = ['_id', 'make', 'model', 'variant', 'seatingCapacity', 'gvw', 'noOfWheels', 'vehicleType', 'calculated_vehicleType']
            # Ensure all report columns exist before trying to select them
            cols_to_save = [col for col in report_cols if col in mismatches.columns]
            mismatches[cols_to_save].to_csv(output_csv, index=False)
            print(f"Analysis report saved to: {output_csv}")

    except FileNotFoundError:
        print(f"Error: The input file was not found at {input_csv}")
    except Exception as e:
        print(f"An error occurred: {e}")

if __name__ == '__main__':
    BASE_PATH = 'C:/Users/Pavan/Desktop/Comparison model/Tata Aig/'
    INPUT_FILE = BASE_PATH + 'clean_tata_aig_master.csv'
    OUTPUT_FILE = BASE_PATH + 'vehicle_type_analysis.csv'
    analyze_vehicle_types(INPUT_FILE, OUTPUT_FILE)
