import pandas as pd
import os
from tqdm import tqdm
tqdm.pandas()

print("Starting the update process with additional data sources and progress bar...")

base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


au_updated_data = pd.read_csv(os.path.join(base_dir, "AU_Bank_fuzzy_updated.csv"), encoding='latin1')
au_gvw_data = pd.read_csv(os.path.join(base_dir, "AU_Bank_with_gvw_vehicleType.csv"), encoding='latin1')
liberty_data = pd.read_csv(os.path.join(base_dir, "final_liberty_general_clean_data.csv"), encoding='latin1')
icici_data = pd.read_csv(os.path.join(base_dir, "final_icici_clean_data.csv"), encoding='latin1')
tata_aig_data = pd.read_csv(os.path.join(base_dir, "clean_tata_aig_master.csv"), encoding='latin1')


for df in [au_updated_data, au_gvw_data, liberty_data, icici_data, tata_aig_data]:
    df.columns = df.columns.str.strip().str.lower()


for df in [au_updated_data, au_gvw_data, liberty_data, icici_data, tata_aig_data]:
    for col in ['make', 'model', 'variant']:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip().str.lower()


for df in [au_updated_data, au_gvw_data, liberty_data, icici_data, tata_aig_data]:
    if all(col in df.columns for col in ['make', 'model', 'variant']):
        df['key'] = df['make'] + '-' + df['model'] + '-' + df['variant']


au_gvw_dict = au_gvw_data.drop_duplicates(subset=['key']).set_index('key')[['gvw', 'vehicletype']].to_dict('index')
liberty_dict = liberty_data.drop_duplicates(subset=['key']).set_index('key')[['gvw', 'vehicletype']].to_dict('index')
icici_dict = icici_data.drop_duplicates(subset=['key']).set_index('key')[['gvw', 'vehicletype']].to_dict('index')
tata_aig_dict = tata_aig_data.drop_duplicates(subset=['key']).set_index('key')[['gvw', 'vehicletype']].to_dict('index')

fill_counters = {
    'gvw': {'au_gvw': 0, 'liberty': 0, 'icici': 0, 'tata_aig': 0},
    'vehicletype': {'au_gvw': 0, 'liberty': 0, 'icici': 0, 'tata_aig': 0}
}

def fill_missing_values(row):
    key = row['key']
    
    if pd.isna(row['gvw']):
        if key in au_gvw_dict and pd.notna(au_gvw_dict[key].get('gvw')):
            row['gvw'] = au_gvw_dict[key]['gvw']
            fill_counters['gvw']['au_gvw'] += 1
        elif key in liberty_dict and pd.notna(liberty_dict[key].get('gvw')):
            row['gvw'] = liberty_dict[key]['gvw']
            fill_counters['gvw']['liberty'] += 1
        elif key in icici_dict and pd.notna(icici_dict[key].get('gvw')):
            row['gvw'] = icici_dict[key]['gvw']
            fill_counters['gvw']['icici'] += 1
        elif key in tata_aig_dict and pd.notna(tata_aig_dict[key].get('gvw')):
            row['gvw'] = tata_aig_dict[key]['gvw']
            fill_counters['gvw']['tata_aig'] += 1

    if pd.isna(row['vehicletype']):
        if key in au_gvw_dict and pd.notna(au_gvw_dict[key].get('vehicletype')):
            row['vehicletype'] = au_gvw_dict[key]['vehicletype']
            fill_counters['vehicletype']['au_gvw'] += 1
        elif key in liberty_dict and pd.notna(liberty_dict[key].get('vehicletype')):
            row['vehicletype'] = liberty_dict[key]['vehicletype']
            fill_counters['vehicletype']['liberty'] += 1
        elif key in icici_dict and pd.notna(icici_dict[key].get('vehicletype')):
            row['vehicletype'] = icici_dict[key]['vehicletype']
            fill_counters['vehicletype']['icici'] += 1
        elif key in tata_aig_dict and pd.notna(tata_aig_dict[key].get('vehicletype')):
            row['vehicletype'] = tata_aig_dict[key]['vehicletype']
            fill_counters['vehicletype']['tata_aig'] += 1
            
    return row

print("Applying updates with progress bar...")
au_updated_data = au_updated_data.progress_apply(fill_missing_values, axis=1)


au_updated_data.drop(columns=['key'], inplace=True)


au_updated_data.to_csv(os.path.join(base_dir, "AU_Bank_final_updated.csv"), index=False, encoding='utf-8')

print("\n--- Update Complete ---")
print(f"The final updated file 'AU_Bank_final_updated.csv' has been created.")
print(f"Total number of rows in the updated file: {len(au_updated_data)}")

print("\n--- Verification Summary ---")
print("Number of 'gvw' values filled from each source:")
for source, count in fill_counters['gvw'].items():
    print(f"  - {source}: {count}")

print("\nNumber of 'vehicletype' values filled from each source:")
for source, count in fill_counters['vehicletype'].items():
    print(f"  - {source}: {count}")
