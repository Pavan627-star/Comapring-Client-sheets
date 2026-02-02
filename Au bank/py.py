import pandas as pd
from rapidfuzz import process, fuzz
from tqdm import tqdm

# Initialize tqdm for pandas
tqdm.pandas()

print("Starting the fuzzy matching process. This may take a few minutes...")

au_data = pd.read_csv("65eedb688fea670028b2ecba - AU Bank.csv", encoding='latin1')
ref_data = pd.read_csv("FINAL_FG_NEW MASTER.csv", encoding='latin1')

au_data.columns = au_data.columns.str.strip().str.lower()
ref_data.columns = ref_data.columns.str.strip().str.lower()

for df in [au_data, ref_data]:
    for col in ['make', 'model', 'variant']:
        df[col] = df[col].astype(str).str.strip().str.lower()

au_data['key'] = au_data['make'] + '-' + au_data['model'] + '-' + au_data['variant']
ref_data['key'] = ref_data['make'] + '-' + ref_data['model'] + '-' + ref_data['variant']

ref_data = ref_data.drop_duplicates(subset=['key'], keep='first')

ref_dict = ref_data.set_index('key')[['gvw', 'vehicletype']].to_dict('index')
ref_keys = list(ref_dict.keys())

def get_fuzzy_match(key):
    match, score, _ = process.extractOne(key, ref_keys, scorer=fuzz.WRatio)
    
    if score >= 80:
        return ref_dict[match]
    return None

print("Applying fuzzy matching with progress bar:")
matches = au_data['key'].progress_apply(get_fuzzy_match)

# Filter out None values before creating the DataFrame
valid_matches = matches.dropna()

if not valid_matches.empty:
    matches_df = pd.DataFrame(valid_matches.tolist(), index=valid_matches.index)

    if 'gvw' in matches_df.columns:
        au_data['gvw'] = au_data['gvw'].fillna(matches_df['gvw'])
    if 'vehicletype' in matches_df.columns:
        au_data['vehicletype'] = au_data['vehicletype'].fillna(matches_df['vehicletype'])

updated_au = au_data.drop(columns=['key'])

updated_au.to_csv("AU_Bank_fuzzy_updated.csv", index=False, encoding='utf-8')


len_updated = len(updated_au)

print("\n--- Fuzzy Matching and Update Complete ---")
print(f"The final updated file 'AU_Bank_fuzzy_updated.csv' has been created.")
print(f"Total number of rows in the updated file: {len_updated}")