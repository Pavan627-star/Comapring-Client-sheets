from pydoc import resolve
import sys
import os
import json

config = {}
with open("agency_config/prod.configmap.json", "r") as f:
    config = json.load(f)
for key, val in config.items():
    os.environ[key] = str(val)
import dotenv
from uuid import uuid4


dotenv.load_dotenv()
import openpyxl
sys.path.append(".")
import copy
import requests
import pandas as pd
from tqdm import tqdm
import json


# from main import main
import os
import logging
from uuid import uuid4
from core.connections.es_client import esClient
from core.mapper import Mapper
from core.models.model import AgencyMappingData
from core.one_to_many import OneToMany

logging.getLogger().setLevel(logging.ERROR)
from concurrent.futures import ThreadPoolExecutor, as_completed

# Load environment variables
# os.environ['ENV']= 'prod'


# Set up logging
logger = logging.getLogger()
logger.setLevel(logging.INFO)
handler = logging.StreamHandler(sys.stdout)
formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')
handler.setFormatter(formatter)
logger.addHandler(handler)

# Constants
FILE_NAME = 'tests/sheets/11188b09-a817-483c-8819-a45239e61710_1.xlsx'
RESULT_FILE_NAME = 'tests/sheets/kotak-result.xlsx'
MAX_BATCH_SIZE = 5000
MAX_WORKERS = 64  # Number of threads to use for parallel processing

# Helper functions
def read_file(file_name):
    """Read the Excel file and preprocess the DataFrame."""
    try:
        df = pd.read_excel(file_name,engine='openpyxl')
        df.fillna('', inplace=True)
        # df = df.loc[0:1]

        return df
    except Exception as e:
        logger.error(f"Error reading file {file_name}: {e}")
        raise

def parse_data(row):
    """Parse the input data row and prepare it for processing."""
    try:
        data = {
            'agency_id': '617bb15c3a9887001d8e5097',
            'mapping_data': {
                'make': str(row.get('make', '')).strip(),
                'model': str(row.get('make', '')).strip(),                
                'cubic_capacity': str(row.get('cc', '0')),
                'fuel_type': str(row.get('fuel', '')),
                'seating_capacity': str(row.get('seatingCapacity', '0')),
                'rc_vh_class_desc' : str(row.get('rc_vh_class_desc','')),
                'gross_vehicle_weight' : str(row.get('gvw','0')),
                # 'rc_manu_month_yr' :str(row.get('rc_manu_month_yr','')),
                # 'rc_body_type_desc' :str(row.get('rc_body_type_desc',''))

                
            }
        }
        print(data,"=====oooooooiiiiiiiiiiiii")
        return data
    except Exception as e:
        logger.error(f"Error parsing data: {e}")
        raise


def match_code(processed_df):
    """Match and append correct codes to the processed DataFrame."""
    final_df = []

    # Read and preprocess the original data
    orig_df = pd.read_csv('dataset/617bb15c3a9887001d8e5097.csv',encoding='latin-1')
    orig_df.fillna('', inplace=True)
    orig_df = orig_df.applymap(lambda s: s.strip().lower() if isinstance(s, str) else s)
    orig_df['_id'] = orig_df['_id'].astype(str)


    # Preprocess the processed DataFrame
    processed_df = processed_df.applymap(lambda s: s.strip().lower() if isinstance(s, str) else s)
    processed_df['correct_id'] = processed_df['correct_id'].astype(float).astype(int).astype(str)


    for idx, row in processed_df.iterrows():
        correct_id = row.get('correct_id')

        try:
            if correct_id:  # Ensure the correct_id exists
                row['make_correct'] = orig_df.loc[orig_df['_id'] == correct_id, 'make'].values[0]
                row['model_correct'] = orig_df.loc[orig_df['_id'] == correct_id, 'model'].values[0]
                row['variant_correct'] = orig_df.loc[orig_df['_id'] == correct_id, 'variant'].values[0]
                row['cc_correct'] = orig_df.loc[orig_df['_id'] == correct_id, 'cc'].values[0]
                row['fuel_correct'] = orig_df.loc[orig_df['_id'] == correct_id, 'fuel'].values[0]
                # row['gvw_correct'] = orig_df.loc[orig_df['_id'] == correct_id, 'gvw'].values[0]
                row['seatingCapacity_correct'] = orig_df.loc[orig_df['_id'] == correct_id, 'seatingCapacity'].values[0]
                # row['start_year_correct'] = orig_df.loc[orig_df['_id'] == correct_id, 'startYear'].values[0]
                # row['end_year_correct'] = orig_df.loc[orig_df['_id'] == correct_id, 'endYear'].values[0]

                # row['make_id_correct'] = orig_df.loc[orig_df['_id'] == correct_id, 'make_id'].values[0]
                # row['model_id_correct'] = orig_df.loc[orig_df['_id'] == correct_id, 'model_id'].values[0]
        except Exception as e:
            logger.error(f"Error enriching row with correct_id {correct_id}: {e}")
            pass
        final_df.append(row)

    # Return enriched DataFrame
    return pd.DataFrame(final_df)


def process_row(row):
    """Process a single row of data."""
    try:
        data = parse_data(row)
        print(data,"..................................")
        # result = main({'body': json.dumps(data)}, '', True)
        inputData = AgencyMappingData(**data)
        print(inputData,"-====")

        mapper = Mapper(esClient, inputData=inputData)
        result = mapper.mapper()
        
        if result and isinstance(result, dict):
            print(result,"-----")

            row['rc_make_freeze'] = result.get('rc_make_freeze', '')
            row['rc_model_freeze'] = result.get('rc_model_freeze', '')
            
            similarities = result.get('similarities', [])
            row['correct_id'] = similarities[0]['code'] if similarities else None

            model_match = result.get('model_match')
            row['model_match'] = model_match[0] if model_match else None

        else:
            logger.warning(f"Unexpected result format: {result}")
    except Exception as e:
        logger.error(f"Error while processing row: {row}", exc_info=True)

    return row

def process_rows_in_parallel(df):
    """Process all rows in the DataFrame in parallel."""
    results = []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        future_to_row = {executor.submit(process_row, row.to_dict()): idx for idx, row in df.iterrows()}
        for future in tqdm(as_completed(future_to_row), total=len(df)):
            try:
                results.append(future.result())
            except Exception as e:
                logger.error(f"Error processing row: {e}", exc_info=True)
    return pd.DataFrame(results)

if __name__ == '__main__':
    try:
        # Set the environment variable once, if applicable
        os.environ['V5_AGENCY_LIST'] = 'ALL'

        # Read and process the file
        df = read_file(FILE_NAME)
        batch_count = (len(df) // MAX_BATCH_SIZE) + 1
        final_data = []

        for i in range(batch_count):
            batch_df = df.iloc[i * MAX_BATCH_SIZE:(i + 1) * MAX_BATCH_SIZE]
            logger.info(f"Processing batch {i + 1} of {batch_count}")
            processed_batch = process_rows_in_parallel(batch_df)
            final_data.append(processed_batch)

        combined_df = pd.concat(final_data, ignore_index=True)
        enriched_df = match_code(combined_df)

        # Save results
        enriched_df.to_excel(RESULT_FILE_NAME, engine='openpyxl', index=False)
        logger.info(f"Final enriched results saved to {RESULT_FILE_NAME}")

    except Exception as e:
        logger.error(f"Error in main execution: {e}", exc_info=True)