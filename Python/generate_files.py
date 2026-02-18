import pandas as pd
import os
import sys
import random
from faker import Faker
from datetime import datetime, timedelta

# Get the directory of the current file 
# current_dir = os.path.dirname(os.path.abspath(__file__)) 

# # Change working directory to that folder 
# os.chdir(current_dir) 

# print("Now working in:", os.getcwd())

# Load the Excel file and the 'addresses' sheet
df = pd.read_excel('data/some_addresses.xlsx', sheet_name='addresses')

fake = Faker()

for idx, row in df.iterrows():
    # 1. Generate random job number
    job_num = str(random.randint(0, 999)).zfill(4)
    # 2. Concatenate street_no, str_name, suburb for file name
    y = f"{row['street_no']}_{row['str_name'].replace(' ', '_')}_{row['suburb'].replace(' ', '_')}"
    # 3. Suburb folder
    suburb_folder = row['suburb'].replace(' ', '_')
    os.makedirs(suburb_folder, exist_ok=True)
    # 4. File name
    filename = f"Job {job_num} - {y}.xlsx"
    filepath = os.path.join(suburb_folder, filename)

    # 5. Prepare address sheet (header + data)
    address_header = list(df.columns)
    address_data = [row[col] for col in address_header]

    # 6. Create Excel writer
    with pd.ExcelWriter(filepath, engine='openpyxl') as writer:
        # Sheet 1: Address data
        pd.DataFrame([address_data], columns=address_header).to_excel(writer, sheet_name='addresses', index=False)

        # 7. Random number of other sheets (1-5)
        n_other_sheets = random.randint(1, 5)
        for i in range(1, n_other_sheets + 1):
            # Generate random values for 'data' sheet columns
            inspection_number = i
            inspector = fake.first_name() + ' ' + fake.last_name()
            # Random date in 2025
            start_date = datetime(2025, 1, 1)
            random_days = random.randint(0, 364)
            date = (start_date + timedelta(days=random_days)).strftime('%Y-%m-%d')
            value_estimate = random.randint(500000, 1500000)
            land_area = random.randint(100, 5000)
            dwelling_area = random.randint(20, 500)

            # Columns from 'data' sheet
            data_cols = [
                'inspection_number', 'inspector', 'date',
                'value_estimate', 'land_area', 'dwelling_area'
            ]
            data_row = [
                inspection_number, inspector, date,
                value_estimate, land_area, dwelling_area
            ]
            pd.DataFrame([data_row], columns=data_cols).to_excel(writer, sheet_name=str(i), index=False)

print("Files created successfully.")