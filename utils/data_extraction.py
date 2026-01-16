import os
import pandas as pd


def excel_file_creation(input_file_path, output_file_path, date_input):

    os.makedirs(os.path.dirname(output_file_path), exist_ok=True)

    csv_reader = pd.read_csv(input_file_path, encoding='utf-8', sep=';', engine='python', on_bad_lines='skip')

    if os.path.exists(output_file_path):
        print('This file already exists...')
        # Open the existing file and add a sheet
        with pd.ExcelWriter(output_file_path, engine='openpyxl', mode='a') as writer:
            csv_reader.to_excel(writer, index=False, sheet_name=date_input)
        print('Created new sheet...')
    else:
        # Create a new file
        csv_reader.to_excel(output_file_path, index=False, sheet_name=date_input, engine='openpyxl')

    return True




