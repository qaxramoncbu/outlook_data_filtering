import pandas as pd
from utils.data_extraction import excel_file_creation
from utils.data_filtering import department_filtering, names_filtering
from utils.database import database_creation, add_data

date_input='2025-12-05'

input_file_path = f'input_file/users_cbu.uz_{date_input}.csv'
output_file_path = f'output_file/users_data.xlsx'

print('📁 Creating excel file...')
if excel_file_creation(input_file_path, output_file_path, date_input):
    print('✅ Excel file created.')
    print('🗂️ Filtering departments...')
    # Filtering departments
    filtered_departments = department_filtering(output_file_path, output_file_path, date_input)
    if filtered_departments:
        print('✅ Departments filtered.')
        print('💬 Filtering names...')
        filtered_names = names_filtering(output_file_path, output_file_path, date_input)
        if filtered_names:
            print('✅ Names filtered.')
            print('👨🏻‍💻 Database creation...')
            new_date_input = date_input.replace('-', '_')
            db_creation = database_creation(new_date_input)
            if db_creation:
                print('✅ Database created.')
                excel_file = pd.read_excel(output_file_path, sheet_name=date_input, engine='openpyxl')
                data = list(excel_file.itertuples(index=False, name=None))
                print('➕ Adding data to database...')
                rows_added = add_data(new_date_input, data)
                if rows_added:
                    print('✅ Data added to database.')
                    print(f'Final output file is saved in {output_file_path} in the sheet {date_input}.')
                    print(f'Final db is users_data_{new_date_input}.db')






