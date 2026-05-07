import os
import pandas as pd
import pyodbc
from openpyxl import Workbook
from openpyxl.styles import PatternFill

# Connection data:
sqlserver = 'lcv75\sql2019'
databaseTo = 'Excel_To_SPI_Importer'

# Initialize counters
OIB_inserted = 0

# Load Excel file and specify the sheet name:
#file_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\Import-Partneri-Clean.xlsx'
file_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\Import-Partneri-Dirty-OIB.xlsx'
sheet_name = 'Partneri'

df = pd.read_excel(file_path, sheet_name=sheet_name, dtype={'OIB_Partnera': str})

# Extract distinct values from column OIB_Partnera, exclude null values, and rename the column to OIB:
df_OIB = df[['OIB_Partnera']].drop_duplicates().dropna().rename(columns={'OIB_Partnera': 'OIB'})

# Validate OIB for length:
invalid_OIB_length = df_OIB[df_OIB['OIB'].str.len() != 11]

# Create a new Excel file with highlighted invalid values:
wb = Workbook()
ws = wb.active
ws.title = "Invalid - OIB"

# Define a red fill for highlighting
red_fill = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")

# Create Excel header:
ws.append(["OIB", "Remark"])

# Write invalid OIB's by length and highlight them:
row_number = 2  # Start writing data from the second row
for index, row in invalid_OIB_length.iterrows():
    ws.cell(row=row_number, column=1, value=row['OIB'])
    cell = ws.cell(row=row_number, column=2, value="Neispravna dužina OIB-a")
    cell.fill = red_fill
    row_number += 1  # Increment the row number

# Connection string:
conn_str = f"Driver={{ODBC Driver 17 for SQL Server}};" \
           f"Server={sqlserver};" \
           f"Database={databaseTo};" \
           f"Trusted_Connection=Yes;"

# Establish a connection to the database
conn = pyodbc.connect(conn_str)
cursor = conn.cursor()

# Validate OIB's using the CheckOIB function in the database:
valid_OIB = []
invalid_OIB_db = []

for index, row in df_OIB.iterrows():
    if row['OIB'] not in invalid_OIB_length['OIB'].values:
        cursor.execute("SELECT dbo.CheckOIB(?)", row['OIB'])
        is_valid = cursor.fetchone()[0]
        if is_valid:
            valid_OIB.append(row['OIB'])
        else:
            invalid_OIB_db.append(row['OIB'])

# Write invalid OIB's or valid ones into database:
if len(invalid_OIB_db) > 0:
    # Write invalid OIBs validated by the database
    for oib in invalid_OIB_db:
        ws.cell(row=row_number, column=1, value=oib)
        cell = ws.cell(row=row_number, column=2, value="OIB nije validan")
        cell.fill = red_fill
        row_number += 1  # Increment the row number

    # Save invalid ones into workbook:
    output_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\Invalid_OIB.xlsx'
    wb.save(output_path)

    # Open the new Excel file
    os.startfile(output_path)
    print("Postoje problemi koje potrebno riješiti")

# All OIB values are valid, connect to the database and insert them:  
else:
    try:
        # Insert into LCZAJ_OsobniIdentifikacijskiBrojevi table:
        for oib in valid_OIB:
            cursor.execute(
                "INSERT INTO LCZAJ_OsobniIdentifikacijskiBrojevi (OIB) VALUES (?)",
                oib
            )

            OIB_inserted += 1

        # Commit the transaction:
        conn.commit()
        print("Data successfully inserted into: LCZAJ_OsobniIdentifikacijskiBrojevi")

    except Exception as e:
        print(f"Error inserting data into 'LCZAJ_OsobniIdentifikacijskiBrojevi': {str(e)}")
        conn.rollback()

    finally:
        cursor.close()
        conn.close()

# Append count to the text file:
count_file_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\insert_counts.txt'
with open(count_file_path, 'a') as f:
    f.write(f"LCZAJ_OsobniIdentifikacijskiBrojevi: {OIB_inserted}\n")         