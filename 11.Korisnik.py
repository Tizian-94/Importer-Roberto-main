import os
import pandas as pd
import pyodbc
from openpyxl import Workbook
from openpyxl.styles import PatternFill

# Connection data:
sqlserver = 'lcv75\\sql2019'
databaseTo = 'Excel_To_SPI_Importer'

# Initialize counters:
korisnici_inserted = 0

# Load Excel file and specify the sheet name:
#file_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\Import-Partneri-Clean.xlsx'
file_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\Import-Partneri-Dirty-Korisnik.xlsx'
sheet_name = 'Partneri'

# Read the Excel file into a DataFrame:
df = pd.read_excel(file_path, sheet_name=sheet_name)

# Extract distinct values from column Naziv_Korisnika and rename:
df_korisnici = df[['Naziv_Korisnika']].drop_duplicates().rename(columns={'Naziv_Korisnika': 'NazivKorisnika'})

# Validate length of NazivKorisnika (max 40 characters):
invalid_korisnici = df_korisnici[df_korisnici['NazivKorisnika'].str.len() > 40]

# Write invalid Korisnici (length) or valid ones into database:
if not invalid_korisnici.empty:
    # Create a new Excel file with highlighted invalid values:
    wb = Workbook()
    ws = wb.active
    ws.title = "Invalid - Korisnici"

    # Define a red fill for highlighting:
    red_fill = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")

    # Create Excel header:
    ws.append(["NazivKorisnika", "Remark"])

    # Write data and highlight only invalid cells:
    row_number = 2  # Start writing data from the second row
    for index, row in df_korisnici.iterrows():
        if pd.notna(row['NazivKorisnika']):  # Skip empty cells
            cell = ws.cell(row=row_number, column=1, value=row['NazivKorisnika'])
            if row['NazivKorisnika'] in invalid_korisnici['NazivKorisnika'].values:
                cell.fill = red_fill
                ws.cell(row=row_number, column=2, value="Dužina naziva korisnika mora biti max. 40 karaktera.")

            row_number += 1  # Increment the row number only if a valid cell is written

    # Save invalid ones into workbook:
    output_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\Invalid_Korisnici.xlsx'
    wb.save(output_path)

    # Open the Excel file automatically:
    os.startfile(output_path)
    print("Postoje problemi koje potrebno riješiti")

# All NazivKorisnika values are valid, connect to the database and insert them:
else:
    try:
        # Connection string:
        conn_str = f"Driver={{ODBC Driver 17 for SQL Server}};" \
                   f"Server={sqlserver};" \
                   f"Database={databaseTo};" \
                   f"Trusted_Connection=Yes;"
    
        # Establish a connection to the database:
        conn = pyodbc.connect(conn_str)
        cursor = conn.cursor()

        # Generate SifraKorisnika and insert valid korisnici into the database:
        for index, row in df_korisnici.iterrows():
            if pd.notna(row['NazivKorisnika']):
                sifra_korisnika = f"{index + 1:02}"  # Generate SifraKorisnika as "01", "11", etc.
                cursor.execute(
                    "INSERT INTO LCZAJ_Korisnici (SifraKorisnika, NazivKorisnika) VALUES (?, ?)",
                    sifra_korisnika, row['NazivKorisnika']
                )

            korisnici_inserted += 1

        # Commit the transaction:
        conn.commit()
        print("Data successfully inserted into: LCZAJ_Korisnici")

    except Exception as e:
        print(f"Error inserting data into 'LCZAJ_Korisnici': {str(e)}")
        conn.rollback()

    finally:
        cursor.close()
        conn.close()

# Write count to a text file:
count_file_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\insert_counts.txt'
with open(count_file_path, 'w') as f:
    f.write(f"LCZAJ_Korisnici: {korisnici_inserted}\n")        