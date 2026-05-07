import os
import pandas as pd
import pyodbc
from openpyxl import Workbook
from openpyxl.styles import PatternFill

# Connection data:
sqlserver = 'lcv75\\sql2019'
databaseTo = 'Excel_To_SPI_Importer'

# Initialize counters:
partner_inserted = 0

# Load Excel file and specify the sheet name
#file_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\Import-Partneri-Clean.xlsx'
file_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\Import-Partneri-Dirty-Partner.xlsx'
sheet_name = 'Partneri'

# Read the Excel file into a DataFrame & change OIB into string:
df = pd.read_excel(file_path, sheet_name=sheet_name, dtype={'OIB_Partnera': str})

# Extract relevant columns and rename them:
df_Partneri = df[['Naziv_Korisnika', 'Naziv_Partnera', 'Vrsta_Partnera', 'Naziv_Ulice', 'Kucanski_Broj_Partnera', 'OIB_Partnera']] \
    .rename(columns={'Naziv_Korisnika': 'NazivKorisnika', 'Naziv_Partnera': 'NazivPartnera', 
                     'Vrsta_Partnera': 'VrstaPartnera', 'Naziv_Ulice': 'NazivUlice', 
                     'Kucanski_Broj_Partnera': 'KucanskiBrojPartnera', 'OIB_Partnera': 'OIB'})

# Check for duplicates based on combination of NazivKorisnika and NazivPartnera (mast be unique):
duplicate_mask = df_Partneri.duplicated(subset=['NazivKorisnika', 'NazivPartnera'], keep=False)
invalid_Partneri_duplicate = df_Partneri[duplicate_mask]

# Check and validate VrstaPartnera values (must be: S, E or D):
valid_vrsta_values = ['S', 'E', 'D']
invalid_vrsta_mask = ~df_Partneri['VrstaPartnera'].isin(valid_vrsta_values)
invalid_Partneri_vrsta = df_Partneri[invalid_vrsta_mask]

# Check and validate KucanskiBrojPartnera values (must be numerical):
invalid_kucanski_broj_mask = ~df_Partneri['KucanskiBrojPartnera'].astype(str).str.isdigit()
invalid_Partneri_kucanski_broj = df_Partneri[invalid_kucanski_broj_mask]

# Create a new Excel file with highlighted invalid values:
wb = Workbook()
ws = wb.active
ws.title = "Invalid - Partneri"

# Define a red fill for highlighting:
red_fill = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")

# Write header with all column names & add remark:
header_row = list(df_Partneri.columns)
ws.append(header_row + ["Remark"])  # Append "Remark" to the header

# Function to write invalid data to the worksheet:
def write_invalid_data(dataframe, remark, starting_row):
    for index, row in dataframe.iterrows():
        for col_idx, value in enumerate(row):
            ws.cell(row=starting_row, column=col_idx + 1, value=value)
        cell = ws.cell(row=starting_row, column=len(row) + 1, value=remark)
        cell.fill = red_fill
        starting_row += 1
    return starting_row

# Start writing data from the second row:
row_number = 2

# Write invalid Partneri duplicates:
if not invalid_Partneri_duplicate.empty:
    row_number = write_invalid_data(invalid_Partneri_duplicate, "Partner je dupliciran", row_number)

# Write invalid VrstaPartnera values:
if not invalid_Partneri_vrsta.empty:
    row_number = write_invalid_data(invalid_Partneri_vrsta, "Neispravna vrsta partnera", row_number)

# Write invalid KucanskiBrojPartnera values:
if not invalid_Partneri_kucanski_broj.empty:
    row_number = write_invalid_data(invalid_Partneri_kucanski_broj, "Neispravan kućni broj partnera", row_number)    

# Save the workbook if there are any invalid entries:
if not invalid_Partneri_duplicate.empty or not invalid_Partneri_vrsta.empty or not invalid_Partneri_kucanski_broj.empty:
    output_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\Invalid_Partneri.xlsx'
    wb.save(output_path)
    os.startfile(output_path)
    print("Postoje problemi koje potrebno riješiti")

# All Partner's values are valid, connect to the database and insert them:  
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

        for index, row in df_Partneri.iterrows():
            # Fetch SifraKorisnika based on NazivKorisnika from LCZAJ_Korisnici table:
            cursor.execute(
                "SELECT SifraKorisnika FROM LCZAJ_Korisnici WHERE NazivKorisnika = ?",
                row['NazivKorisnika']
            )
            sifra_korisnika_row = cursor.fetchone()
            if sifra_korisnika_row:
                sifra_korisnika = sifra_korisnika_row[0]
                
                # Generate SifraPartnera as a sequential number, formatted with leading zeros:
                sifra_partnera = f"{index + 1:02}" # Generate SifraKorisnika as "01", "02", etc.
                
                # Fetch SifraUlice based on combination of SifraKorisnika and NazivUlice from LCZAJ_Ulice table:
                cursor.execute(
                    "SELECT SifraUlice FROM LCZAJ_Ulice WHERE SifraKorisnika = ? AND NazivUlice = ?",
                    sifra_korisnika, row['NazivUlice']
                )
                sifra_ulice_row = cursor.fetchone()
                if sifra_ulice_row:
                    sifra_ulice = sifra_ulice_row[0]

                    # Check if OIB is null, and insert None (which translates to SQL NULL)
                    oib_value = None if pd.isna(row['OIB']) else row['OIB']
                    
                    # Insert into LCZAJ_Partneri table:
                    cursor.execute(
                        "INSERT INTO LCZAJ_Partneri (SifraKorisnika, SifraPartnera, NazivPartnera, VrstaPartnera, SifraUlice, KucanskiBrojPartnera, OIB) VALUES (?, ?, ?, ?, ?, ?, ?)",
                        sifra_korisnika, sifra_partnera, row['NazivPartnera'], row['VrstaPartnera'], sifra_ulice, row['KucanskiBrojPartnera'], oib_value
                    )
        
            partner_inserted += 1

        # Commit the transaction:
        conn.commit()
        print("Data successfully inserted into: LCZAJ_Partneri")

    except Exception as e:
        print(f"Error inserting data into 'LCZAJ_Partneri': {str(e)}")
        conn.rollback()

    finally:
        cursor.close()
        conn.close()

# Append count to the text file
count_file_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\insert_counts.txt'
with open(count_file_path, 'a') as f:
    f.write(f"LCZAJ_Partneri: {partner_inserted}\n")

# Read counts from the text file
counts = []
with open(count_file_path, 'r') as f:
    counts = f.readlines()

# Create a new Excel file with counts:
wb = Workbook()
ws = wb.active
ws.title = "Insert Report Counts"

# Write header:
ws.append(["Table Name", "Records Inserted"])

# Write counts to the Excel file:
for count in counts:
    table_name, record_count = count.strip().split(': ')
    ws.append([table_name, int(record_count)])

# Save the workbook:
output_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\Insert_Count_Report.xlsx'
wb.save(output_path)
os.startfile(output_path)        