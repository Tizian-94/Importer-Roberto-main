import os
import pandas as pd
import pyodbc
from openpyxl import Workbook
from openpyxl.styles import PatternFill

# Connection data:
sqlserver = 'lcv75\sql2019'
databaseTo = 'Excel_To_SPI_Importer'

# Initialize counters:
ulice_inserted = 0

# Load Excel file and specify the sheet name:
#file_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\Import-Partneri-Clean.xlsx'
file_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\Import-Partneri-Dirty-Ulice.xlsx'
sheet_name = 'Partneri'

df = pd.read_excel(file_path, sheet_name=sheet_name)

# Extract distinct values from column Naziv_Korisnika & Naziv_Ulice:
df_ulice = df[['Naziv_Korisnika', 'Naziv_Ulice']].drop_duplicates().rename(columns={'Naziv_Korisnika': 'NazivKorisnika', 'Naziv_Ulice': 'NazivUlice'})

# Validate if NazivUlice is not empty (NULL):
invalid_ulice = df_ulice[df_ulice['NazivUlice'].isna()]

# Write invalid Ulice or valid ones into database:
if not invalid_ulice.empty:
    # Create a new Excel file with highlighted invalid values
    wb = Workbook()
    ws = wb.active
    ws.title = "Invalid - Ulice"

    # Define a red fill for highlighting
    red_fill = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")

    # Create Excel header:
    ws.append(["NazivKorisnika", "NazivUlice", "Remark"])

    # Write data and highlight only invalid cells:
    row_number = 2  # Start writing data from the second row
    for index, row in df_ulice.iterrows():
        korisnik_value = row['NazivKorisnika']
        ulice_value = row['NazivUlice']
    
        if pd.notna(ulice_value):
            ws.cell(row=row_number, column=1, value=korisnik_value)
            ws.cell(row=row_number, column=2, value=ulice_value)
        else:
            ws.cell(row=row_number, column=1, value=korisnik_value)
            cell = ws.cell(row=row_number, column=2, value="")
            cell.fill = red_fill
            ws.cell(row=row_number, column=3, value="Vrijednost mora biti upisana")
    
        row_number += 1  # Increment the row number

    # Save invalid ones into workbook:
    output_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\Invalid_Ulice.xlsx'
    wb.save(output_path)
    
    # Open the Excel file automatically:
    os.startfile(output_path)
    print("Postoje problemi koje potrebno riješiti")

# All NazivUlice values are valid, connect to the database and insert them:    
else:
    try:
        # Connection string:
        conn_str = f"Driver={{ODBC Driver 17 for SQL Server}};" \
                   f"Server={sqlserver};" \
                   f"Database={databaseTo};" \
                   f"Trusted_Connection=Yes;"
    
        # Establish a connection to the database
        conn = pyodbc.connect(conn_str)
        cursor = conn.cursor()

        # Generate SifraUlice and insert valid ulice into the database:
        for index, row in df_ulice.iterrows():
            if pd.notna(row['NazivUlice']):            
                sifra_ulice = f"{index + 1:02}" # Generate SifraUlice as "01", "02", etc.
                naziv_ulice = row['NazivUlice']
            
                # Fetch SifraKorisnika based on NazivKorisnika from LCZAJ_Korisnici table:
                cursor.execute(
                    "SELECT SifraKorisnika FROM LCZAJ_Korisnici WHERE NazivKorisnika = ?",
                    row['NazivKorisnika']
                )
                sifra_korisnika_row = cursor.fetchone()
                if sifra_korisnika_row:
                    sifra_korisnika = sifra_korisnika_row[0]
                
                    # Insert into LCZAJ_Ulice table:
                    cursor.execute(
                        "INSERT INTO LCZAJ_Ulice (SifraKorisnika, SifraUlice, NazivUlice) VALUES (?, ?, ?)",
                        sifra_korisnika, sifra_ulice, naziv_ulice
                    )

            ulice_inserted += 1
                        
        # Commit the transaction:
        conn.commit()
        print("Data successfully inserted into: LCZAJ_Ulice")

    except Exception as e:
        print(f"Error inserting data into 'LCZAJ_Ulice': {str(e)}")
        conn.rollback()

    finally:
        cursor.close()
        conn.close()

# Append count to the text file:
count_file_path = r'C:\Users\poroberto\Desktop\Prezentacije\Importer\insert_counts.txt'
with open(count_file_path, 'a') as f:
    f.write(f"LCZAJ_Ulice: {ulice_inserted}\n")        