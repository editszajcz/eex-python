import subprocess
import pandas as pd
from openpyxl import load_workbook
import os
from datetime import datetime
import re
import shutil

def extract_date_from_filename(filename):
    """Dátum kinyerése a fájlnévből"""
    match = re.search(r'(\d{4}-\d{2}-\d{2})', filename)
    if match:
        return match.group(1)
    return None

def get_column_mapping():
    """CSV oszlopok és Excel oszlopok megfeleltetése"""
    return {
        'power': {
            '2025 Oct': '2025 OCT',
            '2025 Nov': '2025 NOV', 
            '2025 Dec': '2025 DEC',
            '2026 Jan': '2026 JAN',
            '2026 Feb': '2026 FEB',
            '2026 Mar': '2026 MAR',
            '2026 Apr': '2026 APR', 
            '2026 May': '2026 MAY',
            '2026 Jun': '2026 JUN',
            '2026 Jul': '2026 JUL',
            '2026 Aug': '2026 AUG',
            '2026 Sep': '2026 SEP',
            '2026 Oct': '2026 OCT',
            '2026 Nov': '2026 NOV',
            '2026 Dec': '2026 DEC', 
            '2027 Jan': '2027 JAN',
            '2027 Feb': '2027 FEB',
            '2027 Mar': '2027 MAR',
            '2027 Apr': '2027 APR', 
            '2027 May': '2027 MAY',
            '2027 Jun': '2027 JUN',
            '2027 Jul': '2027 JUL',
            '2027 Aug': '2027 AUG',
            '2027 Sep': '2027 SEP',
            '2027 Oct': '2027 OCT',
            '2027 Nov': '2027 NOV',
            '2027 Dec': '2027 DEC', 
            '2028 Jan': '2028 JAN',
            '2028 Feb': '2028 FEB',
            '2028 Mar': '2028 MAR',
            '2028 Apr': '2028 APR', 
            '2028 May': '2028 MAY',
            '2028 Jun': '2028 JUN',
            '2028 Jul': '2028 JUL',
            '2028 Aug': '2028 AUG',
            '2028 Sep': '2028 SEP',
            'Q1 26': 'Q1 26',
            'Q2 26': 'Q2 26',
            'Q3 26': 'Q3 26', 
            'Q4 26': 'Q4 26',
            'Q1 27': 'Q1 27',  
            'Q2 27': 'Q2 27',
            'Q3 27': 'Q3 27',
            'Q4 27': 'Q4 27',
            'Q1 28': 'Q1 28',  
            'Q2 28': 'Q2 28',
            'Q3 28': 'Q3 28',
            'Q4 28': 'Q4 28',
            'CAL 26': 'CAL 26',
            'CAL 27': 'CAL 27',
            'CAL 28': 'CAL 28',
            'CAL 29': 'CAL 29',  
            'CAL 30': 'CAL 30',
            'CAL 31': 'CAL 31'
        },
        'gas': {
            '2025 Oct': '2025 OCT',
            '2025 Nov': '2025 NOV', 
            '2025 Dec': '2025 DEC',
            '2026 Jan': '2026 JAN',
            '2026 Feb': '2026 FEB',
            '2026 Mar': '2026 MAR',
            '2026 Apr': '2026 APR', 
            '2026 May': '2026 MAY',
            '2026 Jun': '2026 JUN',
            '2026 Jul': '2026 JUL',
            '2026 Aug': '2026 AUG',
            '2026 Sep': '2026 SEP',
            '2026 Oct': '2026 OCT',
            '2026 Nov': '2026 NOV',
            '2026 Dec': '2026 DEC', 
            '2027 Jan': '2027 JAN',
            '2027 Feb': '2027 FEB',
            '2027 Mar': '2027 MAR',
            '2027 Apr': '2027 APR', 
            '2027 May': '2027 MAY',
            '2027 Jun': '2027 JUN',
            '2027 Jul': '2027 JUL',
            '2027 Aug': '2027 AUG',
            '2027 Sep': '2027 SEP',
            '2027 Oct': '2027 OCT',
            '2027 Nov': '2027 NOV',
            '2027 Dec': '2027 DEC', 
            '2028 Jan': '2028 JAN',
            '2028 Feb': '2028 FEB',
            '2028 Mar': '2028 MAR',
            '2028 Apr': '2028 APR', 
            '2028 May': '2028 MAY',
            '2028 Jun': '2028 JUN',
            '2028 Jul': '2028 JUL',
            '2028 Aug': '2028 AUG',
            '2028 Sep': '2028 SEP',
            'Q1 26': 'Q1 26',
            'Q2 26': 'Q2 26',
            'Q3 26': 'Q3 26', 
            'Q4 26': 'Q4 26',
            'Q1 27': 'Q1 27',  
            'Q2 27': 'Q2 27',
            'Q3 27': 'Q3 27',
            'Q4 27': 'Q4 27',
            'Q1 28': 'Q1 28',  
            'Q2 28': 'Q2 28',
            'Q3 28': 'Q3 28',
            'Q4 28': 'Q4 28',
            'CAL 26': 'CAL 26',
            'CAL 27': 'CAL 27',
            'CAL 28': 'CAL 28',
            'CAL 29': 'CAL 29',  
            'CAL 30': 'CAL 30',
            'CAL 31': 'CAL 31'
        },
        'eua': {
            '2025 Dec': 'CAL 25',
            '2026 Dec': 'CAL 26',
            '2027 Dec': 'CAL 27',
            '2028 Dec': 'CAL 28',
            '2029 Dec': 'CAL 29',  
            '2030 Dec': 'CAL 30',
            '2031 Dec': 'CAL 31',
            '2032 Dec': 'CAL 32',
            '2033 Dec': 'CAL 33'
        }
    }

def find_excel_column_by_name(worksheet, column_name):
    """Oszlop keresése név alapján az Excel munkalapban"""
    for col in range(1, worksheet.max_column + 1):
        cell_value = worksheet.cell(row=1, column=col).value
        if cell_value and str(cell_value).strip() == column_name:
            return col
    return None

def run_exe_and_process_data():
    try:
        # 1. EXE futtatása - változtasd meg a working directory-t
        exe_path = r'C:\Users\edit.szajcz\OneDrive - Budapesti Erőmű ZRt\ELEMZÉS\EEX_adat\EEXCommodityPrices-v2.exe'  
        exe_dir = os.path.dirname(exe_path)
        
        # EXE futtatása a saját könyvtárából
        result = subprocess.run(exe_path, capture_output=True, text=True, timeout=300, cwd=exe_dir)
        
        if result.returncode != 0:
            print(f'EXE futtatási hiba: {result.stderr}')
            return False
        
        print('EXE sikeresen lefutott')
        
        # 2. Letöltött fájlok keresése - az EXE könyvtárában
        download_folder = exe_dir  # Itt keressük a fájlokat
        file_types = ['power', 'gas', 'eua']
        
        processed_files = []
        
        for file_type in file_types:
            for filename in os.listdir(download_folder):
                if filename.startswith(file_type) and filename.endswith('.csv'):
                    file_path = os.path.join(download_folder, filename)
                    date_str = extract_date_from_filename(filename)
                    
                    if date_str:
                        processed_files.append({
                            'type': file_type,
                            'path': file_path,
                            'date': date_str,
                            'filename': filename
                        })
                        break
        
        if len(processed_files) != 3:
            print(f'Nem találtam mind a 3 fájlt. Talált: {len(processed_files)}')
            return False
        
        # 3. Excel fájl megnyitása
        excel_file = r'C:\Users\edit.szajcz\OneDrive - Budapesti Erőmű ZRt\ELEMZÉS\Commodity_price.xlsx'  
        
        if not os.path.exists(excel_file):
            print(f'{excel_file} nem található')
            return False
        
        wb = load_workbook(excel_file)
        worksheet_mapping = {'power': 'Power', 'gas': 'Gas', 'eua': 'EUA'}
        column_mapping = get_column_mapping()
        
        # 4. Minden fájl feldolgozása
        for file_info in processed_files:
            # CSV beolvasása
            df = pd.read_csv(file_info['path'])
            
            # Munkalap kiválasztása
            worksheet_name = worksheet_mapping[file_info['type']]
            ws = wb[worksheet_name]
            
            # Következő üres sor megkeresése az A oszlopban
            next_row = 1
            while ws[f'A{next_row}'].value is not None:
                next_row += 1
            
            # Dátum beillesztése (A oszlop)
            ws.cell(row=next_row, column=1, value=file_info['date'])
            
            # Adatok beillesztése oszloponként
            file_column_mapping = column_mapping[file_info['type']]
            
            for csv_col, excel_col in file_column_mapping.items():
                if excel_col is None:
                    continue
                    
                if csv_col in df.columns:
                    excel_col_num = find_excel_column_by_name(ws, excel_col)
                    
                    if excel_col_num:
                        value = df[csv_col].iloc[0]
                        ws.cell(row=next_row, column=excel_col_num, value=value)
                        print(f'{csv_col} -> {excel_col}: {value}')
            
            print(f'{file_info["type"]} adatok hozzáadva a {worksheet_name} munkalaphoz')
        
        # 5. Excel fájl mentése
        wb.save(excel_file)
        print('Excel fájl sikeresen mentve')
        
        # 6. Fájlok áthelyezése archív mappába
        archive_folder = os.path.join(download_folder, "Price_Price_adatbázis")
        if not os.path.exists(archive_folder):
            os.makedirs(archive_folder)
        
        for file_info in processed_files:
            source = file_info['path']
            destination = os.path.join(archive_folder, file_info['filename'])
            if os.path.exists(source):
                shutil.move(source, destination)
                print(f"Fájl áthelyezve: {file_info['filename']}")
        
        print('Minden fájl sikeresen áthelyezve az archív mappába')
        
        return True
        
    except Exception as e:
        print(f'Hiba történt: {str(e)}')
        return False

if __name__ == '__main__':
    success = run_exe_and_process_data()
    if success:
        print('Automatizálás sikeresen lefutott')
    else:
        print('Hiba történt')
