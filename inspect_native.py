import zipfile
import pandas as pd
import os
import sys

def inspect_xlsx_structure(filepath):
    print(f"Inspecting structure of {filepath} as ZIP...")
    try:
        with zipfile.ZipFile(filepath, 'r') as z:
            # List media files
            media_files = [f for f in z.namelist() if f.startswith('xl/media/')]
            print(f"Found {len(media_files)} media files:")
            for m in media_files:
                print(f" - {m}")
            
            # Try reading with pandas
            print("\nAttempting to read text with pandas...")
            xl = pd.ExcelFile(filepath)
            print("Sheet names:", xl.sheet_names)
            for sheet in xl.sheet_names:
                df = parse_sheet(xl, sheet)
                print(f"\n--- Sheet: {sheet} ---")
                print(df.head().to_string())

    except Exception as e:
        print(f"Error inspecting {filepath}: {e}")
        import traceback
        traceback.print_exc()

def parse_sheet(xl, sheet_name):
     try:
        return xl.parse(sheet_name).head(10)
     except Exception as e:
        print(f"Error parsing sheet {sheet_name}: {e}")
        return pd.DataFrame()

if __name__ == "__main__":
    f = "/Users/sandeshdhurvey/Desktop/supplier app/2025_WDCO BOQ Format_pricing 1 2.xlsx"
    if os.path.exists(f):
        inspect_xlsx_structure(f)
    else:
        print(f"File not found: {f}")
