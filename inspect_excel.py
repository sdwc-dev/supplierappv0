
import openpyxl
import pandas as pd
import sys
import os

def inspect_file(filepath):
    print(f"Inspecting {filepath}...")
    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
        print("Sheet names:", wb.sheetnames)
        
        for sheet in wb.sheetnames:
            print(f"\n--- Sheet: {sheet} ---")
            ws = wb[sheet]
            
            # Print first few rows found
            data = []
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                if i >= 10: break
                data.append(row)
            
            df = pd.DataFrame(data)
            print(df.to_string())
            
            # Check for images
            if hasattr(ws, '_images'):
                 print(f"Found {len(ws._images)} images in {sheet}")
                 for img in ws._images[:5]:
                     print(f"Image: {img.ref} - {img.anchor}")
            else:
                print("No _images attribute found (might use different internal storage).")

    except Exception as e:
        import traceback
        traceback.print_exc()
        print(f"Error reading {filepath}: {e}")

if __name__ == "__main__":
    files = [
        "/Users/sandeshdhurvey/Desktop/supplier app/2025_WDCO BOQ Format_pricing 1 2.xlsx"
    ]
    for f in files:
        if os.path.exists(f):
            inspect_file(f)
        else:
            print(f"File not found: {f}")
