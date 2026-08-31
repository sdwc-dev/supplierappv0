
import openpyxl
from openpyxl.utils import get_column_letter
import json
import os
import shutil
from pathlib import Path

def extract_quotation_data(filepath, output_dir):
    filename = os.path.basename(filepath)
    file_base = os.path.splitext(filename)[0]
    
    # Setup output directories
    images_dir = os.path.join(output_dir, "images", file_base)
    os.makedirs(images_dir, exist_ok=True)
    
    print(f"Processing: {filename}")
    
    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
    except Exception as e:
        return {"error": f"Failed to load workbook: {str(e)}"}

    # Heuristic: Find the most relevant sheet
    # We look for a sheet that contains "Ref" or "Description" in first 20 rows
    target_sheet = None
    header_row_idx = -1
    
    # Potential column headers we care about
    # Key = standardized name, Value = list of possible keywords in excel
    bg_keywords = {
        "ref_no": ["ref no", "code", "item code"],
        "category": ["category", "type"],
        "name": ["item name", "item"],
        "description": ["description", "spec", "specification"],
        "dimensions": ["dimension", "size"],
        "quantity": ["qty", "quantity", "count"],
        "unit": ["unit"],
        "image": ["image", "photo"]
    }

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        # Scan first 15 rows for header
        for r_idx, row in enumerate(ws.iter_rows(max_row=15, values_only=True), start=1):
            if not row: continue
            row_str = [str(c).lower() if c else "" for c in row]
            
            # check if row contains at least 3 relevant keywords
            matches = 0
            for k, possible_names in bg_keywords.items():
                if any(p in cell for cell in row_str for p in possible_names):
                    matches += 1
            
            if matches >= 3:
                target_sheet = ws
                header_row_idx = r_idx
                print(f"  Found header on Sheet '{sheet_name}', Row {r_idx}")
                break
        if target_sheet:
            break
            
    if not target_sheet:
        return {"error": "Could not identify a valid data sheet with headers."}

    ws = target_sheet
    
    # 1. Map Columns
    # header_row is 1-based index `header_row_idx`
    # We get the actual row cells to easier map indices
    header_cells = list(ws[header_row_idx])
    
    col_map = {} # map standard_name -> 0-based col index
    supplier_cols = {} # map supplier_name -> {"unit_price": col_idx, "total_price": col_idx}
    
    # standard columns
    for c_idx, cell in enumerate(header_cells):
        val = str(cell.value).lower() if cell.value else ""
        for k, possible_names in bg_keywords.items():
            if any(p == val or p in val for p in possible_names):
                if k not in col_map: # take first match
                    col_map[k] = c_idx

    # Supplier columns logic
    # We look for "Price" columns. For each, we check the row ABOVE to find Supplier Name.
    # The Supplier Name might be in a merged cell in the row above.
    
    supplier_row_idx = header_row_idx - 1
    if supplier_row_idx > 0:
        supplier_row_cells = list(ws[supplier_row_idx])
        
        # Helper to find value in likely merged cells
        # openpyxl handles merged cells by putting value in top-left, others are empty? 
        # Actually data_only=True might fill them if we are lucky, but often not.
        # We'll traverse merged_cells ranges if needed, or just look at cell value.
        
        for c_idx, cell in enumerate(header_cells):
            val = str(cell.value).lower() if cell.value else ""
            
            if "price" in val or "usd" in val or "cost" in val:
                # Check row above
                sup_cell = supplier_row_cells[c_idx]
                supplier_name = sup_cell.value
                
                # If None, it might be part of a merged cell. 
                # Simple fallback: look left in the supplier row for nearest non-empty string? 
                # Or check merged ranges.
                if not supplier_name:
                    # check if current cell coordinate is in a merged range
                    for rng in ws.merged_cells.ranges:
                        if sup_cell.coordinate in rng:
                            # get top-left value
                            tl_cell = ws.cell(row=rng.min_row, column=rng.min_col)
                            supplier_name = tl_cell.value
                            break
                            
                # If still None, maybe scan left?
                if not supplier_name:
                    # simplistic scan left
                    curr = c_idx
                    while curr >= 0:
                        v = supplier_row_cells[curr].value
                        if v and isinstance(v, str) and len(v) > 2: # heuristic for real name
                            supplier_name = v
                            break
                        curr -= 1
                
                if supplier_name and isinstance(supplier_name, str):
                    supplier_name = supplier_name.strip()
                    if supplier_name.lower() in ["total", "sl no", "ref"]: continue # ignore garbage
                    
                    if supplier_name not in supplier_cols:
                        supplier_cols[supplier_name] = {}
                    
                    if "total" in val:
                        supplier_cols[supplier_name]["total_price"] = c_idx
                    else:
                        supplier_cols[supplier_name]["unit_price"] = c_idx

    # 2. Extract Images
    # Map row_index (0-based) -> list of image paths relative to output_dir
    image_map = {}
    
    if hasattr(ws, '_images'):
        for i, img in enumerate(ws._images):
            # Get anchor row
            # anchor could be OneCellAnchor or TwoCellAnchor
            # _from.row is 0-indexed row number
            try:
                anchor_row = img.anchor._from.row
                
                # Save image
                img_ext = "png" # default
                # try to guess from img.format if likely
                if hasattr(img, "format") and img.format:
                    img_ext = img.format
                
                img_filename = f"row_{anchor_row}_img_{i}.{img_ext}"
                img_path_full = os.path.join(images_dir, img_filename)
                
                with open(img_path_full, "wb") as f:
                    f.write(img._data())
                
                if anchor_row not in image_map:
                    image_map[anchor_row] = []
                image_map[anchor_row].append(os.path.join("images", file_base, img_filename))
                    
            except Exception as e:
                print(f"  Warning: failed to extract image {i}: {e}")

    # 3. Extract Rows
    items = []
    
    # Iterate from header_row + 1
    for r_idx in range(header_row_idx + 1, ws.max_row + 1):
        # 0-based row index for lists is r_idx - 1, but we use ws[r_idx] (1-based)
        # However, for image_map which uses 0-based row index from anchor:
        # anchor.row 0 = Excel Row 1.
        # So Excel Row `r_idx` corresponds to anchor row `r_idx - 1`.
        
        row_cells = list(ws[r_idx])
        
        # Check if row is empty/valid
        # Check known columns like "Ref" or "Description"
        has_data = False
        if "description" in col_map:
             val = row_cells[col_map["description"]].value
             if val: has_data = True
        elif "ref_no" in col_map:
             val = row_cells[col_map["ref_no"]].value
             if val: has_data = True
             
        if not has_data:
            continue
            
        item = {}
        
        # Basic Info
        for field, col_idx in col_map.items():
            val = row_cells[col_idx].value
            item[field] = str(val).strip() if val is not None else None
            
        # Images
        current_anchor_row = r_idx - 1
        if current_anchor_row in image_map:
            item["images"] = image_map[current_anchor_row]
        else:
            item["images"] = []
            
        # Suppliers
        item["quotations"] = {}
        for supp_name, cols in supplier_cols.items():
            supp_data = {}
            if "unit_price" in cols:
                val = row_cells[cols["unit_price"]].value
                supp_data["unit_price"] = val
            if "total_price" in cols:
                val = row_cells[cols["total_price"]].value
                supp_data["total_price"] = val
            
            if supp_data:
                item["quotations"][supp_name] = supp_data
        
        items.append(item)

    return {
        "file": filename,
        "suppliers": list(supplier_cols.keys()),
        "items": items
    }

def main():
    files = [
        "/Users/sandeshdhurvey/Desktop/supplier app/BOQ_COMPARISON_2768.xlsx",
        "/Users/sandeshdhurvey/Desktop/supplier app/2754_Cost Comparison.xlsx"
    ]
    output_dir = "/Users/sandeshdhurvey/Desktop/supplier app/extracted_data"
    os.makedirs(output_dir, exist_ok=True)
    
    results = []
    
    for f in files:
        if os.path.exists(f):
            data = extract_quotation_data(f, output_dir)
            results.append(data)
        else:
            print(f"File not found: {f}")
            
    # Save JSON
    json_path = os.path.join(output_dir, "quotation_data.json")
    with open(json_path, "w") as f:
        json.dump(results, f, indent=2)
        
    print(f"\nExtraction complete. Data saved to {json_path}")

if __name__ == "__main__":
    main()
