
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
import pandas as pd
import google.generativeai as genai
from dotenv import load_dotenv
import json
import time
import base64
from openai import OpenAI, RateLimitError, OpenAIError

# Load environment variables
load_dotenv()

def setup_gemini(api_key=None):
    if not api_key:
        api_key = os.getenv("GEMINI_API_KEY")
    
    if not api_key:
        print("Error: GEMINI_API_KEY not found in .env files")
        # Don't exit here if called from library, just raise
        raise ValueError("GEMINI_API_KEY not provided")
        
    genai.configure(api_key=api_key)

def extract_images_from_xlsx(filepath, output_dir):
    """
    Extracts images from xlsx (zip) and maps them to row indices.
    Returns a dict: {row_index (0-based): [image_path]}
    """
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    image_map = {} # row_idx -> list of local image paths
    
    try:
        with zipfile.ZipFile(filepath, 'r') as z:
            # 1. Parse Relationships to get RID -> Target File
            rels_path = 'xl/drawings/_rels/drawing1.xml.rels'
            if rels_path not in z.namelist():
                print(f"No drawing rels found at {rels_path}")
                return {}
            
            rels_map = {} # rId -> target_filename
            with z.open(rels_path) as f:
                tree = ET.parse(f)
                root = tree.getroot()
                # Namespace usually: http://schemas.openxmlformats.org/package/2006/relationships
                ns = {'r': 'http://schemas.openxmlformats.org/package/2006/relationships'}
                for rel in root.findall('r:Relationship', ns):
                    rid = rel.get('Id')
                    target = rel.get('Target')
                    # Target is usually like "../media/image1.jpeg"
                    target_fname = os.path.basename(target)
                    rels_map[rid] = target_fname

            # 2. Parse Drawing XML to get Anchor Row -> RID
            drawing_path = 'xl/drawings/drawing1.xml'
            if drawing_path not in z.namelist():
                 print(f"No drawing xml found at {drawing_path}")
                 return {}

            with z.open(drawing_path) as f:
                tree = ET.parse(f)
                root = tree.getroot()
                # Namespaces
                # xdr: http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing
                # a: http://schemas.openxmlformats.org/drawingml/2006/main
                
                # ElementTree findall with namespace is verbose, so we might strip namespaces or just use wildcard
                # But let's try with correct namespace mapping if possible, or just iter
                
                # TwoCellAnchor or OneCellAnchor
                for anchor in root:
                    # Find 'from' row
                    from_marker = anchor.find('{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}from')
                    if from_marker is None: continue
                    
                    row_elem = from_marker.find('{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}row')
                    if row_elem is None: continue
                    
                    row_idx = int(row_elem.text)
                    
                    # Find 'blip' to get embed ID
                    # Structure: pic -> blipFill -> blip {embed: rId}
                    pic = anchor.find('{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}pic')
                    if pic is None: continue
                    
                    blip_fill = pic.find('{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}blipFill')
                    if blip_fill is None: continue
                    
                    blip = blip_fill.find('{http://schemas.openxmlformats.org/drawingml/2006/main}blip')
                    if blip is None: continue
                    
                    embed_id = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                    
                    if embed_id and embed_id in rels_map:
                        img_filename = rels_map[embed_id]
                        # Extract the image file
                        media_path = f"xl/media/{img_filename}"
                        if media_path in z.namelist():
                            local_img_path = os.path.join(output_dir, f"row_{row_idx}_{img_filename}")
                            with open(local_img_path, 'wb') as img_f:
                                img_f.write(z.read(media_path))
                            
                            if row_idx not in image_map:
                                image_map[row_idx] = []
                            image_map[row_idx].append(local_img_path)

    except Exception as e:
        print(f"Error extracting images: {e}")
        import traceback
        traceback.print_exc()
        
    return image_map

def get_gemini_prediction(description, img_path):
    """
    Sends description and image to Gemini for price prediction.
    """
    # Use gemini-2.0-flash as per fix
    model = genai.GenerativeModel('gemini-2.0-flash')
    
    prompt = f"""
    Consider that you are a Chinese luxary supplier and you have to give the price from the market price.
    
    Product Description: {description}
    
    Based on the image and description, tell the estimated price in USD.
    Return ONLY a JSON object with this format, no other text:
    {{
        "estimated_price_usd": 123.45,
        "reasoning": "brief explanation"
    }}
    """
    
    try:
        img_file = genai.upload_file(img_path)
        
        while img_file.state.name == "PROCESSING":
            time.sleep(1)
            img_file = genai.get_file(img_file.name)
            
        if img_file.state.name == "FAILED":
             raise ValueError("Image processing failed")

        response = model.generate_content([prompt, img_file])
        
        # Cleanup
        img_file.delete()
        
        txt = response.text.strip()
        # Clean json block if exists
        if txt.startswith("```json"):
            txt = txt[7:-3]
        elif txt.startswith("```"):
            txt = txt[3:-3]
            
        return json.loads(txt)

    except Exception as e:
        print(f"Gemini Error: {e}")
        return {"error": str(e)}

def get_openai_prediction(description, img_path, api_key):
    """
    Sends description and image to OpenAI for price prediction.
    Implements FAIL FAST logic: If rate limit hit, return skipped message immediately.
    """
    client = OpenAI(api_key=api_key)
    
    # Encode image
    try:
        with open(img_path, "rb") as image_file:
            encoded_string = base64.b64encode(image_file.read()).decode('utf-8')
    except Exception as e:
        return {"error": f"Image read error: {e}"}

    prompt = f"""
    Consider that you are a Chinese luxary supplier and you have to give the price from the market price.
    
    Product Description: {description}
    
    Based on the image and description, tell the estimated price in USD.
    Return ONLY a JSON object with this format, no other text:
    {{
        "estimated_price_usd": 123.45,
        "reasoning": "brief explanation"
    }}
    """
    
    try:
        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {
                    "role": "user",
                    "content": [
                        {"type": "text", "text": prompt},
                        {
                            "type": "image_url",
                            "image_url": {
                                "url": f"data:image/jpeg;base64,{encoded_string}"
                            },
                        },
                    ],
                }
            ],
            max_tokens=300
        )
        
        txt = response.choices[0].message.content.strip()
        # Clean json block if exists
        if txt.startswith("```json"):
            txt = txt[7:-3]
        elif txt.startswith("```"):
            txt = txt[3:-3]
            
        return json.loads(txt)

    except RateLimitError:
        print("OpenAI Rate Limit Hit - Skipping to maintain speed.")
        return {"error": "Rate Limit Hit (Skipped)", "skipped": True}
        
    except Exception as e:
        print(f"OpenAI Error: {e}")
        return {"error": str(e)}

def process_excel_file(xlsx_path, output_dir, api_key=None, openai_api_key=None, status_callback=None):
    """
    Main processing logic.
    status_callback(msg, progress_0_to_1) - optional callback for UI
    """
    if api_key:
        setup_gemini(api_key)
    else:
        # try default env
        setup_gemini()

    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
        
    images_dir = os.path.join(output_dir, "images")
    
    if status_callback: status_callback("Extracting images...", 0.1)
    print("Step 1: Extracting Images...")
    
    image_map = extract_images_from_xlsx(xlsx_path, images_dir)
    print(f"Found images for {len(image_map)} rows.")
    
    if status_callback: status_callback("Reading Excel data...", 0.2)
    print("Step 2: Reading Excel Data...")
    
    # Header detection logic
    df = pd.read_excel(xlsx_path, sheet_name=0, header=None)
    
    # Find header row
    header_idx = -1
    for i, row in df.iterrows():
        row_str = row.astype(str).str.lower().tolist()
        if "description" in " ".join(row_str) and "unit" in " ".join(row_str):
            header_idx = i
            break
            
    if header_idx == -1:
        msg = "Could not find header row (looking for 'description' and 'unit')."
        print(msg)
        return {"error": msg}

    print(f"Found header at row {header_idx}")
    
    # Reload with correct header
    df = pd.read_excel(xlsx_path, sheet_name=0, header=header_idx)
    
    # Identify relevant columns
    cols = df.columns.tolist()
    desc_col = next((c for c in cols if "description" in str(c).lower()), None)
    
    if not desc_col:
        msg = "Could not find Description column."
        print(msg)
        return {"error": msg}
        
    results = []
    
    print("Step 3: Processing Rows and Querying Gemini & OpenAI...")
    count = 0
    total_rows = len(df)
    
    for idx, row in df.iterrows():
        excel_row_0based = header_idx + 1 + idx
        
        description = row[desc_col]
        
        # Check if we have an image for this row
        img_paths = image_map.get(excel_row_0based)
        
        # Fallback
        if not img_paths:
            img_paths = image_map.get(excel_row_0based - 1)
            
        if not img_paths or pd.isna(description):
            continue
            
        products_snippet = str(description)[:30]
        if status_callback: 
            # Calculate progress roughly from 0.2 to 1.0
            p = 0.2 + (0.8 * (idx / total_rows))
            status_callback(f"Processing: {products_snippet}...", p)
            
        print(f"Processing Row {excel_row_0based + 1}: {str(description)[:50]}...")
        
        # Use first image
        img_path = img_paths[0]
        
        # Gemini
        prediction_gemini = get_gemini_prediction(description, img_path)
        print(f"  Gemini: {prediction_gemini}")
        
        # OpenAI (if key provided)
        prediction_openai = None
        if openai_api_key:
            prediction_openai = get_openai_prediction(description, img_path, openai_api_key)
            print(f"  OpenAI: {prediction_openai}")
        
        results.append({
            "row_index": excel_row_0based + 1,
            "description": description,
            "image_path": img_path,
            "gemini_result": prediction_gemini,
            "openai_result": prediction_openai
        })
        
        count += 1
        # Fast loop - restored to 2 seconds
        # We rely on skipping OpenAI if rate limited
        time.sleep(2)
        
    # Save results
    out_file = os.path.join(output_dir, "prediction_results.json")
    with open(out_file, "w") as f:
        json.dump(results, f, indent=2)
        
    print(f"Saved {len(results)} results to {out_file}")
    if status_callback: status_callback("Done!", 1.0)
    
    return results

def main():
    xlsx_path = "/Users/sandeshdhurvey/Desktop/supplier app/2025_WDCO BOQ Format_pricing 1 2.xlsx"
    output_dir = "/Users/sandeshdhurvey/Desktop/supplier app/extracted_data"
    
    # Ensure key is loaded
    load_dotenv()
    if not os.getenv("GEMINI_API_KEY"):
        print("GEMINI_API_KEY not found in env.")
        return

    process_excel_file(xlsx_path, output_dir, openai_api_key=os.getenv("OPENAI_API_KEY"))

if __name__ == "__main__":
    main()
