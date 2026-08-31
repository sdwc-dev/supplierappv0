
import streamlit as st
import os
import pandas as pd
import json
import tempfile
from extract_gemini_prices import process_excel_file
from dotenv import load_dotenv

# Load env variables
load_dotenv()

st.set_page_config(page_title="Gemini & OpenAI Pricing Extractor", layout="wide")

st.title("Pricing Extractor: Gemini vs OpenAI 🤖")

with st.sidebar:
    st.header("Settings")
    api_key_input = st.text_input("Gemini API Key", type="password", value=os.getenv("GEMINI_API_KEY", ""))
    if not api_key_input:
        st.warning("Please provide a Gemini API Key.")
        
    openai_api_key_input = st.text_input("OpenAI API Key", type="password", value=os.getenv("OPENAI_API_KEY", ""))
    if not openai_api_key_input:
        st.warning("Please provide an OpenAI API Key for 2nd opinion.")
    
    st.info("Extracts images from Excel BOQ and predicts prices using Gemini 2.0 Flash and OpenAI GPT-4o-mini.")

uploaded_file = st.file_uploader("Upload Excel BOQ (.xlsx)", type=["xlsx"])

if uploaded_file:
    # Save to temp
    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
        tmp.write(uploaded_file.getvalue())
        tmp_path = tmp.name
        
    st.success("File uploaded successfully!")
    
    if st.button("Start Extraction & Prediction"):
        if not api_key_input:
            st.error("Gemini API Key is required at minimum.")
        else:
            # Create a progress container
            progress_bar = st.progress(0)
            status_text = st.empty()
            
            def update_progress(msg, p):
                status_text.text(msg)
                progress_bar.progress(min(p, 1.0))
                
            output_dir = os.path.join(os.getcwd(), "extracted_data_st")
            
            try:
                results = process_excel_file(
                    xlsx_path=tmp_path, 
                    output_dir=output_dir, 
                    api_key=api_key_input,
                    openai_api_key=openai_api_key_input,
                    status_callback=update_progress
                )
                
                if isinstance(results, dict) and "error" in results:
                    st.error(results["error"])
                else:
                    st.session_state["results"] = results
                    st.success(f"Processing complete! Processed {len(results)} items.")
                    
            except Exception as e:
                st.error(f"An error occurred: {e}")
                
            finally:
                # Cleanup temp file? Maybe keep it for debug
                # os.remove(tmp_path)
                pass

if "results" in st.session_state:
    results = st.session_state["results"]
    
    st.header("Extraction Results")
    
    # Allow download
    json_str = json.dumps(results, indent=2)
    st.download_button("Download JSON", json_str, file_name="pricing_results.json", mime="application/json")
    
    # Display in a nice grid/list
    for item in results:
        with st.expander(f"Row {item['row_index']}: {item['description'][:50]}...", expanded=True):
            col1, col2, col3 = st.columns([1, 1, 1])
            
            with col1:
                st.markdown("**Product Image**")
                if os.path.exists(item['image_path']):
                    st.image(item['image_path'], use_container_width=True)
                else:
                    st.warning("Image file not found locally.")
                st.markdown(f"_{item['description']}_")
                    
            with col2:
                st.markdown("### Gemini 2.0 Flash")
                gemini = item.get("gemini_result", {})
                if not gemini:
                    st.warning("No result")
                elif "error" in gemini:
                    st.error(f"Error: {gemini['error']}")
                else:
                    price = gemini.get("estimated_price_usd", "N/A")
                    reasoning = gemini.get("reasoning", "No reasoning provided.")
                    
                    st.metric("Est. Price (USD)", f"${price}")
                    st.info(f"**Reasoning:** {reasoning}")

            with col3:
                st.markdown("### OpenAI GPT-4o-mini")
                openai_res = item.get("openai_result")
                
                if not openai_res:
                    st.warning("No result (API Key missing?)")
                elif "error" in openai_res:
                    st.error(f"Error: {openai_res['error']}")
                else:
                    price = openai_res.get("estimated_price_usd", "N/A")
                    reasoning = openai_res.get("reasoning", "No reasoning provided.")
                    
                    st.metric("Est. Price (USD)", f"${price}")
                    st.info(f"**Reasoning:** {reasoning}")
