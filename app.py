import streamlit as st
import pandas as pd
import re
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from io import BytesIO

# ============================================================
# PAGE CONFIGURATION
# ============================================================
st.set_page_config(page_title="Keyword-Tagging Engine", layout="centered")

st.title("Keyword-Tagging Engine")
st.subheader("Created by Jack Kozmetsky")

# ============================================================
# HELPER FUNCTIONS
# ============================================================

def clean_text(text):
    """
    Cleans text by:
    1. Converting to lowercase (case-insensitive)
    2. Removing all special characters and punctuation (keeps only letters, numbers, spaces)
    3. Replacing hyphens with spaces (so hyphenated words become separate words)
    4. Collapsing multiple spaces into single spaces
    5. Stripping leading/trailing whitespace
    """
    if text is None:
        return ""
    text = str(text).lower()
    text = text.replace("-", " ")
    text = re.sub(r'[^a-z0-9\s]', '', text)
    text = re.sub(r'\s+', ' ', text)
    return text.strip()


def clean_keyword(keyword):
    """
    Cleans a keyword/phrase using the same rules as clean_text.
    """
    return clean_text(keyword)


def find_exact_matches(cleaned_cell_text, cleaned_keywords):
    """
    Finds exact word/phrase matches in the cleaned cell text.
    Uses word boundaries to prevent partial matches.
    """
    matched_keywords = set()
    keyword_counts = {}
    
    for original_keyword, cleaned_keyword in cleaned_keywords:
        if not cleaned_keyword:
            continue
        pattern = r'\b' + re.escape(cleaned_keyword) + r'\b'
        matches = re.findall(pattern, cleaned_cell_text)
        count = len(matches)
        if count > 0:
            matched_keywords.add(original_keyword)
            keyword_counts[original_keyword] = keyword_counts.get(original_keyword, 0) + count
    
    return matched_keywords, keyword_counts


# ============================================================
# FILE UPLOAD SECTION
# ============================================================

st.markdown("---")
st.markdown("""
**Upload an .XLSX File you would like to run through the Keyword Tagging Engine.**

NOTE: Keyword Tagging Engine can only be run on an .XLSX File.

⚠️ **WARNING:** Streamlit supports file uploads up to **200 MB**. If your file exceeds this limit, 
you will need to split it into smaller files before uploading.
""")

uploaded_file = st.file_uploader("Choose an .XLSX file", type=["xlsx"])

# ============================================================
# MAIN APPLICATION LOGIC
# ============================================================

if uploaded_file is not None:
    try:
        workbook = load_workbook(filename=BytesIO(uploaded_file.getvalue()), data_only=True)
        sheet_names = workbook.sheetnames
    except Exception as e:
        st.error(f"Error loading file: {e}")
        st.stop()
    
    st.success("File uploaded successfully!")
    
    # ----------------------------------------------------------
    # USER INPUT 1: Select Sheet
    # ----------------------------------------------------------
    st.markdown("---")
    st.markdown("**Please select the Sheet you would like the Keyword Tagging Engine to conduct the analysis.**")
    
    selectable_sheets = [s for s in sheet_names if s != "Tagging Data"]
    
    if not selectable_sheets:
        st.error("No sheets available for analysis (excluding 'Tagging Data').")
        st.stop()
    
    selected_sheet = st.selectbox("Select Sheet", selectable_sheets)
    
    # ----------------------------------------------------------
    # USER INPUT 2: Select Column Header Name
    # ----------------------------------------------------------
    st.markdown("---")
    st.markdown("**Please select the Column you would like the Keyword Tagging Engine to conduct the analysis.**")
    
    try:
        sheet = workbook[selected_sheet]
        
        # Get all headers from row 1
        headers_in_sheet = []
        for col in range(1, sheet.max_column + 1):
            header_value = sheet.cell(row=1, column=col).value
            if header_value is not None and str(header_value).strip():
                headers_in_sheet.append(str(header_value))
        
        if not headers_in_sheet:
            st.error("No headers found in row 1 of the selected sheet.")
            st.stop()
        
    except Exception as e:
        st.error(f"Error reading sheet: {e}")
        st.stop()
    
    selected_header = st.selectbox("Select Column Header", headers_in_sheet)
    
    # ----------------------------------------------------------
    # VERIFY "Tagging Data" SHEET EXISTS
    # ----------------------------------------------------------
    st.markdown("---")
    
    if "Tagging Data" in sheet_names:
        st.success("✅ **Tagging Data Found:** Ready to Analyze.")
        tagging_data_found = True
    else:
        st.error("❌ **Tagging Data NOT Found:** Please ensure the keywords and phrases are uploaded to your .XLSX file before running the Keyword-Tagging Engine.")
        tagging_data_found = False
    
    # ----------------------------------------------------------
    # RUN BUTTON
    # ----------------------------------------------------------
    if tagging_data_found and selected_sheet and selected_header:
        st.markdown("---")
        
        if st.button("🚀 Run Keyword-Tagging Engine"):
            
            progress_bar = st.progress(0)
            status_text = st.empty()
            
            try:
                # STEP 1: Load and validate data
                status_text.text("Step 1/6: Loading and validating data...")
                progress_bar.progress(5)
                
                workbook = load_workbook(filename=BytesIO(uploaded_file.getvalue()))
                sheet = workbook[selected_sheet]
                tagging_sheet = workbook["Tagging Data"]
                
                # Find the column index based on header match
                target_col_index = None
                for col in range(1, sheet.max_column + 1):
                    if str(sheet.cell(row=1, column=col).value) == selected_header:
                        target_col_index = col
                        break
                
                if target_col_index is None:
                    st.error(f"Column header '{selected_header}' not found in sheet '{selected_sheet}'.")
                    st.stop()
                
                progress_bar.progress(10)
                
                # STEP 2: Read keywords from Tagging Data
                status_text.text("Step 2/6: Reading keywords from Tagging Data sheet...")
                
                keywords_list = []
                for row in range(2, tagging_sheet.max_row + 1):
                    keyword_value = tagging_sheet.cell(row=row, column=1).value
                    if keyword_value is not None and str(keyword_value).strip():
                        original = str(keyword_value).strip()
                        cleaned = clean_keyword(original)
                        keywords_list.append((original, cleaned))
                
                if not keywords_list:
                    st.error("No keywords found in 'Tagging Data' sheet (Column A, starting row 2).")
                    st.stop()
                
                progress_bar.progress(20)
                
                # STEP 3: Insert "Cleaned Text" column
                status_text.text("Step 3/6: Creating 'Cleaned Text' column...")
                
                cleaned_col_index = target_col_index + 1
                sheet.insert_cols(cleaned_col_index)
                sheet.cell(row=1, column=cleaned_col_index).value = "Cleaned Text"
                
                max_row = sheet.max_row
                for row in range(2, max_row + 1):
                    original_value = sheet.cell(row=row, column=target_col_index).value
                    cleaned_value = clean_text(original_value)
                    sheet.cell(row=row, column=cleaned_col_index).value = cleaned_value
                
                progress_bar.progress(30)
                
                # STEP 4: Insert "Tagged Data" column
                status_text.text("Step 4/6: Creating 'Tagged Data' column...")
                
                tagged_col_index = cleaned_col_index + 1
                sheet.insert_cols(tagged_col_index)
                sheet.cell(row=1, column=tagged_col_index).value = "Tagged Data"
                
                progress_bar.progress(40)
                
                # STEP 5: Analyze and tag
                status_text.text("Step 5/6: Analyzing text and identifying keywords...")
                
                total_keyword_counts = {original: 0 for original, cleaned in keywords_list}
                
                total_rows = max_row - 1
                for i, row in enumerate(range(2, max_row + 1)):
                    cleaned_cell_text = sheet.cell(row=row, column=cleaned_col_index).value or ""
                    
                    matched_keywords, keyword_counts = find_exact_matches(cleaned_cell_text, keywords_list)
                    
                    if matched_keywords:
                        tagged_value = " / ".join(sorted(matched_keywords))
                        sheet.cell(row=row, column=tagged_col_index).value = tagged_value
                    
                    for kw, count in keyword_counts.items():
                        total_keyword_counts[kw] += count
                    
                    if total_rows > 0:
                        row_progress = 40 + int((i / total_rows) * 40)
                        progress_bar.progress(min(row_progress, 80))
                
                progress_bar.progress(80)
                
                # STEP 6: Write frequency counts to Tagging Data sheet
                status_text.text("Step 6/6: Writing occurrence counts to Tagging Data sheet...")
                
                tagging_sheet.cell(row=1, column=2).value = "# of Occurrences"
                
                for row in range(2, tagging_sheet.max_row + 1):
                    keyword_value = tagging_sheet.cell(row=row, column=1).value
                    if keyword_value is not None:
                        original_keyword = str(keyword_value).strip()
                        count = total_keyword_counts.get(original_keyword, 0)
                        tagging_sheet.cell(row=row, column=2).value = count
                
                progress_bar.progress(100)
                status_text.text("Complete!")
                
                # Save and provide download
                output_buffer = BytesIO()
                workbook.save(output_buffer)
                output_buffer.seek(0)
                
                original_filename = uploaded_file.name
                output_filename = f"TAGGED-{original_filename}"
                
                st.markdown("---")
                st.success("✅ **Keyword-Tagging Engine Complete.** Access your file below:")
                
                st.download_button(
                    label=f"📥 Download {output_filename}",
                    data=output_buffer,
                    file_name=output_filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                
            except Exception as e:
                st.error(f"An error occurred during processing: {e}")
                progress_bar.progress(0)
                status_text.text("Error occurred.")
