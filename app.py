import streamlit as st
import re
from openpyxl import load_workbook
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
    """Cleans text for matching."""
    if text is None:
        return ""
    text = str(text).lower()
    text = text.replace("-", " ")
    text = re.sub(r'[^a-z0-9\s]', '', text)
    text = re.sub(r'\s+', ' ', text)
    return text.strip()


def build_keyword_patterns(keywords_raw):
    """
    Pre-compile regex patterns for all keywords.
    Returns list of tuples: (original_keyword, compiled_pattern)
    """
    patterns = []
    for kw in keywords_raw:
        if kw is None:
            continue
        original = str(kw).strip()
        if not original:
            continue
        cleaned = clean_text(original)
        if cleaned:
            pattern = re.compile(r'\b' + re.escape(cleaned) + r'\b')
            patterns.append((original, pattern))
    return patterns


def find_matches(cleaned_text, keyword_patterns):
    """Find all keyword matches using pre-compiled patterns."""
    matched = set()
    counts = {}
    
    for original, pattern in keyword_patterns:
        found = pattern.findall(cleaned_text)
        if found:
            matched.add(original)
            counts[original] = len(found)
    
    return matched, counts


@st.cache_data
def get_sheet_info(file_bytes):
    """Get sheet names and headers (cached)."""
    workbook = load_workbook(filename=BytesIO(file_bytes), read_only=True, data_only=True)
    
    sheet_names = workbook.sheetnames
    selectable_sheets = [s for s in sheet_names if s != "Tagging Data"]
    has_tagging_data = "Tagging Data" in sheet_names
    
    # Get headers for each sheet
    sheet_headers = {}
    for name in selectable_sheets:
        ws = workbook[name]
        headers = []
        # Read only first row
        for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
            for val in row:
                if val is not None and str(val).strip():
                    headers.append(str(val))
            break  # Only need first row
        sheet_headers[name] = headers
    
    workbook.close()
    return sheet_names, selectable_sheets, has_tagging_data, sheet_headers


def process_file(file_bytes, selected_sheet, selected_header, progress_callback=None):
    """Process the file and return output buffer."""
    
    # Load workbook for editing (not read_only)
    workbook = load_workbook(filename=BytesIO(file_bytes))
    sheet = workbook[selected_sheet]
    tagging_sheet = workbook["Tagging Data"]
    
    # Find target column
    target_col = None
    for col in range(1, sheet.max_column + 1):
        val = sheet.cell(row=1, column=col).value
        if val is not None and str(val) == selected_header:
            target_col = col
            break
    
    if target_col is None:
        workbook.close()
        return None, f"Column '{selected_header}' not found."
    
    # Read and compile keywords
    keywords_raw = []
    for row in range(2, tagging_sheet.max_row + 1):
        val = tagging_sheet.cell(row=row, column=1).value
        if val is not None:
            keywords_raw.append(val)
    
    if not keywords_raw:
        workbook.close()
        return None, "No keywords found in Tagging Data (Column A, row 2+)."
    
    keyword_patterns = build_keyword_patterns(keywords_raw)
    
    if not keyword_patterns:
        workbook.close()
        return None, "No valid keywords found after cleaning."
    
    # Insert two new columns after target
    cleaned_col = target_col + 1
    tagged_col = target_col + 2
    sheet.insert_cols(cleaned_col, amount=2)
    
    sheet.cell(row=1, column=cleaned_col).value = "Cleaned Text"
    sheet.cell(row=1, column=tagged_col).value = "Tagged Data"
    
    # Initialize counts
    total_counts = {orig: 0 for orig, _ in keyword_patterns}
    
    # Process rows
    max_row = sheet.max_row
    total_rows = max_row - 1
    
    for i, row in enumerate(range(2, max_row + 1)):
        # Clean text
        raw_val = sheet.cell(row=row, column=target_col).value
        cleaned = clean_text(raw_val)
        sheet.cell(row=row, column=cleaned_col).value = cleaned
        
        # Find matches
        matched, counts = find_matches(cleaned, keyword_patterns)
        
        # Write tagged data
        if matched:
            sheet.cell(row=row, column=tagged_col).value = " / ".join(sorted(matched))
        
        # Accumulate counts
        for kw, cnt in counts.items():
            total_counts[kw] += cnt
        
        # Progress update every 500 rows
        if progress_callback and i % 500 == 0:
            progress_callback(i / total_rows)
    
    # Write occurrence counts to Tagging Data
    tagging_sheet.cell(row=1, column=2).value = "# of Occurrences"
    for row in range(2, tagging_sheet.max_row + 1):
        kw_val = tagging_sheet.cell(row=row, column=1).value
        if kw_val is not None:
            kw_str = str(kw_val).strip()
            tagging_sheet.cell(row=row, column=2).value = total_counts.get(kw_str, 0)
    
    # Save
    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    workbook.close()
    
    return output, None


# ============================================================
# FILE UPLOAD
# ============================================================

st.markdown("---")
st.markdown("**Upload an .XLSX file (max 200 MB)**")

uploaded_file = st.file_uploader("Choose file", type=["xlsx"], label_visibility="collapsed")

# ============================================================
# MAIN LOGIC
# ============================================================

if uploaded_file is not None:
    
    try:
        file_bytes = uploaded_file.getvalue()
        sheet_names, selectable_sheets, has_tagging_data, sheet_headers = get_sheet_info(file_bytes)
    except Exception as e:
        st.error(f"Error loading file: {e}")
        st.stop()
    
    st.success("File uploaded!")
    
    if not selectable_sheets:
        st.error("No sheets available (excluding 'Tagging Data').")
        st.stop()
    
    # Sheet selection
    st.markdown("---")
    st.markdown("**Select Sheet:**")
    selected_sheet = st.selectbox("Sheet", selectable_sheets, label_visibility="collapsed")
    
    # Column selection
    st.markdown("---")
    st.markdown("**Select Column:**")
    headers = sheet_headers.get(selected_sheet, [])
    
    if not headers:
        st.error("No headers found in row 1.")
        st.stop()
    
    selected_header = st.selectbox("Column", headers, label_visibility="collapsed")
    
    # Tagging Data check
    st.markdown("---")
    if has_tagging_data:
        st.success("✅ Tagging Data found. Ready.")
    else:
        st.error("❌ 'Tagging Data' sheet not found.")
        st.stop()
    
    # Run
    st.markdown("---")
    if st.button("🚀 Run Keyword-Tagging Engine"):
        
        progress_bar = st.progress(0)
        status = st.empty()
        status.text("Processing ~14,000 rows...")
        
        def update_progress(pct):
            progress_bar.progress(min(pct, 1.0))
        
        try:
            result, error = process_file(file_bytes, selected_sheet, selected_header, update_progress)
            
            if error:
                st.error(error)
            else:
                progress_bar.progress(1.0)
                status.text("Done!")
                
                st.success("✅ Complete!")
                st.download_button(
                    label=f"📥 Download TAGGED-{uploaded_file.name}",
                    data=result,
                    file_name=f"TAGGED-{uploaded_file.name}",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
        except Exception as e:
            st.error(f"Processing error: {e}")
