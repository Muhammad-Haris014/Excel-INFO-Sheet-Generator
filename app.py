import streamlit as st
import pandas as pd
from io import BytesIO
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Excel INFO Sheet Generator",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- Custom CSS for Enterprise UI ---
st.markdown("""
<style>
    .main-header {
        font-size: 2.2rem;
        font-weight: 700;
        color: #1F4E79;
        margin-bottom: 0px;
    }
    .sub-header {
        font-size: 1.1rem;
        color: #555555;
        margin-bottom: 25px;
    }
    div[data-testid="stMetricValue"] {
        font-size: 1.8rem;
        color: #1F4E79;
    }
</style>
""", unsafe_allow_html=True)

# --- Sidebar Configuration ---
with st.sidebar:
    st.markdown("### ⚙️ Configuration")
    status_keyword = st.text_input("Status Column Keyword", value="status", help="The keyword to look for in the column header.")
    met_value = st.text_input("MET Indicator", value="PM")
    not_met_value = st.text_input("NOT MET Indicator", value="PNM")
    de_value = st.text_input("DE Indicator", value="DE")
    
    st.markdown("---")
    st.markdown("**Instructions**")
    st.markdown("""
    1. Upload your multi-sheet `.xlsx` file.
    2. Review the detected sheet configuration.
    3. Click **Generate INFO Sheet**.
    4. Download the processed Excel file.
    """)

# --- Main App ---
st.markdown('<p class="main-header">📊 Excel INFO Sheet Generator</p>', unsafe_allow_html=True)
st.markdown('<p class="sub-header">Automated data aggregation for multi-sheet patient tracking Excel files.</p>', unsafe_allow_html=True)

EXCLUDED_SHEETS = {"INFO"}

def find_status_column(df: pd.DataFrame, sheet_name: str) -> str | None:
    """Find the column that contains status values (PM/PNM/DE)."""
    for col in df.columns:
        col_str = str(col).lower()
        if status_keyword.lower() in col_str or str(sheet_name).lower() in col_str:
            return col
    # Fallback
    for col in df.columns:
        vals = df[col].astype(str).str.upper().unique()
        if any(v in vals for v in [met_value, not_met_value, de_value]):
            return col
    return None

def process_sheets(xls: pd.ExcelFile) -> list[dict]:
    results = []
    sheets = [s for s in xls.sheet_names if s.upper() not in EXCLUDED_SHEETS]
    
    progress_bar = st.progress(0)
    for idx, sheet_name in enumerate(sheets):
        try:
            df = xls.parse(sheet_name)
            if df.empty:
                continue
                
            denominator = len(df)
            status_col = find_status_column(df, sheet_name)
            
            if status_col:
                status_vals = df[status_col].astype(str).str.upper().str.strip()
                met = int((status_vals == met_value.upper()).sum())
                not_met = int((status_vals == not_met_value.upper()).sum())
                de = int((status_vals == de_value.upper()).sum())
            else:
                met = not_met = de = 0
                st.warning(f"⚠️ Sheet **{sheet_name}**: No status column found matching criteria. Counts set to 0.")
                
            results.append({
                "MEASURE": sheet_name,
                "DENOMINATOR": denominator,
                "MET": met,
                "NOT MET": not_met,
                "DE": de,
            })
        except Exception as e:
            st.error(f"Error processing sheet '{sheet_name}': {e}")
            
        progress_bar.progress((idx + 1) / len(sheets))
        
    progress_bar.empty()
    return results

def build_output_excel(original_bytes: bytes, summary_rows: list[dict]) -> bytes:
    wb = openpyxl.load_workbook(BytesIO(original_bytes))
    if "INFO" in wb.sheetnames:
        del wb["INFO"]
    ws = wb.create_sheet("INFO")
    
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    alt_fill = PatternFill("solid", fgColor="F2F6FA")
    
    border = Border(left=Side(style="thin", color="DDDDDD"),
                    right=Side(style="thin", color="DDDDDD"),
                    top=Side(style="thin", color="DDDDDD"),
                    bottom=Side(style="thin", color="DDDDDD"))
    center = Alignment(horizontal="center", vertical="center")
    
    headers = ["MEASURE", "DENOMINATOR", "MET", "NOT MET", "DE"]
    col_widths = [15, 18, 12, 14, 12]
    
    for col_idx, (header, width) in enumerate(zip(headers, col_widths), start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center
        cell.border = border
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.row_dimensions[1].height = 22
    
    for row_idx, row_data in enumerate(summary_rows, start=2):
        fill = alt_fill if row_idx % 2 == 0 else PatternFill("solid", fgColor="FFFFFF")
        for col_idx, key in enumerate(headers, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=row_data[key])
            cell.alignment = center
            cell.border = border
            cell.fill = fill
            
    wb.move_sheet("INFO", offset=-(len(wb.sheetnames) - 1))
    out = BytesIO()
    wb.save(out)
    return out.getvalue()

col1, col2 = st.columns([1, 2], gap="large")

with col1:
    st.markdown("### 📥 Upload Data")
    uploaded_file = st.file_uploader("Upload Excel File (.xlsx)", type=["xlsx"])
    
with col2:
    if uploaded_file:
        try:
            raw_bytes = uploaded_file.read()
            xls = pd.ExcelFile(BytesIO(raw_bytes))
            sheet_names = [s for s in xls.sheet_names if s.upper() not in EXCLUDED_SHEETS]
            
            st.success(f"✅ Successfully loaded **{uploaded_file.name}** with **{len(sheet_names)}** sheets.")
            
            with st.expander("🔍 Preview Raw Sheets", expanded=False):
                st.info("Showing up to 10 rows per sheet. Data types safely cast to string to prevent rendering errors.")
                for sheet in sheet_names:
                    st.markdown(f"**Sheet: `{sheet}`**")
                    try:
                        df_preview = xls.parse(sheet, nrows=10)
                        # Fix for PyArrow ArrowInvalid Mixed Type Serialization Error
                        df_safe = df_preview.astype(str)
                        # Remove use_container_width warning and allow natural size
                        st.dataframe(df_safe, use_container_width=True, hide_index=True)
                    except Exception as e:
                        st.error(f"Could not preview sheet '{sheet}': {e}")
                        
            st.markdown("---")
            st.markdown("### ⚙️ Action")
            if st.button("⚡ Generate INFO Sheet", type="primary", use_container_width=True):
                with st.spinner("Analyzing and aggregating sheets..."):
                    summary = process_sheets(xls)
                    
                if summary:
                    df_summary = pd.DataFrame(summary)
                    
                    # Metrics
                    total_den = df_summary["DENOMINATOR"].sum()
                    total_met = df_summary["MET"].sum()
                    total_nmet = df_summary["NOT MET"].sum()
                    total_de = df_summary["DE"].sum()
                    
                    st.markdown("### 📈 Aggregation Summary")
                    m1, m2, m3, m4 = st.columns(4)
                    m1.metric("Sheets Processed", len(summary))
                    m2.metric("Total Records", total_den)
                    m3.metric("Total PM", total_met)
                    m4.metric("Total PNM", total_nmet)
                    
                    st.markdown("### 📋 INFO Sheet Preview")
                    st.dataframe(df_summary, use_container_width=True, hide_index=True)
                    
                    try:
                        output_bytes = build_output_excel(raw_bytes, summary)
                        st.download_button(
                            label="📥 Download Excel containing INFO Sheet",
                            data=output_bytes,
                            file_name=f"{uploaded_file.name.replace('.xlsx', '')}_with_INFO.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            type="primary",
                            use_container_width=True
                        )
                    except Exception as e:
                        st.error(f"Error generating the final Excel file: {e}")
                else:
                    st.warning("⚠️ No valid data found in the sheets to summarize.")
        except ValueError as ve:
            st.error(f"Invalid Excel file or format issues: {ve}")
        except Exception as e:
            st.error(f"An unexpected error occurred: {e}")
    else:
        st.info("👈 Please upload an Excel file from the left panel to begin.")