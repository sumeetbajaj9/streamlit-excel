import streamlit as st
import json
import re
import pandas as pd
from pathlib import Path
import tempfile
import os
import zipfile
from io import BytesIO
import base64

# Page configuration
st.set_page_config(
    page_title="JSON to Excel Converter",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for better styling
st.markdown("""
<style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #1f77b4;
        text-align: center;
        margin-bottom: 2rem;
    }
    .sub-header {
        font-size: 1.2rem;
        color: #666;
        text-align: center;
        margin-bottom: 2rem;
    }
    .success-box {
        background-color: #d4edda;
        border: 1px solid #c3e6cb;
        border-radius: 5px;
        padding: 1rem;
        margin: 1rem 0;
    }
    .error-box {
        background-color: #f8d7da;
        border: 1px solid #f5c6cb;
        border-radius: 5px;
        padding: 1rem;
        margin: 1rem 0;
    }
    .info-box {
        background-color: #d1ecf1;
        border: 1px solid #bee5eb;
        border-radius: 5px;
        padding: 1rem;
        margin: 1rem 0;
    }
</style>
""", unsafe_allow_html=True)

def booleans_to_text(df: pd.DataFrame) -> pd.DataFrame:
    """Convert boolean-like columns to 'TRUE'/'FALSE' strings so FALSE is visually obvious."""
    if df is None or df.empty:
        return df
    out = df.copy()
    for col in out.columns:
        # Pure boolean dtype
        if out[col].dtype == bool:
            out[col] = out[col].map(lambda x: "TRUE" if x else "FALSE")
            continue
        # Object columns that contain literal True/False values mixed with other stuff
        if out[col].dtype == object and out[col].isin([True, False]).any():
            out[col] = out[col].map(lambda x: "TRUE" if x is True else ("FALSE" if x is False else x))
    return out

def autosize_and_filter(writer, sheet_name: str, df: pd.DataFrame):
    """Autosize columns (up to 80 chars) and add an autofilter on the header row."""
    ws = writer.sheets[sheet_name]
    if df is not None and not df.empty:
        for i, col in enumerate(df.columns):
            values = df[col].astype(str).head(1000)
            max_len = max([len(str(col))] + [len(v) for v in values]) if not values.empty else len(col)
            ws.set_column(i, i, min(max_len + 2, 80))
        ws.autofilter(0, 0, max(0, len(df)), max(0, len(df.columns) - 1))

def build_frames_from_json(data: dict) -> dict:
    """Create all DataFrames (sheet -> DataFrame) from the JSON structure you described."""
    frames = {}

    # 1) Summary (key/value)
    summary_rows = []

    def add_dict(prefix, d):
        if isinstance(d, dict):
            for k, v in d.items():
                summary_rows.append((f"{prefix}.{k}", v))

    add_dict("tenant", data.get("tenant", {}))
    add_dict("latestBatch", data.get("latestBatch", {}))
    add_dict("lastSuccessfullBatch", data.get("lastSuccessfullBatch", {}))
    add_dict("currentBulkRosterStats", data.get("currentBulkRosterStats", {}))
    add_dict("activeUsers", data.get("activeUsers", {}))

    for field in [
        "successfullUsersCount", "duplicateSPRecordsCount", "idsDeactivationsCount",
        "hcp1DeactivationsCount", "hcp2DeactivationsCount", "hcp1MissingUsersCount",
        "inconsistantUsersCount", "newLookupCount", "newIdsEntriesCount", "hcp2BadUserIdsCount"
    ]:
        summary_rows.append((field, data.get(field)))
    frames["Summary"] = pd.DataFrame(summary_rows, columns=["metric", "value"])

    # 2) Duplicate SP Records (explode nested users)
    dup_rows = []
    for rec in data.get("duplicateSPRecords", []):
        username = rec.get("username")
        for u in rec.get("users", []):
            row = {"username": username}
            if isinstance(u, dict):
                row.update(u)
            dup_rows.append(row)
    frames["DuplicateSP"] = pd.DataFrame(dup_rows)

    # 3) HCP2 Deactivations
    frames["HCP2_Deactivations"] = pd.DataFrame(data.get("hcp2Deactivations", []))

    # 4) HCP1 Missing Users
    frames["HCP1_Missing"] = pd.DataFrame(data.get("hcp1MissingUsers", []))

    # 5) Inconsistent Users
    inc_rows = []
    for rec in data.get("inconsistantUsers", []):
        base = {
            "username": rec.get("username"),
            "deactivateIds": rec.get("deactivateIds"),
            "deactivateHcp2": rec.get("deactivateHcp2"),
            "deactivateHcp1": rec.get("deactivateHcp1"),
        }
        hcp2 = rec.get("hcp2", {})
        hcp2_prefixed = {f"hcp2.{k}": v for k, v in hcp2.items()} if isinstance(hcp2, dict) else {}

        stg_list = rec.get("stagingDb", [])
        if stg_list:
            for stg in stg_list:
                row = dict(base)
                row.update(hcp2_prefixed)
                row.update({f"stagingDb.{k}": v for k, v in (stg.items() if isinstance(stg, dict) else [])})
                inc_rows.append(row)
        else:
            row = dict(base)
            row.update(hcp2_prefixed)
            inc_rows.append(row)
    frames["InconsistentUsers"] = pd.DataFrame(inc_rows)

    # 6) New Lookups
    frames["NewLookups"] = pd.DataFrame(data.get("newLookups", []))

    # 7) Optional/empty sections
    frames["IDS_Deactivations"] = pd.DataFrame(data.get("idsDeactivations", []))
    frames["HCP1_Deactivations"] = pd.DataFrame(data.get("hcp1Deactivations", []))
    frames["HCP2_BadUserIds"] = pd.DataFrame(data.get("hcp2BadUserIds", []))

    return frames

def json_to_excel(data: dict, booleans_as_text: bool = True):
    """Convert JSON data to Excel bytes."""
    frames = build_frames_from_json(data)
    
    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        for sheet, df in frames.items():
            out_df = booleans_to_text(df) if booleans_as_text else df
            sname = sheet[:31]  # Excel sheet name limit
            out_df.to_excel(writer, sheet_name=sname, index=False)
            autosize_and_filter(writer, sname, out_df)
    
    output.seek(0)
    return output

def excel_name_for_json(filename: str) -> str:
    """
    Prefer 'Rostering_Report_<8digits>.xlsx' if an 8-digit block exists in the filename,
    else '<stem>.xlsx'.
    """
    m = re.search(r"(\d{8})", filename)
    if m:
        val = m.group(1)
        return f"Rostering_Report_{val}.xlsx"
    return f"{Path(filename).stem}.xlsx"

def create_download_link(data, filename, text):
    """Create a download link for the file."""
    b64 = base64.b64encode(data).decode()
    href = f'<a href="data:application/octet-stream;base64,{b64}" download="{filename}">{text}</a>'
    return href

def main():
    # Header
    st.markdown('<h1 class="main-header">📊 JSON to Excel Converter</h1>', unsafe_allow_html=True)
    st.markdown('<p class="sub-header">Convert your JSON reports to formatted Excel workbooks</p>', unsafe_allow_html=True)
    
    # Sidebar configuration
    st.sidebar.header("⚙️ Configuration")
    
    booleans_as_text = st.sidebar.checkbox(
        "Convert booleans to text (TRUE/FALSE)", 
        value=True,
        help="If checked, boolean values will be converted to 'TRUE'/'FALSE' text for better visibility"
    )
    
    st.sidebar.markdown("---")
    st.sidebar.markdown("### 📋 About")
    st.sidebar.markdown("""
    This tool converts JSON roster reports to Excel format with multiple sheets:
    
    - **Summary**: Key metrics and statistics
    - **DuplicateSP**: Duplicate service provider records
    - **HCP2_Deactivations**: HCP2 deactivation records
    - **HCP1_Missing**: Missing HCP1 users
    - **InconsistentUsers**: Users with inconsistencies
    - **NewLookups**: New lookup records
    - **IDS_Deactivations**: IDS deactivation records
    - **HCP1_Deactivations**: HCP1 deactivation records
    - **HCP2_BadUserIds**: HCP2 bad user IDs
    """)
    
    # Main content
    col1, col2 = st.columns([2, 1])
    
    with col1:
        st.header("📁 Upload JSON Files")
        
        uploaded_files = st.file_uploader(
            "Choose JSON files to convert",
            type=['json'],
            accept_multiple_files=True,
            help="Select one or more JSON files to convert to Excel format"
        )
        
        if uploaded_files:
            st.success(f"📎 {len(uploaded_files)} file(s) uploaded successfully!")
            
            # Show file details
            with st.expander("📋 File Details", expanded=True):
                for i, file in enumerate(uploaded_files):
                    st.write(f"**{i+1}.** {file.name} ({file.size:,} bytes)")
            
            # Convert button
            if st.button("🔄 Convert to Excel", type="primary", use_container_width=True):
                with st.spinner("Converting files..."):
                    converted_files = []
                    errors = []
                    
                    progress_bar = st.progress(0)
                    status_text = st.empty()
                    
                    for i, file in enumerate(uploaded_files):
                        status_text.text(f"Processing {file.name}...")
                        
                        try:
                            # Load JSON data
                            data = json.load(file)
                            
                            # Convert to Excel
                            excel_bytes = json_to_excel(data, booleans_as_text)
                            
                            # Generate filename
                            excel_filename = excel_name_for_json(file.name)
                            
                            converted_files.append({
                                'filename': excel_filename,
                                'data': excel_bytes.getvalue()
                            })
                            
                        except Exception as e:
                            errors.append(f"{file.name}: {str(e)}")
                        
                        progress_bar.progress((i + 1) / len(uploaded_files))
                    
                    status_text.text("Conversion completed!")
                    
                    # Show results
                    if converted_files:
                        st.success(f"✅ Successfully converted {len(converted_files)} file(s)")
                        
                        # Download options
                        if len(converted_files) == 1:
                            # Single file download
                            file_info = converted_files[0]
                            st.download_button(
                                label=f"📥 Download {file_info['filename']}",
                                data=file_info['data'],
                                file_name=file_info['filename'],
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                use_container_width=True
                            )
                        else:
                            # Multiple files - create zip
                            zip_buffer = BytesIO()
                            with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
                                for file_info in converted_files:
                                    zip_file.writestr(file_info['filename'], file_info['data'])
                            
                            zip_buffer.seek(0)
                            st.download_button(
                                label="📦 Download All Files (ZIP)",
                                data=zip_buffer.getvalue(),
                                file_name="converted_excel_files.zip",
                                mime="application/zip",
                                use_container_width=True
                            )
                            
                            # Individual file downloads
                            st.markdown("### 📥 Individual Files")
                            for file_info in converted_files:
                                st.download_button(
                                    label=f"📄 {file_info['filename']}",
                                    data=file_info['data'],
                                    file_name=file_info['filename'],
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                                )
                    
                    if errors:
                        st.error("❌ Conversion errors:")
                        for error in errors:
                            st.write(f"• {error}")
    
    with col2:
        st.header("📊 Preview")
        
        if uploaded_files:
            # Show preview of first file
            preview_file = uploaded_files[0]
            try:
                preview_data = json.load(preview_file)
                
                # Show summary stats
                st.subheader("📈 Summary Statistics")
                
                # Extract key metrics
                metrics = {
                    "Successful Users": preview_data.get("successfullUsersCount", 0),
                    "Duplicate SP Records": preview_data.get("duplicateSPRecordsCount", 0),
                    "IDS Deactivations": preview_data.get("idsDeactivationsCount", 0),
                    "HCP1 Deactivations": preview_data.get("hcp1DeactivationsCount", 0),
                    "HCP2 Deactivations": preview_data.get("hcp2DeactivationsCount", 0),
                    "HCP1 Missing Users": preview_data.get("hcp1MissingUsersCount", 0),
                    "Inconsistent Users": preview_data.get("inconsistantUsersCount", 0),
                    "New Lookups": preview_data.get("newLookupCount", 0),
                    "New IDS Entries": preview_data.get("newIdsEntriesCount", 0),
                    "HCP2 Bad User IDs": preview_data.get("hcp2BadUserIdsCount", 0)
                }
                
                for metric, value in metrics.items():
                    st.metric(metric, value)
                
                # Show data structure info
                st.subheader("📋 Data Structure")
                frames = build_frames_from_json(preview_data)
                for sheet_name, df in frames.items():
                    if not df.empty:
                        st.write(f"**{sheet_name}**: {len(df)} rows, {len(df.columns)} columns")
                    else:
                        st.write(f"**{sheet_name}**: Empty")
                
            except Exception as e:
                st.error(f"Error previewing file: {str(e)}")
        else:
            st.info("👆 Upload a JSON file to see preview")
    
    # Footer
    st.markdown("---")
    st.markdown("""
    <div style="text-align: center; color: #666; font-size: 0.9rem;">
        Built with ❤️ using Streamlit | JSON to Excel Converter
    </div>
    """, unsafe_allow_html=True)

if __name__ == "__main__":
    main() 