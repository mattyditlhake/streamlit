import streamlit as st
import pandas as pd
from io import BytesIO

# Page configuration
st.set_page_config(
    page_title="Excel Deduplication For Enable Benefits Tool",
    page_icon="📊",
    layout="wide"
)

# Configuration
CASE_COL = "Case ID"
KEY_COLS = ["Date of Discovery Call", "Case ID", "Discovery Specialist ","Discovery Type?", "Did you connect with client?", "If you answered No above, provide reason. ",
            "Was Completed DTC Sent + How?","If you answered No above, provide reason. 2","Sponsor / Partner Discussed","If you answered No above, provide reason. 3","Med doc release form sent?",
            "If you answered No above, provide reason. 4","Med doc release form signed","If you answered No above, provide reason. 5"]

def process_excel_file(uploaded_file):
    """Process the uploaded Excel file and return statistics and processed data"""
    try:
        # Read the Excel file
        df = pd.read_excel(uploaded_file)
        
        # Define deduplication columns
        dedup_cols = [CASE_COL] + KEY_COLS
        
        # Find duplicates
        dup_mask = df.duplicated(subset=dedup_cols, keep=False)
        
        # Statistics
        total_rows = len(df)
        dup_rows = int(dup_mask.sum())
        
        # Create deduplicated dataframe
        df_dedup = df.drop_duplicates(subset=dedup_cols, keep="first")
        dedup_rows = len(df_dedup)
        removed_rows = total_rows - dedup_rows
        
        # Create deduplicated Excel file
        dedup_buffer = BytesIO()
        with pd.ExcelWriter(dedup_buffer, engine='xlsxwriter') as writer:
            df_dedup.to_excel(writer, sheet_name='Sheet1', index=False)
        dedup_buffer.seek(0)
        
        # Create original file with highlighting
        original_buffer = BytesIO()
        with pd.ExcelWriter(original_buffer, engine='xlsxwriter') as writer:
            df.to_excel(writer, sheet_name='Sheet1', index=False)
            
            workbook = writer.book
            worksheet = writer.sheets['Sheet1']
            dup_format = workbook.add_format({'bg_color': '#FFD966'})
            
            for row_idx, is_dup in enumerate(dup_mask, start=1):
                if is_dup:
                    worksheet.set_row(row_idx, cell_format=dup_format)
        
        original_buffer.seek(0)
        
        stats = {
            'total_rows': total_rows,
            'duplicate_rows': dup_rows,
            'dedup_rows': dedup_rows,
            'removed_rows': removed_rows
        }
        
        return stats, dedup_buffer, original_buffer, None
    
    except Exception as e:
        return None, None, None, str(e)

# Custom CSS for better styling
st.markdown("""
    <style>
    .main {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    }
    .stApp {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    }
    div[data-testid="stFileUploader"] {
        background-color: white;
        border-radius: 10px;
        padding: 20px;
    }
    .metric-card {
        background-color: white;
        padding: 20px;
        border-radius: 10px;
        box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1);
        text-align: center;
    }
    </style>
    """, unsafe_allow_html=True)

# Header
st.markdown("""
    <div style='background-color: white; padding: 30px; border-radius: 15px; margin-bottom: 30px; box-shadow: 0 10px 30px rgba(0,0,0,0.2);'>
        <h1 style='text-align: center; color: #333; margin-bottom: 10px;'>📊 Excel Deduplication Enable Benefit Tool</h1>
        <p style='text-align: center; color: #666; font-size: 18px;'>Upload your Excel file to remove duplicate entries</p>
    </div>
    """, unsafe_allow_html=True)

# Create columns for layout
col1, col2, col3 = st.columns([1, 2, 1])

with col2:
    # File uploader
    uploaded_file = st.file_uploader(
        "Choose an Excel file",
        type=['xlsx', 'xls'],
        help="Upload your Excel file (.xlsx or .xls format)"
    )
    
    if uploaded_file is not None:
        st.success(f"✅ File uploaded: **{uploaded_file.name}** ({uploaded_file.size / 1024:.2f} KB)")
        
        # Process button
        if st.button("🚀 Process File", type="primary", use_container_width=True):
            with st.spinner("Processing your file..."):
                stats, dedup_buffer, original_buffer, error = process_excel_file(uploaded_file)
                
                if error:
                    st.error(f"❌ Error processing file: {error}")
                else:
                    # Store results in session state
                    st.session_state['stats'] = stats
                    st.session_state['dedup_buffer'] = dedup_buffer
                    st.session_state['original_buffer'] = original_buffer
                    st.session_state['filename'] = uploaded_file.name
                    st.rerun()

# Display results if available
if 'stats' in st.session_state:
    st.markdown("<br>", unsafe_allow_html=True)
    
    # Success message
    st.markdown("""
        <div style='background-color: #d4edda; border: 2px solid #c3e6cb; padding: 20px; border-radius: 10px; margin-bottom: 20px;'>
            <h2 style='color: #155724; margin: 0;'>✅ Processing Complete!</h2>
        </div>
        """, unsafe_allow_html=True)
    
    # Statistics in cards
    col1, col2, col3, col4 = st.columns(4)
    
    stats = st.session_state['stats']
    
    with col1:
        st.markdown(f"""
            <div class='metric-card'>
                <h3 style='color: #666; font-size: 14px; margin-bottom: 10px;'>Total Rows</h3>
                <p style='color: #333; font-size: 36px; font-weight: bold; margin: 0;'>{stats['total_rows']}</p>
            </div>
            """, unsafe_allow_html=True)
    
    with col2:
        st.markdown(f"""
            <div class='metric-card'>
                <h3 style='color: #666; font-size: 14px; margin-bottom: 10px;'>Duplicate Rows</h3>
                <p style='color: #d32f2f; font-size: 36px; font-weight: bold; margin: 0;'>{stats['duplicate_rows']}</p>
            </div>
            """, unsafe_allow_html=True)
    
    with col3:
        st.markdown(f"""
            <div class='metric-card'>
                <h3 style='color: #666; font-size: 14px; margin-bottom: 10px;'>After Deduplication</h3>
                <p style='color: #388e3c; font-size: 36px; font-weight: bold; margin: 0;'>{stats['dedup_rows']}</p>
            </div>
            """, unsafe_allow_html=True)
    
    with col4:
        st.markdown(f"""
            <div class='metric-card'>
                <h3 style='color: #666; font-size: 14px; margin-bottom: 10px;'>Rows Removed</h3>
                <p style='color: #f57c00; font-size: 36px; font-weight: bold; margin: 0;'>{stats['removed_rows']}</p>
            </div>
            """, unsafe_allow_html=True)
    
    st.markdown("<br>", unsafe_allow_html=True)
    
    # Download buttons
    col1, col2 = st.columns(2)
    
    filename_base = st.session_state['filename'].rsplit('.', 1)[0]
    
    with col1:
        st.download_button(
            label="⬇️ Download Deduplicated File",
            data=st.session_state['dedup_buffer'],
            file_name=f"{filename_base}_deduped.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
    
    with col2:
        st.download_button(
            label="⬇️ Download Original with Highlights",
            data=st.session_state['original_buffer'],
            file_name=f"{filename_base}_original_highlighted.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
    
    # Reset button
    if st.button("🔄 Process Another File", use_container_width=True):
        # Clear session state
        for key in list(st.session_state.keys()):
            del st.session_state[key]
        st.rerun()

# Footer
st.markdown("<br><br>", unsafe_allow_html=True)
st.markdown("""
    <div style='background-color: rgba(255, 255, 255, 0.1); padding: 20px; border-radius: 10px; text-align: center;'>
        <p style='color: white; margin: 0;'>Built with Streamlit • Excel Deduplication Tool</p>
    </div>
    """, unsafe_allow_html=True)