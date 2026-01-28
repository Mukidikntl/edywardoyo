import streamlit as st
import pandas as pd
import zipfile
import os
import io
import base64
from io import BytesIO
import xlsxwriter
import openpyxl
from datetime import datetime
from openpyxl.styles import PatternFill, Border, Side, Alignment, Font, numbers
from openpyxl.utils import get_column_letter
import re
from openpyxl import Workbook
from PIL import Image
import base64

# ==================== KONFIGURASI APLIKASI ====================
st.set_page_config(
    page_title="Excel Toolkit Pro",
    page_icon="🚀",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ==================== CSS CUSTOM ====================
st.markdown("""
<style>
    /* Background utama */
    .stApp {
        background-color: #f5f5f5 !important;
    }
    
    /* Main Container */
    .main-header {
        background: linear-gradient(135deg, #e0e0e0 0%, #bdbdbd 100%);
        padding: 2rem;
        border-radius: 15px;
        color: #000000 !important;
        text-align: center;
        margin-bottom: 2rem;
        box-shadow: 0 10px 30px rgba(0,0,0,0.1);
        position: relative;
        border: 1px solid #b0b0b0;
    }
    
    .main-header h1, .main-header p {
        color: #000000 !important;
    }
    
    .license-badge {
        position: absolute;
        top: 15px;
        right: 15px;
        background: #ffffff;
        color: #333 !important;
        padding: 8px 15px;
        border-radius: 20px;
        font-weight: bold;
        font-size: 0.9rem;
        box-shadow: 0 4px 8px rgba(0,0,0,0.1);
        border: 2px solid #cccccc;
    }
    
    .license-badge span {
        color: #333 !important;
        font-weight: bold;
    }
    
    .feature-card {
        background: #ffffff;
        padding: 1.5rem;
        border-radius: 12px;
        box-shadow: 0 4px 12px rgba(0,0,0,0.08);
        height: 100%;
        transition: transform 0.3s ease;
        border-left: 5px solid #616161;
        text-align: center;
        color: #000000 !important;
    }
    
    .feature-card:hover {
        transform: translateY(-5px);
        box-shadow: 0 8px 20px rgba(0,0,0,0.12);
    }
    
    .feature-card h3, .feature-card p, .feature-card small {
        color: #000000 !important;
    }
    
    .feature-icon {
        font-size: 2.5rem;
        margin-bottom: 1rem;
        color: #424242;
    }
    
    .icon-img {
        width: 80px;
        height: 80px;
        margin: 0 auto 1rem;
        border-radius: 50%;
        background: linear-gradient(135deg, #9e9e9e 0%, #757575 100%);
        display: flex;
        align-items: center;
        justify-content: center;
        color: #000000;
        font-size: 2rem;
    }
    
    .stTabs [data-baseweb="tab-list"] {
        gap: 2px;
        background-color: #eeeeee;
        padding: 5px;
        border-radius: 10px;
    }
    
    .stTabs [data-baseweb="tab"] {
        height: 50px;
        white-space: pre-wrap;
        background-color: #ffffff;
        border-radius: 8px;
        gap: 1px;
        padding: 10px 16px;
        color: #000000 !important;
    }
    
    .stTabs [aria-selected="true"] {
        background-color: #757575 !important;
        color: #ffffff !important;
    }
    
    /* Menu Navigation */
    .menu-item {
        display: flex;
        align-items: center;
        padding: 12px 15px;
        margin: 8px 0;
        border-radius: 10px;
        cursor: pointer;
        transition: all 0.3s ease;
        background: #ffffff;
        border-left: 4px solid transparent;
        color: #000000 !important;
    }
    
    .menu-item:hover {
        background: linear-gradient(90deg, #e0e0e0, #f5f5f5);
        border-left: 4px solid #616161;
        transform: translateX(5px);
    }
    
    .menu-item.active {
        background: linear-gradient(90deg, #757575, #616161);
        color: #ffffff !important;
        border-left: 4px solid #424242;
    }
    
    .menu-icon {
        font-size: 1.5rem;
        margin-right: 12px;
        width: 40px;
        text-align: center;
    }
    
    /* Download Button */
    .download-btn {
        background: linear-gradient(45deg, #616161, #424242) !important;
        color: #ffffff !important;
        font-weight: bold !important;
        font-size: 16px !important;
        padding: 12px 24px !important;
        border-radius: 8px !important;
        border: none !important;
        transition: all 0.3s ease !important;
        width: 100%;
    }
    
    .download-btn:hover {
        transform: scale(1.05);
        box-shadow: 0 5px 15px rgba(66, 66, 66, 0.4) !important;
    }
    
    .back-btn {
        background: linear-gradient(45deg, #757575, #616161) !important;
        color: #ffffff !important;
        font-weight: bold !important;
        padding: 10px 20px !important;
        border-radius: 8px !important;
        margin-top: 20px !important;
    }
    
    /* Progress Bar */
    .stProgress > div > div > div > div {
        background: linear-gradient(90deg, #757575, #616161);
    }
    
    /* Metrics */
    .metric-card {
        background: linear-gradient(135deg, #eeeeee 0%, #e0e0e0 100%);
        padding: 1rem;
        border-radius: 10px;
        text-align: center;
        border: 2px solid #bdbdbd;
        color: #000000 !important;
    }
    
    .metric-card h4, .metric-card p {
        color: #000000 !important;
    }
    
    .gold-text {
        background: linear-gradient(45deg, #616161, #424242);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        background-clip: text;
        font-weight: bold;
        text-shadow: 1px 1px 2px rgba(0,0,0,0.1);
    }
    
    /* File Upload Area */
    .upload-area {
        border: 3px dashed #757575;
        border-radius: 15px;
        padding: 3rem;
        text-align: center;
        background: rgba(117, 117, 117, 0.05);
        margin: 20px 0;
        transition: all 0.3s ease;
        color: #000000 !important;
    }
    
    .upload-area:hover {
        background: rgba(117, 117, 117, 0.1);
        border-color: #616161;
    }
    
    /* Text colors */
    h1, h2, h3, h4, h5, h6, p, span, div, label {
        color: #000000 !important;
    }
    
    .stAlert {
        background-color: #ffffff !important;
        color: #000000 !important;
    }
    
    .stSuccess {
        background-color: #e8f5e9 !important;
        border-color: #c8e6c9 !important;
        color: #2e7d32 !important;
    }
    
    .stError {
        background-color: #ffebee !important;
        border-color: #ffcdd2 !important;
        color: #c62828 !important;
    }
    
    .stWarning {
        background-color: #fff3e0 !important;
        border-color: #ffe0b2 !important;
        color: #ef6c00 !important;
    }
    
    .stInfo {
        background-color: #e3f2fd !important;
        border-color: #bbdefb !important;
        color: #1565c0 !important;
    }
    
    /* Sidebar */
    [data-testid="stSidebar"] {
        background-color: #fafafa !important;
    }
    
    /* Dataframe */
    .dataframe {
        background-color: #ffffff !important;
        color: #000000 !important;
    }
    
    /* Input fields */
    .stTextInput input, .stNumberInput input, .stSelectbox select {
        background-color: #ffffff !important;
        color: #000000 !important;
        border: 1px solid #bdbdbd !important;
    }
    
    /* Radio buttons */
    .stRadio > div {
        background-color: #ffffff !important;
        color: #000000 !important;
    }
    
    /* Checkbox */
    .stCheckbox label {
        color: #000000 !important;
    }
    
    /* Selectbox */
    .stSelectbox label {
        color: #000000 !important;
    }
    
    /* Slider */
    .stSlider label {
        color: #000000 !important;
    }
</style>
""", unsafe_allow_html=True)

# ==================== ICON DEFINITIONS ====================
ICONS = {
    "splitter": "🔪",
    "merger": "🔗", 
    "generator": "🎨",
    "dashboard": "🏠"
}

# ==================== FUNGSI UMUM ====================
def is_numeric_value(value):
    """Mendeteksi apakah value adalah angka"""
    if pd.isna(value):
        return False
    try:
        float_val = float(value)
        return True
    except (ValueError, TypeError):
        return False

def is_numeric_column(series):
    """Mendeteksi apakah kolom berisi nilai numerik"""
    numeric_count = 0
    total_count = 0
    
    for val in series.dropna():
        total_count += 1
        if is_numeric_value(val):
            numeric_count += 1
    
    if total_count > 0:
        return (numeric_count / total_count) > 0.8
    return False

def save_original_filename(uploaded_file, output_file):
    """Simpan nama file asli untuk download"""
    original_name = os.path.splitext(uploaded_file.name)[0]
    extension = os.path.splitext(output_file)[1]
    return f"{original_name}_processed{extension}"

# ==================== DASHBOARD UTAMA ====================
def show_dashboard():
    st.markdown(f"""
    <div class='main-header'>
        <div class='license-badge'>Licensed to: <span>My Workspace</span></div>
        <h1>📊 Excel Merged</h1>
        <p>Template Generator</p>
    </div>
    """, unsafe_allow_html=True)
    
    col_left, col_right = st.columns([1, 2])
    
    with col_left:
        st.markdown("""
        <div class='metric-card'>
            <h3>📈 Quick Stats</h3>
            <div style='margin-top: 20px;'>
                <div style='display: flex; justify-content: space-between; margin: 10px 0;'>
                    <span style='font-weight: bold;'>Tools</span>
                    <span style='font-weight: bold; color: #424242;'>3</span>
                </div>
                <div style='display: flex; justify-content: space-between; margin: 10px 0;'>
                    <span style='font-weight: bold;'>Formats</span>
                    <span style='font-weight: bold; color: #424242;'>2+</span>
                </div>
            </div>
        </div>
        
        <div class='metric-card' style='margin-top: 20px;'>
            <h3>🎯 Features:</h3>
            <div style='text-align: left; margin-top: 15px;'>
                <p>• Split Excel sheets</p>
                <p>• Merge multiple sheets</p>
                <p>• Professional templates</p>
                <p>• Preserve original names</p>
                <p>• Fast processing</p>
                <p>• Custom formatting</p>
            </div>
        </div>
        """, unsafe_allow_html=True)
    
    with col_right:
        st.markdown("""
        <div style='text-align: center; margin-bottom: 30px;'>
            <h2>🔧 Choose Your Tool</h2>
        </div>
        """, unsafe_allow_html=True)
        
        # Tool cards
        col1, col2 = st.columns(2)
        
        with col1:
            st.markdown(f"""
            <div class='feature-card'>
                <div class='icon-img'>{ICONS['splitter']}</div>
                <h3>Excel Splitter</h3>
                <p>Split multi-sheet Excel files into separate workbooks</p>
                <p><small>• Multiple output formats<br>• ZIP compression<br>• Preserve original names</small></p>
            </div>
            """, unsafe_allow_html=True)
            if st.button(f"🔪 Use Splitter", key="btn_splitter", use_container_width=True):
                st.session_state.current_page = "splitter"
                st.rerun()
        
        with col2:
            st.markdown(f"""
            <div class='feature-card'>
                <div class='icon-img'>{ICONS['merger']}</div>
                <h3>Excel Merger</h3>
                <p>Combine multiple sheets with professional formatting</p>
                <p><small>• Professional templates<br>• Auto formatting<br>• Preserve structure</small></p>
            </div>
            """, unsafe_allow_html=True)
            if st.button(f"🔗 Use Merger", key="btn_merger", use_container_width=True):
                st.session_state.current_page = "merger"
                st.rerun()
        
        st.markdown("---")
        
        # Generator tool
        st.markdown(f"""
        <div class='feature-card'>
            <div class='icon-img'>{ICONS['generator']}</div>
            <h3>Template Generator</h3>
            <p>Create custom Excel templates with headers</p>
            <p><small>• Custom headers<br>• Professional styling<br>• Auto formatting</small></p>
        </div>
        """, unsafe_allow_html=True)
        if st.button(f"🎨 Use Generator", key="btn_generator", use_container_width=True):
            st.session_state.current_page = "generator"
            st.rerun()

# ==================== EXCEL SHEET SPLITTER ====================
def excel_sheet_splitter():
    # Header dengan lisensi
    st.markdown(f"""
    <div class='main-header'>
        <div class='license-badge'>Licensed to: <span>My Workspace</span></div>
        <h1>{ICONS['splitter']} Excel Sheet Splitter</h1>
        <p>Split file Excel multi-sheet menjadi file terpisah</p>
    </div>
    """, unsafe_allow_html=True)
    
    # Tombol kembali ke dashboard
    col_back, col_title = st.columns([1, 3])
    with col_back:
        if st.button("🏠 Back to Dashboard", type="secondary"):
            st.session_state.current_page = "dashboard"
            st.rerun()
    
    st.markdown('<div class="upload-area">', unsafe_allow_html=True)
    uploaded_file = st.file_uploader(
        "📤 **Upload File Excel**",
        type=['xlsx', 'xls'],
        help="Unggah file Excel (.xlsx atau .xls) dengan multiple sheet",
        label_visibility="collapsed"
    )
    st.markdown('</div>', unsafe_allow_html=True)
    
    if uploaded_file:
        # Sidebar settings
        with st.sidebar:
            st.subheader(f"{ICONS['splitter']} Pengaturan")
            output_format = st.radio(
                "Format Output:",
                ["Excel (.xlsx)", "CSV (.csv)"],
                help="Pilih format file output"
            )
            
            include_sheet_name = st.checkbox(
                "Sertakan nama sheet",
                value=True,
                help="Nama file akan menyertakan nama sheet asli"
            )
            
            compression = st.checkbox(
                "Kompres menjadi ZIP",
                value=True,
                help="Semua file akan dikompres menjadi satu file ZIP"
            )
        
        try:
            with st.spinner("📖 Membaca file Excel..."):
                excel_file = pd.ExcelFile(uploaded_file)
                sheet_names = excel_file.sheet_names
            
            st.success(f"✅ **{uploaded_file.name}** berhasil dibaca! Ditemukan {len(sheet_names)} sheet.")
            
            # Display sheet cards
            st.subheader("📋 Preview Sheets")
            cols = st.columns(4)
            for i, sheet in enumerate(sheet_names):
                with cols[i % 4]:
                    df_preview = pd.read_excel(excel_file, sheet_name=sheet, nrows=1)
                    st.markdown(f"""
                    <div class='feature-card'>
                        <div style='font-size: 1.5rem;'>{ICONS['splitter']}</div>
                        <h4>{sheet[:15]}{'...' if len(sheet) > 15 else ''}</h4>
                        <p>{len(df_preview.columns)} kolom</p>
                        <small>Sheet {i+1}</small>
                    </div>
                    """, unsafe_allow_html=True)
            
            if st.button("🚀 Proses dan Download", type="primary", use_container_width=True):
                progress_bar = st.progress(0)
                status_text = st.empty()
                
                files_created = []
                
                for idx, sheet_name in enumerate(sheet_names):
                    progress = (idx + 1) / len(sheet_names)
                    progress_bar.progress(progress)
                    status_text.text(f"Memproses sheet: {sheet_name} ({idx + 1}/{len(sheet_names)})")
                    
                    df = pd.read_excel(excel_file, sheet_name=sheet_name)
                    
                    # Preserve original filename structure
                    original_name = os.path.splitext(uploaded_file.name)[0]
                    if include_sheet_name:
                        file_name = f"{original_name}_{sheet_name}"
                    else:
                        file_name = f"{original_name}_sheet_{idx + 1}"
                    
                    # Clean filename
                    file_name = "".join(c for c in file_name if c.isalnum() or c in (' ', '-', '_')).rstrip()
                    
                    if output_format == "Excel (.xlsx)":
                        file_name += ".xlsx"
                        output = BytesIO()
                        with pd.ExcelWriter(output, engine='openpyxl') as writer:
                            df.to_excel(writer, index=False, sheet_name=sheet_name[:31])
                        file_content = output.getvalue()
                    else:
                        file_name += ".csv"
                        output = BytesIO()
                        df.to_csv(output, index=False, encoding='utf-8-sig')
                        file_content = output.getvalue()
                    
                    files_created.append((file_name, file_content))
                
                progress_bar.empty()
                status_text.empty()
                
                st.balloons()
                st.success(f"✅ Semua {len(sheet_names)} sheet berhasil diproses!")
                
                # Prepare download
                if compression:
                    zip_buffer = BytesIO()
                    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
                        for file_name, file_content in files_created:
                            zip_file.writestr(file_name, file_content)
                    
                    zip_buffer.seek(0)
                    
                    download_filename = f"{os.path.splitext(uploaded_file.name)[0]}_sheets.zip"
                    
                    col1, col2, col3 = st.columns([1, 2, 1])
                    with col2:
                        st.download_button(
                            label=f"📥 Download Semua File (ZIP)",
                            data=zip_buffer,
                            file_name=download_filename,
                            mime="application/zip",
                            use_container_width=True,
                            key="download_zip"
                        )
                else:
                    st.subheader("📥 Download File Individu")
                    cols = st.columns(4)
                    for idx, (file_name, file_content) in enumerate(files_created):
                        with cols[idx % 4]:
                            mime_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" if output_format == "Excel (.xlsx)" else "text/csv"
                            st.download_button(
                                label=f"📄 {file_name[:12]}...",
                                data=file_content,
                                file_name=file_name,
                                mime=mime_type,
                                key=f"download_{idx}"
                            )
                
                # Tombol kembali setelah proses
                st.markdown("---")
                if st.button("🏠 Kembali ke Dashboard", type="secondary", use_container_width=True):
                    st.session_state.current_page = "dashboard"
                    st.rerun()
                    
        except Exception as e:
            st.error(f"❌ Terjadi error: {str(e)}")
            if st.button("🔄 Coba Lagi", type="secondary"):
                st.rerun()

# ==================== EXCEL SHEET MERGER ====================
def excel_sheet_merger():
    # Header dengan lisensi
    st.markdown(f"""
    <div class='main-header'>
        <div class='license-badge'>Licensed to: <span>My Workspace</span></div>
        <h1>{ICONS['merger']} Excel Sheet Merger Pro+</h1>
        <p>Gabungkan multiple sheet dengan format profesional</p>
    </div>
    """, unsafe_allow_html=True)
    
    # Tombol kembali ke dashboard
    col_back, col_title = st.columns([1, 3])
    with col_back:
        if st.button("🏠 Back to Dashboard", type="secondary"):
            st.session_state.current_page = "dashboard"
            st.rerun()
    
    # Sidebar settings
    with st.sidebar:
        st.subheader(f"{ICONS['merger']} Format Settings")
        format_option = st.radio(
            "Output Format:",
            ["Full Format (Recommended)", "Basic Format"],
            index=0
        )
    
    st.markdown('<div class="upload-area">', unsafe_allow_html=True)
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("📁 Upload Master Template")
        master_file = st.file_uploader(
            "Pilih file master template", 
            type=['xlsx', 'xls'],
            key="master_uploader",
            label_visibility="collapsed"
        )
    
    with col2:
        if master_file:
            st.subheader("🔢 Jumlah Sheet")
            num_sheets = st.number_input(
                "Sheet tambahan yang akan digabungkan:",
                min_value=1,
                max_value=20,
                value=2,
                step=1
            )
    
    st.markdown('</div>', unsafe_allow_html=True)
    
    if master_file:
        try:
            excel_data = pd.ExcelFile(master_file)
            sheet_names = excel_data.sheet_names
            
            if len(sheet_names) > 1:
                selected_sheet = st.selectbox(
                    "Pilih sheet master:",
                    sheet_names,
                    index=0
                )
            else:
                selected_sheet = sheet_names[0]
            
            master_df = pd.read_excel(master_file, sheet_name=selected_sheet)
            
            # Preview master
            with st.expander("👁️ Preview Master Template", expanded=False):
                st.dataframe(master_df.head(5), use_container_width=True)
            
            # Upload additional sheets
            st.subheader("📤 Upload Sheets untuk Digabungkan")
            uploaded_files = st.file_uploader(
                f"Pilih {num_sheets} file Excel tambahan",
                type=['xlsx', 'xls'],
                accept_multiple_files=True,
                key="sheet_uploader"
            )
            
            if uploaded_files and len(uploaded_files) >= num_sheets:
                if st.button("🚀 Proses Penggabungan", type="primary", use_container_width=True):
                    with st.spinner("🔄 Menggabungkan sheet..."):
                        # Process files
                        all_sheets_data = []
                        file_names = [master_file.name]
                        
                        for file in uploaded_files[:num_sheets]:
                            df = pd.read_excel(file)
                            all_sheets_data.append(df)
                            file_names.append(file.name)
                        
                        # Merge sheets
                        merged_df = pd.concat([master_df] + all_sheets_data, ignore_index=True)
                        
                        st.success(f"✅ Berhasil menggabungkan {len(all_sheets_data) + 1} sheet!")
                        
                        # Show stats
                        col_stat1, col_stat2, col_stat3 = st.columns(3)
                        with col_stat1:
                            st.metric("Total Rows", merged_df.shape[0])
                        with col_stat2:
                            st.metric("Total Columns", merged_df.shape[1])
                        with col_stat3:
                            st.metric("Total Files", len(all_sheets_data) + 1)
                        
                        # Generate download dengan nama original
                        output = BytesIO()
                        with pd.ExcelWriter(output, engine='openpyxl') as writer:
                            merged_df.to_excel(writer, index=False, sheet_name='Merged_Sheet')
                        
                        # Preserve original filename
                        original_name = os.path.splitext(master_file.name)[0]
                        download_filename = f"{original_name}_merged.xlsx"
                        
                        st.download_button(
                            label="📥 Download Merged File",
                            data=output.getvalue(),
                            file_name=download_filename,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key="download_merged"
                        )
                        
                        # Tombol kembali setelah proses
                        st.markdown("---")
                        if st.button("🏠 Kembali ke Dashboard", type="secondary", use_container_width=True):
                            st.session_state.current_page = "dashboard"
                            st.rerun()
                            
        except Exception as e:
            st.error(f"❌ Error: {str(e)}")

# ==================== EXCEL TEMPLATE GENERATOR ====================
def excel_template_generator():
    # Header dengan lisensi
    st.markdown(f"""
    <div class='main-header'>
        <div class='license-badge'>Licensed to: <span>My Workspace</span></div>
        <h1>{ICONS['generator']} Excel Template Generator</h1>
        <p>Buat template Excel dengan header custom</p>
    </div>
    """, unsafe_allow_html=True)
    
    # Tombol kembali ke dashboard
    col_back, col_title = st.columns([1, 3])
    with col_back:
        if st.button("🏠 Back to Dashboard", type="secondary"):
            st.session_state.current_page = "dashboard"
            st.rerun()
    
    col1, col2 = st.columns([2, 1])
    
    with col1:
        st.subheader("📐 Template Configuration")
        
        num_columns = st.slider(
            "Number of Columns:",
            min_value=1,
            max_value=20,
            value=5,
            help="Jumlah kolom dalam template"
        )
        
        st.subheader("📝 Header Names")
        
        headers = []
        cols_input = st.columns(min(4, num_columns))
        
        for i in range(num_columns):
            with cols_input[i % len(cols_input)]:
                header = st.text_input(
                    f"Col {i+1}",
                    value=f"HEADER {i+1}",
                    key=f"header_{i}"
                )
                headers.append(header.upper())
    
    with col2:
        st.subheader("⚙️ Settings")
        
        filename = st.text_input(
            "Filename:",
            value="excel_template.xlsx"
        )
        
        show_sample = st.checkbox(
            "Show sample data",
            value=True
        )
        
        freeze_header = st.checkbox(
            "Freeze header row",
            value=True
        )
    
    # Preview
    st.subheader("👁️ Template Preview")
    
    # Create preview dataframe
    preview_data = {}
    
    for i in range(num_columns):
        col_name = headers[i] if i < len(headers) else f"COL_{i+1}"
        preview_data[col_name] = [f"Sample {j+1}" for j in range(3)]
    
    preview_df = pd.DataFrame(preview_data)
    
    # Style the preview
    st.dataframe(
        preview_df.style.applymap(
            lambda x: 'background-color: #C4D79B; font-weight: bold; text-align: center',
            subset=pd.IndexSlice[0:0, :]
        ),
        use_container_width=True
    )
    
    if st.button("🛠️ Generate Template", type="primary", use_container_width=True):
        # Create template
        wb = Workbook()
        ws = wb.active
        
        # Header style
        header_fill = PatternFill(
            start_color="C4D79B", 
            end_color="C4D79B", 
            fill_type="solid"
        )
        
        header_font = Font(name='Arial', size=11, bold=True)
        data_font = Font(name='Calibri', size=11)
        
        # Write headers
        for col_idx in range(1, num_columns + 1):
            cell_value = headers[col_idx-1] if col_idx <= len(headers) else f"HEADER {col_idx}"
            cell = ws.cell(row=1, column=col_idx, value=cell_value)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # Add sample data
        if show_sample:
            for row_idx in range(2, 12):
                for col_idx in range(1, num_columns + 1):
                    cell = ws.cell(row=row_idx, column=col_idx, value=f"Data {row_idx-1},{col_idx}")
                    cell.font = data_font
        
        # Adjust column widths
        for col_idx in range(1, num_columns + 1):
            column_letter = get_column_letter(col_idx)
            ws.column_dimensions[column_letter].width = 20
        
        if freeze_header:
            ws.freeze_panes = "A2"
        
        # Save to buffer
        output = BytesIO()
        wb.save(output)
        output.seek(0)
        
        st.balloons()
        st.success("✅ Template created successfully!")
        
        st.download_button(
            label="📥 Download Template",
            data=output.getvalue(),
            file_name=filename if filename.endswith('.xlsx') else f"{filename}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key="download_template"
        )
        
        # Tombol kembali setelah proses
        st.markdown("---")
        if st.button("🏠 Kembali ke Dashboard", type="secondary", use_container_width=True):
            st.session_state.current_page = "dashboard"
            st.rerun()

# ==================== SIDEBAR NAVIGATION ====================
def sidebar_navigation():
    st.sidebar.markdown(f"""
    <div style='text-align: center; margin-bottom: 2rem;'>
        <h2 style='color: #424242;'>📊 Excel Merged</h2>
        <p style='color: #616161;'>Template Generator</p>
    </div>
    """, unsafe_allow_html=True)
    
    st.sidebar.markdown("---")
    
    # Quick stats in sidebar
    st.sidebar.markdown("""
    <div style='background: #ffffff; padding: 1rem; border-radius: 10px; margin-bottom: 1rem;'>
        <h4 style='color: #424242; margin-bottom: 15px;'>📈 Quick Stats</h4>
        <div style='display: flex; justify-content: space-between; margin: 10px 0;'>
            <span style='color: #424242;'>Tools</span>
            <span style='font-weight: bold; color: #424242;'>3</span>
        </div>
        <div style='display: flex; justify-content: space-between; margin: 10px 0;'>
            <span style='color: #424242;'>Formats</span>
            <span style='font-weight: bold; color: #424242;'>2+</span>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    st.sidebar.markdown("---")
    
    # Features list in sidebar
    st.sidebar.markdown("""
    <div style='background: #ffffff; padding: 1rem; border-radius: 10px; margin-bottom: 1rem;'>
        <h4 style='color: #424242; margin-bottom: 15px;'>🎯 Features:</h4>
        <div style='color: #424242;'>
            <p>• Split Excel sheets</p>
            <p>• Merge multiple sheets</p>
            <p>• Professional templates</p>
            <p>• Preserve original names</p>
            <p>• Fast processing</p>
            <p>• Custom formatting</p>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    st.sidebar.markdown("---")
    
    # Navigation menu
    st.sidebar.markdown("<h4 style='color: #424242;'>🔧 Navigation</h4>", unsafe_allow_html=True)
    
    menu_options = [
        {"name": "Dashboard", "icon": ICONS['dashboard'], "page": "dashboard"},
        {"name": "Excel Splitter", "icon": ICONS['splitter'], "page": "splitter"},
        {"name": "Excel Merger", "icon": ICONS['merger'], "page": "merger"},
        {"name": "Template Generator", "icon": ICONS['generator'], "page": "generator"}
    ]
    
    current_page = st.session_state.get('current_page', 'dashboard')
    
    for option in menu_options:
        if st.sidebar.button(
            f"{option['icon']} {option['name']}", 
            key=f"nav_{option['page']}",
            use_container_width=True,
            type="primary" if current_page == option['page'] else "secondary"
        ):
            st.session_state.current_page = option['page']
            st.rerun()

# ==================== MAIN APP ====================
def main():
    # Initialize session state
    if 'current_page' not in st.session_state:
        st.session_state.current_page = "dashboard"
    
    # Sidebar Navigation
    sidebar_navigation()
    
    # Main content based on selection
    if st.session_state.current_page == "dashboard":
        show_dashboard()
    elif st.session_state.current_page == "splitter":
        excel_sheet_splitter()
    elif st.session_state.current_page == "merger":
        excel_sheet_merger()
    elif st.session_state.current_page == "generator":
        excel_template_generator()
    
    # Footer
    st.markdown("---")
    st.markdown("""
    <div style='text-align: center; color: #424242; padding: 1rem;'>
        <p>🚀 <strong>Excel Merged</strong> • Template Generator v1.0</p>
        <p style='font-size: 0.9rem; color: #616161;'>Support: .xlsx, .xls • Preserves original filenames</p>
    </div>
    """, unsafe_allow_html=True)

if __name__ == "__main__":
    main()