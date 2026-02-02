import streamlit as st
import pandas as pd
from utils.data_handler import load_data, save_to_session, save_to_excel, get_statistics, format_name_with_titles, JABATAN_OPTIONS
from utils.excel_exporter import export_to_excel
import plotly.express as px
import plotly.graph_objects as go

# Page config
st.set_page_config(
    page_title="Sistem Manajemen Data Gampong - Kota Langsa",
    page_icon="🏘️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS - Dark Blue Government Theme (Browser Compatible)
st.markdown("""
<style>
    /* Force dark theme on all browsers */
    html, body, [data-testid="stAppViewContainer"], [data-testid="stHeader"] {
        background-color: #0a1628 !important;
        color: #e2e8f0 !important;
    }
    
    /* Global dark background - force override */
    .stApp {
        background: linear-gradient(180deg, #0a1628 0%, #0d1421 50%, #101a2e 100%) !important;
    }
    
    [data-testid="stAppViewContainer"] {
        background: linear-gradient(180deg, #0a1628 0%, #0d1421 50%, #101a2e 100%) !important;
    }
    
    /* All text elements - force light color */
    .stApp, .stApp * {
        color: #e2e8f0;
    }
    
    .stApp p, .stApp span, .stApp label, .stApp div {
        color: #e2e8f0 !important;
    }
    
    /* Header styling - Government formal */
    .main-header {
        background: linear-gradient(135deg, #1a365d 0%, #2c5282 40%, #3182ce 100%) !important;
        padding: 1.5rem 2rem;
        border-radius: 12px;
        margin-bottom: 2rem;
        box-shadow: 0 8px 32px rgba(10, 22, 40, 0.5);
        border: 1px solid rgba(99, 179, 237, 0.2);
    }
    
    .main-header h1 {
        color: #ffffff !important;
        margin: 0;
        font-size: 1.8rem;
        font-weight: 700;
        text-shadow: 0 2px 4px rgba(0,0,0,0.3);
    }
    
    .main-header p {
        color: rgba(226, 232, 240, 0.95) !important;
        margin: 0.5rem 0 0 0;
        font-size: 1rem;
        font-weight: 500;
    }
    
    /* Stats cards - Dark blue gradient */
    .stat-card {
        background: linear-gradient(145deg, #152238 0%, #1a365d 100%) !important;
        border-radius: 12px;
        padding: 1.5rem;
        border: 1px solid rgba(49, 130, 206, 0.25);
        box-shadow: 0 4px 20px rgba(10, 22, 40, 0.4);
        transition: transform 0.3s ease, box-shadow 0.3s ease, border-color 0.3s ease;
    }
    
    .stat-card:hover {
        transform: translateY(-3px);
        box-shadow: 0 8px 30px rgba(49, 130, 206, 0.25);
        border-color: rgba(99, 179, 237, 0.4);
    }
    
    .stat-number {
        font-size: 2.5rem;
        font-weight: 700;
        background: linear-gradient(135deg, #63b3ed 0%, #3182ce 100%) !important;
        -webkit-background-clip: text !important;
        -webkit-text-fill-color: transparent !important;
        background-clip: text !important;
        margin: 0;
    }
    
    .stat-label {
        color: #a0aec0 !important;
        font-size: 0.9rem;
        margin-top: 0.5rem;
        font-weight: 500;
    }
    
    /* Sidebar styling */
    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #0d1421 0%, #152238 100%) !important;
        border-right: 1px solid rgba(49, 130, 206, 0.2);
    }
    
    section[data-testid="stSidebar"] * {
        color: #e2e8f0 !important;
    }
    
    section[data-testid="stSidebar"] .stMarkdown {
        color: #e2e8f0 !important;
    }
    
    section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] {
        color: #e2e8f0 !important;
    }
    
    section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p {
        color: #e2e8f0 !important;
    }
    
    /* Button styling - Blue gradient */
    .stButton > button {
        background: linear-gradient(135deg, #2c5282 0%, #3182ce 100%) !important;
        color: white !important;
        border: 1px solid rgba(99, 179, 237, 0.3) !important;
        border-radius: 8px;
        padding: 0.5rem 1.5rem;
        font-weight: 600;
        transition: all 0.3s ease;
        box-shadow: 0 2px 8px rgba(49, 130, 206, 0.3);
    }
    
    .stButton > button:hover {
        background: linear-gradient(135deg, #3182ce 0%, #4299e1 100%) !important;
        transform: translateY(-2px);
        box-shadow: 0 4px 16px rgba(49, 130, 206, 0.4);
        border-color: rgba(99, 179, 237, 0.5) !important;
    }
    
    .stButton > button p, .stButton > button span {
        color: white !important;
    }
    
    /* Download button */
    .stDownloadButton > button {
        background: linear-gradient(135deg, #276749 0%, #38a169 100%) !important;
        border: 1px solid rgba(56, 161, 105, 0.3) !important;
        color: white !important;
    }
    
    .stDownloadButton > button:hover {
        background: linear-gradient(135deg, #38a169 0%, #48bb78 100%) !important;
    }
    
    /* Dataframe styling */
    .stDataFrame {
        border-radius: 10px;
        overflow: hidden;
        border: 1px solid rgba(49, 130, 206, 0.2);
    }
    
    /* Input fields */
    .stTextInput > div > div > input {
        background-color: #152238 !important;
        border: 1px solid rgba(49, 130, 206, 0.3) !important;
        color: #e2e8f0 !important;
        border-radius: 8px;
    }
    
    .stTextInput label, .stSelectbox label {
        color: #e2e8f0 !important;
    }
    
    .stTextInput > div > div > input::placeholder {
        color: #718096 !important;
    }
    
    .stTextInput > div > div > input:focus {
        border-color: #3182ce !important;
        box-shadow: 0 0 0 2px rgba(49, 130, 206, 0.2) !important;
    }
    
    /* Selectbox */
    .stSelectbox > div > div {
        background-color: #152238 !important;
        border: 1px solid rgba(49, 130, 206, 0.3) !important;
        color: #e2e8f0 !important;
        border-radius: 8px;
    }
    
    .stSelectbox [data-baseweb="select"] {
        background-color: #152238 !important;
    }
    
    .stSelectbox [data-baseweb="select"] > div {
        background-color: #152238 !important;
        color: #e2e8f0 !important;
    }
    
    .stSelectbox [data-baseweb="select"] span {
        color: #e2e8f0 !important;
    }
    
    /* Dropdown menu */
    [data-baseweb="popover"] {
        background-color: #152238 !important;
    }
    
    [data-baseweb="menu"] {
        background-color: #152238 !important;
    }
    
    [data-baseweb="menu"] li {
        background-color: #152238 !important;
        color: #e2e8f0 !important;
    }
    
    [data-baseweb="menu"] li:hover {
        background-color: #1a365d !important;
    }
    
    /* Expander */
    .streamlit-expanderHeader {
        background: linear-gradient(135deg, #152238 0%, #1a365d 100%) !important;
        border: 1px solid rgba(49, 130, 206, 0.2) !important;
        border-radius: 8px;
        color: #e2e8f0 !important;
    }
    
    .streamlit-expanderHeader p, .streamlit-expanderHeader span {
        color: #e2e8f0 !important;
    }
    
    [data-testid="stExpander"] {
        background: #0d1421 !important;
        border: 1px solid rgba(49, 130, 206, 0.15) !important;
        border-radius: 8px;
    }
    
    [data-testid="stExpander"] summary {
        color: #e2e8f0 !important;
    }
    
    [data-testid="stExpander"] summary p {
        color: #e2e8f0 !important;
    }
    
    .streamlit-expanderContent {
        background: #0d1421 !important;
        border: 1px solid rgba(49, 130, 206, 0.15) !important;
        border-top: none !important;
    }
    
    /* Radio buttons */
    .stRadio > div {
        background: transparent !important;
    }
    
    .stRadio > div > label {
        background: linear-gradient(135deg, #152238 0%, #1a365d 100%) !important;
        padding: 0.75rem 1rem;
        border-radius: 8px;
        margin-bottom: 0.5rem;
        border: 1px solid rgba(49, 130, 206, 0.2);
        transition: all 0.2s ease;
        color: #e2e8f0 !important;
    }
    
    .stRadio > div > label:hover {
        border-color: rgba(99, 179, 237, 0.4);
        background: linear-gradient(135deg, #1a365d 0%, #2c5282 100%) !important;
    }
    
    .stRadio [data-testid="stMarkdownContainer"] p {
        color: #e2e8f0 !important;
    }
    
    /* Info/Alert box */
    .stAlert, [data-testid="stAlert"] {
        background: linear-gradient(135deg, #152238 0%, #1a365d 100%) !important;
        border: 1px solid rgba(49, 130, 206, 0.3) !important;
        border-radius: 8px;
        color: #e2e8f0 !important;
    }
    
    .stAlert p, [data-testid="stAlert"] p {
        color: #e2e8f0 !important;
    }
    
    /* Success message */
    [data-testid="stSuccess"], .stSuccess {
        background: linear-gradient(135deg, rgba(56, 161, 105, 0.2), rgba(72, 187, 120, 0.15)) !important;
        border-left: 4px solid #38a169 !important;
        border-radius: 0 8px 8px 0;
    }
    
    [data-testid="stSuccess"] p {
        color: #9ae6b4 !important;
    }
    
    /* Form styling */
    [data-testid="stForm"] {
        background: linear-gradient(135deg, #0d1421 0%, #152238 100%) !important;
        padding: 1.5rem;
        border-radius: 10px;
        border: 1px solid rgba(49, 130, 206, 0.2) !important;
    }
    
    [data-testid="stForm"] label {
        color: #e2e8f0 !important;
    }
    
    /* Markdown text */
    .stMarkdown, [data-testid="stMarkdownContainer"] {
        color: #e2e8f0 !important;
    }
    
    .stMarkdown p, .stMarkdown h1, .stMarkdown h2, .stMarkdown h3, .stMarkdown h4, .stMarkdown li {
        color: #e2e8f0 !important;
    }
    
    [data-testid="stMarkdownContainer"] p {
        color: #e2e8f0 !important;
    }
    
    /* Headers */
    h1, h2, h3, h4, h5, h6 {
        color: #e2e8f0 !important;
    }
    
    /* Links */
    a {
        color: #63b3ed !important;
    }
    
    /* Divider */
    hr {
        border-color: rgba(49, 130, 206, 0.2) !important;
    }
    
    /* Metric styling */
    [data-testid="stMetricValue"] {
        color: #63b3ed !important;
    }
    
    [data-testid="stMetricLabel"] {
        color: #a0aec0 !important;
    }
    
    /* Table/Dataframe header */
    [data-testid="stDataFrame"] th {
        background-color: #1a365d !important;
        color: #e2e8f0 !important;
    }
    
    /* Scrollbar */
    ::-webkit-scrollbar {
        width: 8px;
        height: 8px;
    }
    
    ::-webkit-scrollbar-track {
        background: #0d1421 !important;
    }
    
    ::-webkit-scrollbar-thumb {
        background: linear-gradient(135deg, #2c5282, #3182ce) !important;
        border-radius: 4px;
    }
    
    ::-webkit-scrollbar-thumb:hover {
        background: linear-gradient(135deg, #3182ce, #4299e1) !important;
    }
    
    /* Widget labels */
    .stWidgetLabel, [data-testid="stWidgetLabel"] {
        color: #e2e8f0 !important;
    }
    
    .stWidgetLabel p, [data-testid="stWidgetLabel"] p {
        color: #e2e8f0 !important;
    }
    
    /* Override any light mode text */
    [data-theme="light"] * {
        --text-color: #e2e8f0 !important;
    }
</style>
""", unsafe_allow_html=True)

# Initialize session state
if 'data_gampong' not in st.session_state:
    df_gampong, df_geuchik = load_data()
    st.session_state.data_gampong = df_gampong
    st.session_state.data_geuchik = df_geuchik

# Header with Logo
import base64
import os

# Load logo image
logo_path = os.path.join(os.path.dirname(__file__), 'logolangsa.png')
if os.path.exists(logo_path):
    with open(logo_path, 'rb') as f:
        logo_base64 = base64.b64encode(f.read()).decode()
    logo_html = f'<img src="data:image/png;base64,{logo_base64}" class="header-logo" alt="Logo Kota Langsa">'
else:
    logo_html = ''

st.markdown(f"""
<style>
    .header-container {{
        display: flex;
        align-items: center;
        justify-content: flex-start;
        gap: 1.5rem;
    }}
    
    .header-logo {{
        width: 120px;
        height: 120px;
        object-fit: contain;
    }}
    
    .header-text {{
        flex: 1;
    }}
    
    .header-text h1 {{
        color: #ffffff !important;
        margin: 0;
        font-size: 1.8rem;
        font-weight: 700;
        text-shadow: 0 2px 4px rgba(0,0,0,0.3);
    }}
    
    .header-text p {{
        color: rgba(226, 232, 240, 0.95) !important;
        margin: 0.5rem 0 0 0;
        font-size: 1rem;
        font-weight: 500;
    }}
    
    .header-subtitle {{
        color: rgba(200, 215, 230, 0.85) !important;
        margin: 0.25rem 0 0 0;
        font-size: 0.85rem;
        font-weight: 400;
        font-style: italic;
    }}
</style>
<div class="main-header">
    <div class="header-container">
        {logo_html}
        <div class="header-text">
            <h1>🏘️ Sistem Manajemen Data Gampong</h1>
            <p>Dinas Pemberdayaan Masyarakat dan Gampong Kota Langsa</p>
            <p class="header-subtitle">Provinsi Aceh - Indonesia</p>
        </div>
    </div>
</div>
""", unsafe_allow_html=True)

# Sidebar
with st.sidebar:
    st.markdown("### 📌 Menu Navigasi")
    page = st.radio(
        "",
        ["🏠 Dashboard", "📋 Data Gampong", "👤 Data Geuchik", "✏️ Edit Data", "📥 Export Data"],
        label_visibility="collapsed"
    )
    
    # Sub-menu for Edit Data
    if page == "✏️ Edit Data":
        st.markdown("---")
        st.markdown("#### 📝 Pilih Menu Edit")
        edit_menu = st.radio(
            "",
            ["Edit Data Geuchik", "Edit Data Camat", "Edit Data Mukim"],
            label_visibility="collapsed",
            key="edit_submenu"
        )
    
    st.markdown("---")
    st.markdown("### ℹ️ Informasi")
    stats = get_statistics(st.session_state.data_gampong)
    st.info(f"""
    📊 **Total Data:**
    - Gampong: {stats['total_gampong']}
    - Kecamatan: {stats['total_kecamatan']}
    - Kemukiman: {stats['total_kemukiman']}
    """)

# Dashboard Page
if page == "🏠 Dashboard":
    stats = get_statistics(st.session_state.data_gampong)
    
    # Stats cards
    col1, col2, col3, col4 = st.columns(4)
    
    with col1:
        st.markdown(f"""
        <div class="stat-card">
            <p class="stat-number">{stats['total_gampong']}</p>
            <p class="stat-label">🏘️ Total Gampong</p>
        </div>
        """, unsafe_allow_html=True)
    
    with col2:
        st.markdown(f"""
        <div class="stat-card">
            <p class="stat-number">{stats['total_kecamatan']}</p>
            <p class="stat-label">🏢 Kecamatan</p>
        </div>
        """, unsafe_allow_html=True)
    
    with col3:
        st.markdown(f"""
        <div class="stat-card">
            <p class="stat-number">{stats['total_kemukiman']}</p>
            <p class="stat-label">🏛️ Kemukiman</p>
        </div>
        """, unsafe_allow_html=True)
    
    with col4:
        st.markdown(f"""
        <div class="stat-card">
            <p class="stat-number">{stats['total_camat']}</p>
            <p class="stat-label">👔 Camat</p>
        </div>
        """, unsafe_allow_html=True)
    
    st.markdown("<br>", unsafe_allow_html=True)
    
    # Charts
    col1, col2 = st.columns(2)
    
    with col1:
        st.markdown("### 📊 Distribusi Gampong per Kecamatan")
        df = st.session_state.data_gampong
        kec_counts = df['KECAMATAN'].value_counts().reset_index()
        kec_counts.columns = ['Kecamatan', 'Jumlah']
        
        fig = px.bar(
            kec_counts, 
            x='Kecamatan', 
            y='Jumlah',
            color='Jumlah',
            color_continuous_scale=['#4ecdc4', '#1e3a5f'],
            template='plotly_dark'
        )
        fig.update_layout(
            plot_bgcolor='rgba(0,0,0,0)',
            paper_bgcolor='rgba(0,0,0,0)',
            font=dict(color='white'),
            showlegend=False
        )
        st.plotly_chart(fig, use_container_width=True)
    
    with col2:
        st.markdown("### 🥧 Proporsi per Kecamatan")
        fig = px.pie(
            kec_counts, 
            values='Jumlah', 
            names='Kecamatan',
            color_discrete_sequence=px.colors.sequential.Teal,
            template='plotly_dark'
        )
        fig.update_layout(
            plot_bgcolor='rgba(0,0,0,0)',
            paper_bgcolor='rgba(0,0,0,0)',
            font=dict(color='white')
        )
        st.plotly_chart(fig, use_container_width=True)

# Data Gampong Page
elif page == "📋 Data Gampong":
    st.markdown("### 📋 Data Gampong Kota Langsa")
    
    df = st.session_state.data_gampong.copy()
    
    # Filters
    col1, col2, col3 = st.columns(3)
    
    with col1:
        kecamatan_list = ['Semua'] + sorted(df['KECAMATAN'].unique().tolist())
        selected_kec = st.selectbox("🏢 Filter Kecamatan", kecamatan_list)
    
    with col2:
        if selected_kec != 'Semua':
            kemukiman_list = ['Semua'] + sorted(df[df['KECAMATAN'] == selected_kec]['KEMUKIMAN'].unique().tolist())
        else:
            kemukiman_list = ['Semua'] + sorted(df['KEMUKIMAN'].unique().tolist())
        selected_kem = st.selectbox("🏛️ Filter Kemukiman", kemukiman_list)
    
    with col3:
        search = st.text_input("🔍 Cari Nama", placeholder="Ketik nama gampong atau geuchik...")
    
    # Apply filters
    filtered_df = df.copy()
    if selected_kec != 'Semua':
        filtered_df = filtered_df[filtered_df['KECAMATAN'] == selected_kec]
    if selected_kem != 'Semua':
        filtered_df = filtered_df[filtered_df['KEMUKIMAN'] == selected_kem]
    if search:
        mask = (
            filtered_df['GAMPONG'].str.contains(search, case=False, na=False) |
            filtered_df['NAMA GEUCHIK'].str.contains(search, case=False, na=False)
        )
        filtered_df = filtered_df[mask]
    
    st.markdown(f"**Menampilkan {len(filtered_df)} dari {len(df)} data**")
    
    # Display data
    st.dataframe(
        filtered_df,
        use_container_width=True,
        hide_index=True,
        height=400
    )
    
    st.markdown("---")
    
    # Add/Edit section
    st.markdown("### ✏️ Tambah / Edit Data")
    
    with st.expander("➕ Tambah Data Baru", expanded=False):
        with st.form("add_gampong_form"):
            col1, col2 = st.columns(2)
            with col1:
                new_kec = st.selectbox("Kecamatan", sorted(df['KECAMATAN'].unique().tolist()), key="new_kec")
                new_kem = st.text_input("Kemukiman", key="new_kem")
                new_gampong = st.text_input("Nama Gampong", key="new_gampong")
            with col2:
                new_camat = st.text_input("Nama Camat", key="new_camat")
                new_mukim = st.text_input("Nama Mukim", key="new_mukim")
                new_geuchik = st.text_input("Nama Geuchik", key="new_geuchik")
            
            submitted = st.form_submit_button("💾 Simpan Data Baru", use_container_width=True)
            
            if submitted and new_gampong and new_geuchik:
                # Apply capitalization with proper title formatting
                new_row = {
                    'NO': len(st.session_state.data_gampong) + 1,
                    'KECAMATAN': new_kec.upper(),
                    'NAMA CAMAT': format_name_with_titles(new_camat),
                    'KEMUKIMAN': new_kem.upper(),
                    'NAMA MUKIM': format_name_with_titles(new_mukim),
                    'GAMPONG': new_gampong.upper(),
                    'NAMA GEUCHIK': format_name_with_titles(new_geuchik)
                }
                st.session_state.data_gampong = pd.concat([
                    st.session_state.data_gampong,
                    pd.DataFrame([new_row])
                ], ignore_index=True)
                
                # Sync to geuchik data
                new_geuchik_row = {
                    'KODE_PROV': 11,
                    'PROVINSI': 'ACEH',
                    'KODE_KAB': 11.74,
                    'KAB_KOTA': 'LANGSA',
                    'KODE_KEC': '',
                    'KECAMATAN': new_kec.upper(),
                    'KODE_DESA': '',
                    'GAMPONG': new_gampong.upper(),
                    'NAMA_GEUCHIK': format_name_with_titles(new_geuchik),
                    'TGL_LAHIR': '',
                    'BLN_LAHIR': '',
                    'THN_LAHIR': '',
                    'JENIS_KELAMIN': '',
                    'PENDIDIKAN': '',
                    'SK_NOMOR': '',
                    'SK_TANGGAL': '',
                    'JABATAN': 'KEPALA DESA',
                    'NO_HP': ''
                }
                st.session_state.data_geuchik = pd.concat([
                    st.session_state.data_geuchik,
                    pd.DataFrame([new_geuchik_row])
                ], ignore_index=True)
                
                # Save to Excel file for persistence
                success, message = save_to_excel(st.session_state.data_gampong, st.session_state.data_geuchik)
                if success:
                    st.success(f"✅ {message}")
                    st.rerun()
                else:
                    st.error(f"❌ {message}")
    
    with st.expander("✏️ Edit Data", expanded=False):
        if len(filtered_df) > 0:
            edit_idx = st.selectbox(
                "Pilih data yang akan diedit",
                filtered_df.index.tolist(),
                format_func=lambda x: f"{filtered_df.loc[x, 'GAMPONG']} - {filtered_df.loc[x, 'NAMA GEUCHIK']}"
            )
            
            if edit_idx is not None:
                row = st.session_state.data_gampong.loc[edit_idx]
                
                with st.form("edit_gampong_form"):
                    col1, col2 = st.columns(2)
                    with col1:
                        edit_kec = st.text_input("Kecamatan", value=row['KECAMATAN'])
                        edit_kem = st.text_input("Kemukiman", value=row['KEMUKIMAN'])
                        edit_gampong = st.text_input("Nama Gampong", value=row['GAMPONG'])
                    with col2:
                        edit_camat = st.text_input("Nama Camat", value=row['NAMA CAMAT'])
                        edit_mukim = st.text_input("Nama Mukim", value=row['NAMA MUKIM'])
                        edit_geuchik = st.text_input("Nama Geuchik", value=row['NAMA GEUCHIK'])
                    
                    col1, col2 = st.columns(2)
                    with col1:
                        update_btn = st.form_submit_button("💾 Update Data", use_container_width=True)
                    with col2:
                        delete_btn = st.form_submit_button("🗑️ Hapus Data", use_container_width=True)
                    
                    if update_btn:
                        old_gampong = st.session_state.data_gampong.loc[edit_idx, 'GAMPONG']
                        old_geuchik = st.session_state.data_gampong.loc[edit_idx, 'NAMA GEUCHIK']
                        
                        # Update gampong data with capitalization
                        st.session_state.data_gampong.loc[edit_idx, 'KECAMATAN'] = edit_kec.upper()
                        st.session_state.data_gampong.loc[edit_idx, 'KEMUKIMAN'] = edit_kem.upper()
                        st.session_state.data_gampong.loc[edit_idx, 'GAMPONG'] = edit_gampong.upper()
                        st.session_state.data_gampong.loc[edit_idx, 'NAMA CAMAT'] = format_name_with_titles(edit_camat)
                        st.session_state.data_gampong.loc[edit_idx, 'NAMA MUKIM'] = format_name_with_titles(edit_mukim)
                        st.session_state.data_gampong.loc[edit_idx, 'NAMA GEUCHIK'] = format_name_with_titles(edit_geuchik)
                        
                        # Sync to geuchik data
                        mask = st.session_state.data_geuchik['GAMPONG'] == old_gampong
                        if mask.any():
                            st.session_state.data_geuchik.loc[mask, 'GAMPONG'] = edit_gampong.upper()
                            st.session_state.data_geuchik.loc[mask, 'NAMA_GEUCHIK'] = format_name_with_titles(edit_geuchik)
                            st.session_state.data_geuchik.loc[mask, 'KECAMATAN'] = edit_kec.upper()
                        
                        # Save to Excel file for persistence
                        success, message = save_to_excel(st.session_state.data_gampong, st.session_state.data_geuchik)
                        if success:
                            st.success(f"✅ {message}")
                            st.rerun()
                        else:
                            st.error(f"❌ {message}")
                    
                    if delete_btn:
                        gampong_to_delete = st.session_state.data_gampong.loc[edit_idx, 'GAMPONG']
                        st.session_state.data_gampong = st.session_state.data_gampong.drop(edit_idx).reset_index(drop=True)
                        
                        # Sync delete to geuchik
                        st.session_state.data_geuchik = st.session_state.data_geuchik[
                            st.session_state.data_geuchik['GAMPONG'] != gampong_to_delete
                        ].reset_index(drop=True)
                        
                        # Save to Excel file for persistence
                        success, message = save_to_excel(st.session_state.data_gampong, st.session_state.data_geuchik)
                        if success:
                            st.success(f"✅ {message}")
                            st.rerun()
                        else:
                            st.error(f"❌ {message}")

# Data Geuchik Page
elif page == "👤 Data Geuchik":
    st.markdown("### 👤 Data Geuchik Kota Langsa 2026")
    
    df = st.session_state.data_geuchik.copy()
    
    # Filters
    col1, col2 = st.columns(2)
    
    with col1:
        kecamatan_list = ['Semua'] + sorted(df['KECAMATAN'].dropna().unique().tolist())
        selected_kec = st.selectbox("🏢 Filter Kecamatan", kecamatan_list, key="geuchik_kec")
    
    with col2:
        search = st.text_input("🔍 Cari Nama", placeholder="Ketik nama geuchik atau gampong...", key="geuchik_search")
    
    # Apply filters
    filtered_df = df.copy()
    if selected_kec != 'Semua':
        filtered_df = filtered_df[filtered_df['KECAMATAN'] == selected_kec]
    if search:
        mask = (
            filtered_df['GAMPONG'].astype(str).str.contains(search, case=False, na=False) |
            filtered_df['NAMA_GEUCHIK'].astype(str).str.contains(search, case=False, na=False)
        )
        filtered_df = filtered_df[mask]
    
    st.markdown(f"**Menampilkan {len(filtered_df)} dari {len(df)} data**")
    
    # Display columns
    display_cols = ['KECAMATAN', 'GAMPONG', 'NAMA_GEUCHIK', 'JENIS_KELAMIN', 'PENDIDIKAN', 'JABATAN', 'NO_HP']
    display_df = filtered_df[display_cols].copy()
    
    st.dataframe(
        display_df,
        use_container_width=True,
        hide_index=True,
        height=400
    )
    
    st.markdown("---")
    
    # Edit section
    st.markdown("### ✏️ Edit Detail Geuchik")
    
    with st.expander("✏️ Update Detail Geuchik", expanded=False):
        if len(filtered_df) > 0:
            edit_idx = st.selectbox(
                "Pilih Geuchik",
                filtered_df.index.tolist(),
                format_func=lambda x: f"{filtered_df.loc[x, 'GAMPONG']} - {filtered_df.loc[x, 'NAMA_GEUCHIK']}",
                key="edit_geuchik_select"
            )
            
            if edit_idx is not None:
                row = st.session_state.data_geuchik.loc[edit_idx]
                
                with st.form("edit_geuchik_form"):
                    col1, col2, col3 = st.columns(3)
                    
                    with col1:
                        edit_nama = st.text_input("Nama Lengkap", value=str(row['NAMA_GEUCHIK']) if pd.notna(row['NAMA_GEUCHIK']) else '')
                        edit_jk = st.selectbox("Jenis Kelamin", ['', 'L', 'P'], index=0 if pd.isna(row['JENIS_KELAMIN']) else (['', 'L', 'P'].index(str(row['JENIS_KELAMIN'])) if str(row['JENIS_KELAMIN']) in ['L', 'P'] else 0))
                        pendidikan_options = ['', 'SD', 'SMP', 'SMA', 'D3', 'D4', 'S1', 'S2', 'S3']
                        current_pendidikan = str(row['PENDIDIKAN']).upper() if pd.notna(row['PENDIDIKAN']) and row['PENDIDIKAN'] != '' else ''
                        pendidikan_index = pendidikan_options.index(current_pendidikan) if current_pendidikan in pendidikan_options else 0
                        edit_pendidikan = st.selectbox("Pendidikan", pendidikan_options, index=pendidikan_index)
                    
                    with col2:
                        edit_tgl = st.text_input("Tgl Lahir", value=str(row['TGL_LAHIR']) if pd.notna(row['TGL_LAHIR']) else '')
                        edit_bln = st.text_input("Bln Lahir", value=str(row['BLN_LAHIR']) if pd.notna(row['BLN_LAHIR']) else '')
                        edit_thn = st.text_input("Thn Lahir", value=str(row['THN_LAHIR']) if pd.notna(row['THN_LAHIR']) else '')
                    
                    with col3:
                        edit_sk_no = st.text_input("No. SK", value=str(row['SK_NOMOR']) if pd.notna(row['SK_NOMOR']) else '')
                        edit_sk_tgl = st.text_input("Tgl SK", value=str(row['SK_TANGGAL']) if pd.notna(row['SK_TANGGAL']) else '')
                        edit_hp = st.text_input("No. HP", value=str(row['NO_HP']) if pd.notna(row['NO_HP']) else '')
                    
                    # Dropdown for JABATAN with 2 options
                    current_jabatan = str(row['JABATAN']) if pd.notna(row['JABATAN']) else 'KEPALA DESA'
                    jabatan_index = JABATAN_OPTIONS.index(current_jabatan) if current_jabatan in JABATAN_OPTIONS else 0
                    edit_jabatan = st.selectbox("Jabatan", JABATAN_OPTIONS, index=jabatan_index)
                    
                    update_btn = st.form_submit_button("💾 Update Data Geuchik", use_container_width=True)
                    
                    if update_btn:
                        old_nama = st.session_state.data_geuchik.loc[edit_idx, 'NAMA_GEUCHIK']
                        old_gampong = st.session_state.data_geuchik.loc[edit_idx, 'GAMPONG']
                        
                        # Update geuchik data with capitalization
                        st.session_state.data_geuchik.loc[edit_idx, 'NAMA_GEUCHIK'] = format_name_with_titles(edit_nama)
                        st.session_state.data_geuchik.loc[edit_idx, 'JENIS_KELAMIN'] = edit_jk
                        st.session_state.data_geuchik.loc[edit_idx, 'PENDIDIKAN'] = edit_pendidikan.upper() if edit_pendidikan else ''
                        st.session_state.data_geuchik.loc[edit_idx, 'TGL_LAHIR'] = edit_tgl
                        st.session_state.data_geuchik.loc[edit_idx, 'BLN_LAHIR'] = edit_bln
                        st.session_state.data_geuchik.loc[edit_idx, 'THN_LAHIR'] = edit_thn
                        st.session_state.data_geuchik.loc[edit_idx, 'SK_NOMOR'] = edit_sk_no.upper() if edit_sk_no else ''
                        st.session_state.data_geuchik.loc[edit_idx, 'SK_TANGGAL'] = edit_sk_tgl
                        st.session_state.data_geuchik.loc[edit_idx, 'NO_HP'] = edit_hp
                        st.session_state.data_geuchik.loc[edit_idx, 'JABATAN'] = edit_jabatan  # From dropdown
                        
                        # Sync to gampong data
                        mask = st.session_state.data_gampong['GAMPONG'] == old_gampong
                        if mask.any():
                            st.session_state.data_gampong.loc[mask, 'NAMA GEUCHIK'] = format_name_with_titles(edit_nama)
                        
                        # Save to Excel file for persistence
                        success, message = save_to_excel(st.session_state.data_gampong, st.session_state.data_geuchik)
                        if success:
                            st.success(f"✅ {message}")
                            st.rerun()
                        else:
                            st.error(f"❌ {message}")

# Export Page
elif page == "📥 Export Data":
    st.markdown("### 📥 Export Data ke Excel")
    
    st.markdown("""
    <div class="stat-card">
        <p>Ekspor data ke file Excel dengan format yang <b>100% identik</b> dengan file asli:</p>
        <ul>
            <li>📄 1 File Excel dengan 2 Sheet</li>
            <li>📋 Sheet 1: Data Gampong</li>
            <li>👤 Sheet 2: Data Geuchik 2025</li>
            <li>✨ Format header dan styling preserved</li>
        </ul>
    </div>
    """, unsafe_allow_html=True)
    
    st.markdown("<br>", unsafe_allow_html=True)
    
    # Preview data
    col1, col2 = st.columns(2)
    
    with col1:
        st.markdown("**📋 Preview Data Gampong**")
        st.dataframe(st.session_state.data_gampong.head(5), use_container_width=True, hide_index=True)
    
    with col2:
        st.markdown("**👤 Preview Data Geuchik**")
        preview_cols = ['KECAMATAN', 'GAMPONG', 'NAMA_GEUCHIK', 'JABATAN']
        st.dataframe(st.session_state.data_geuchik[preview_cols].head(5), use_container_width=True, hide_index=True)
    
    st.markdown("<br>", unsafe_allow_html=True)
    
    # Export button
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        if st.button("📥 Export ke Excel", use_container_width=True, type="primary"):
            excel_data = export_to_excel(
                st.session_state.data_gampong,
                st.session_state.data_geuchik
            )
            
            st.download_button(
                label="⬇️ Download File Excel",
                data=excel_data,
                file_name="Data_Gampong_dan_Geuchik_Export.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
            st.success("✅ File Excel siap didownload!")

# Edit Data Page
elif page == "✏️ Edit Data":
    st.markdown("### ✏️ Edit Data")
    
    if edit_menu == "Edit Data Geuchik":
        st.markdown("#### 👤 Edit Data Geuchik")
        
        df = st.session_state.data_geuchik.copy()
        
        # Filters
        col1, col2, col3 = st.columns(3)
        
        with col1:
            kecamatan_list = ['Semua'] + sorted(df['KECAMATAN'].dropna().unique().tolist())
            filter_kec = st.selectbox("🏢 Filter Kecamatan", kecamatan_list, key="edit_geuchik_kec")
        
        with col2:
            if filter_kec != 'Semua':
                gampong_list = ['Semua'] + sorted(df[df['KECAMATAN'] == filter_kec]['GAMPONG'].dropna().unique().tolist())
            else:
                gampong_list = ['Semua'] + sorted(df['GAMPONG'].dropna().unique().tolist())
            filter_gampong = st.selectbox("🏘️ Filter Gampong", gampong_list, key="edit_geuchik_gampong")
        
        with col3:
            search_geuchik = st.text_input("🔍 Cari Nama Geuchik", placeholder="Ketik nama...", key="edit_geuchik_search")
        
        # Apply filters
        filtered_df = df.copy()
        if filter_kec != 'Semua':
            filtered_df = filtered_df[filtered_df['KECAMATAN'] == filter_kec]
        if filter_gampong != 'Semua':
            filtered_df = filtered_df[filtered_df['GAMPONG'] == filter_gampong]
        if search_geuchik:
            filtered_df = filtered_df[filtered_df['NAMA_GEUCHIK'].astype(str).str.contains(search_geuchik, case=False, na=False)]
        
        st.markdown(f"**Menampilkan {len(filtered_df)} dari {len(df)} data**")
        
        # Display data
        display_cols = ['KECAMATAN', 'GAMPONG', 'NAMA_GEUCHIK', 'JENIS_KELAMIN', 'PENDIDIKAN', 'JABATAN', 'NO_HP']
        st.dataframe(filtered_df[display_cols], use_container_width=True, hide_index=True, height=300)
        
        st.markdown("---")
        
        # Edit Form
        if len(filtered_df) > 0:
            st.markdown("##### ✏️ Form Edit Geuchik")
            edit_idx = st.selectbox(
                "Pilih Geuchik untuk diedit",
                filtered_df.index.tolist(),
                format_func=lambda x: f"{filtered_df.loc[x, 'GAMPONG']} - {filtered_df.loc[x, 'NAMA_GEUCHIK']}",
                key="edit_geuchik_idx"
            )
            
            if edit_idx is not None:
                row = st.session_state.data_geuchik.loc[edit_idx]
                
                with st.form("form_edit_geuchik"):
                    col1, col2, col3 = st.columns(3)
                    
                    with col1:
                        edit_nama = st.text_input("Nama Lengkap", value=str(row['NAMA_GEUCHIK']) if pd.notna(row['NAMA_GEUCHIK']) else '')
                        edit_jk = st.selectbox("Jenis Kelamin", ['', 'L', 'P'], index=0 if pd.isna(row['JENIS_KELAMIN']) else (['', 'L', 'P'].index(str(row['JENIS_KELAMIN'])) if str(row['JENIS_KELAMIN']) in ['L', 'P'] else 0))
                        pendidikan_options = ['', 'SD', 'SMP', 'SMA', 'D3', 'D4', 'S1', 'S2', 'S3']
                        current_pendidikan = str(row['PENDIDIKAN']).upper() if pd.notna(row['PENDIDIKAN']) and row['PENDIDIKAN'] != '' else ''
                        pendidikan_index = pendidikan_options.index(current_pendidikan) if current_pendidikan in pendidikan_options else 0
                        edit_pendidikan = st.selectbox("Pendidikan", pendidikan_options, index=pendidikan_index)
                    
                    with col2:
                        edit_tgl = st.text_input("Tgl Lahir", value=str(row['TGL_LAHIR']) if pd.notna(row['TGL_LAHIR']) else '')
                        edit_bln = st.text_input("Bln Lahir", value=str(row['BLN_LAHIR']) if pd.notna(row['BLN_LAHIR']) else '')
                        edit_thn = st.text_input("Thn Lahir", value=str(row['THN_LAHIR']) if pd.notna(row['THN_LAHIR']) else '')
                    
                    with col3:
                        edit_sk_no = st.text_input("No. SK", value=str(row['SK_NOMOR']) if pd.notna(row['SK_NOMOR']) else '')
                        edit_sk_tgl = st.text_input("Tgl SK", value=str(row['SK_TANGGAL']) if pd.notna(row['SK_TANGGAL']) else '')
                        edit_hp = st.text_input("No. HP", value=str(row['NO_HP']) if pd.notna(row['NO_HP']) else '')
                    
                    current_jabatan = str(row['JABATAN']) if pd.notna(row['JABATAN']) else 'KEPALA DESA'
                    jabatan_index = JABATAN_OPTIONS.index(current_jabatan) if current_jabatan in JABATAN_OPTIONS else 0
                    edit_jabatan = st.selectbox("Jabatan", JABATAN_OPTIONS, index=jabatan_index)
                    
                    submitted = st.form_submit_button("💾 Simpan Perubahan", use_container_width=True)
                    
                    if submitted:
                        old_gampong = st.session_state.data_geuchik.loc[edit_idx, 'GAMPONG']
                        
                        st.session_state.data_geuchik.loc[edit_idx, 'NAMA_GEUCHIK'] = format_name_with_titles(edit_nama)
                        st.session_state.data_geuchik.loc[edit_idx, 'JENIS_KELAMIN'] = edit_jk
                        st.session_state.data_geuchik.loc[edit_idx, 'PENDIDIKAN'] = edit_pendidikan.upper() if edit_pendidikan else ''
                        st.session_state.data_geuchik.loc[edit_idx, 'TGL_LAHIR'] = edit_tgl
                        st.session_state.data_geuchik.loc[edit_idx, 'BLN_LAHIR'] = edit_bln
                        st.session_state.data_geuchik.loc[edit_idx, 'THN_LAHIR'] = edit_thn
                        st.session_state.data_geuchik.loc[edit_idx, 'SK_NOMOR'] = edit_sk_no.upper() if edit_sk_no else ''
                        st.session_state.data_geuchik.loc[edit_idx, 'SK_TANGGAL'] = edit_sk_tgl
                        st.session_state.data_geuchik.loc[edit_idx, 'NO_HP'] = edit_hp
                        st.session_state.data_geuchik.loc[edit_idx, 'JABATAN'] = edit_jabatan
                        
                        # Sync to gampong data
                        mask = st.session_state.data_gampong['GAMPONG'] == old_gampong
                        if mask.any():
                            st.session_state.data_gampong.loc[mask, 'NAMA GEUCHIK'] = format_name_with_titles(edit_nama)
                        
                        # Save to Excel file for persistence
                        success, message = save_to_excel(st.session_state.data_gampong, st.session_state.data_geuchik)
                        if success:
                            st.success(f"✅ {message}")
                            st.rerun()
                        else:
                            st.error(f"❌ {message}")
    
    elif edit_menu == "Edit Data Camat":
        st.markdown("#### 👔 Edit Data Camat")
        
        df = st.session_state.data_gampong.copy()
        
        # Get unique Camat data
        camat_df = df[['KECAMATAN', 'NAMA CAMAT']].drop_duplicates().reset_index(drop=True)
        
        # Filters
        col1, col2 = st.columns(2)
        
        with col1:
            kecamatan_list = ['Semua'] + sorted(camat_df['KECAMATAN'].dropna().unique().tolist())
            filter_kec = st.selectbox("🏢 Filter Kecamatan", kecamatan_list, key="edit_camat_kec")
        
        with col2:
            search_camat = st.text_input("🔍 Cari Nama Camat", placeholder="Ketik nama...", key="edit_camat_search")
        
        # Apply filters
        filtered_camat = camat_df.copy()
        if filter_kec != 'Semua':
            filtered_camat = filtered_camat[filtered_camat['KECAMATAN'] == filter_kec]
        if search_camat:
            filtered_camat = filtered_camat[filtered_camat['NAMA CAMAT'].astype(str).str.contains(search_camat, case=False, na=False)]
        
        st.markdown(f"**Menampilkan {len(filtered_camat)} dari {len(camat_df)} data Camat**")
        
        # Display data
        st.dataframe(filtered_camat, use_container_width=True, hide_index=True, height=200)
        
        st.markdown("---")
        
        # Edit Form
        if len(filtered_camat) > 0:
            st.markdown("##### ✏️ Form Edit Camat")
            edit_kec = st.selectbox(
                "Pilih Kecamatan",
                filtered_camat['KECAMATAN'].tolist(),
                format_func=lambda x: f"{x} - {filtered_camat[filtered_camat['KECAMATAN'] == x]['NAMA CAMAT'].values[0]}",
                key="edit_camat_select"
            )
            
            if edit_kec:
                current_camat = df[df['KECAMATAN'] == edit_kec]['NAMA CAMAT'].iloc[0]
                
                with st.form("form_edit_camat"):
                    new_camat = st.text_input("Nama Camat Baru", value=current_camat)
                    
                    submitted = st.form_submit_button("💾 Simpan Perubahan", use_container_width=True)
                    
                    if submitted:
                        # Update all rows with this Kecamatan
                        mask = st.session_state.data_gampong['KECAMATAN'] == edit_kec
                        st.session_state.data_gampong.loc[mask, 'NAMA CAMAT'] = format_name_with_titles(new_camat)
                        
                        # Save to Excel file for persistence
                        success, message = save_to_excel(st.session_state.data_gampong, st.session_state.data_geuchik)
                        if success:
                            st.success(f"✅ Data Camat untuk Kecamatan {edit_kec} berhasil diupdate! {message}")
                            st.rerun()
                        else:
                            st.error(f"❌ {message}")
    
    elif edit_menu == "Edit Data Mukim":
        st.markdown("#### 🏛️ Edit Data Mukim")
        
        df = st.session_state.data_gampong.copy()
        
        # Get unique Mukim data
        mukim_df = df[['KECAMATAN', 'KEMUKIMAN', 'NAMA MUKIM']].drop_duplicates().reset_index(drop=True)
        
        # Filters
        col1, col2, col3 = st.columns(3)
        
        with col1:
            kecamatan_list = ['Semua'] + sorted(mukim_df['KECAMATAN'].dropna().unique().tolist())
            filter_kec = st.selectbox("🏢 Filter Kecamatan", kecamatan_list, key="edit_mukim_kec")
        
        with col2:
            if filter_kec != 'Semua':
                kemukiman_list = ['Semua'] + sorted(mukim_df[mukim_df['KECAMATAN'] == filter_kec]['KEMUKIMAN'].dropna().unique().tolist())
            else:
                kemukiman_list = ['Semua'] + sorted(mukim_df['KEMUKIMAN'].dropna().unique().tolist())
            filter_kem = st.selectbox("🏛️ Filter Kemukiman", kemukiman_list, key="edit_mukim_kem")
        
        with col3:
            search_mukim = st.text_input("🔍 Cari Nama Mukim", placeholder="Ketik nama...", key="edit_mukim_search")
        
        # Apply filters
        filtered_mukim = mukim_df.copy()
        if filter_kec != 'Semua':
            filtered_mukim = filtered_mukim[filtered_mukim['KECAMATAN'] == filter_kec]
        if filter_kem != 'Semua':
            filtered_mukim = filtered_mukim[filtered_mukim['KEMUKIMAN'] == filter_kem]
        if search_mukim:
            filtered_mukim = filtered_mukim[filtered_mukim['NAMA MUKIM'].astype(str).str.contains(search_mukim, case=False, na=False)]
        
        st.markdown(f"**Menampilkan {len(filtered_mukim)} dari {len(mukim_df)} data Mukim**")
        
        # Display data
        st.dataframe(filtered_mukim, use_container_width=True, hide_index=True, height=250)
        
        st.markdown("---")
        
        # Edit Form
        if len(filtered_mukim) > 0:
            st.markdown("##### ✏️ Form Edit Mukim")
            edit_idx = st.selectbox(
                "Pilih Kemukiman",
                filtered_mukim.index.tolist(),
                format_func=lambda x: f"{filtered_mukim.loc[x, 'KEMUKIMAN']} ({filtered_mukim.loc[x, 'KECAMATAN']}) - {filtered_mukim.loc[x, 'NAMA MUKIM']}",
                key="edit_mukim_select"
            )
            
            if edit_idx is not None:
                row = filtered_mukim.loc[edit_idx]
                current_kec = row['KECAMATAN']
                current_kem = row['KEMUKIMAN']
                current_mukim = row['NAMA MUKIM']
                
                with st.form("form_edit_mukim"):
                    new_mukim = st.text_input("Nama Mukim Baru", value=current_mukim)
                    
                    submitted = st.form_submit_button("💾 Simpan Perubahan", use_container_width=True)
                    
                    if submitted:
                        # Update all rows with this Kemukiman
                        mask = (st.session_state.data_gampong['KECAMATAN'] == current_kec) & (st.session_state.data_gampong['KEMUKIMAN'] == current_kem)
                        st.session_state.data_gampong.loc[mask, 'NAMA MUKIM'] = format_name_with_titles(new_mukim)
                        
                        # Save to Excel file for persistence
                        success, message = save_to_excel(st.session_state.data_gampong, st.session_state.data_geuchik)
                        if success:
                            st.success(f"✅ Data Mukim untuk Kemukiman {current_kem} berhasil diupdate! {message}")
                            st.rerun()
                        else:
                            st.error(f"❌ {message}")

# Footer
st.markdown("---")
st.markdown("""
<div style="text-align: center; color: #666; padding: 1rem;">
    <p>🏘️ Sistem Manajemen Data Gampong - DPMG Kota Langsa © 2026</p>
</div>
""", unsafe_allow_html=True)
