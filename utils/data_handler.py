import pandas as pd
import os
import re

# Path to original Excel file
EXCEL_FILE_PATH = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'Data_Gampong_dan_Geuchik_20260125.xlsx')

# Mapping kecamatan ke nomor
KECAMATAN_KODE = {
    'LANGSA KOTA': 1,
    'LANGSA BARAT': 2,
    'LANGSA TIMUR': 3,
    'LANGSA BARO': 4,
    'LANGSA LAMA': 5
}

def fix_gampong_name(name):
    """Fix typo in gampong name: BATE PUTEH -> BATEE PUTEH"""
    if pd.isna(name) or name == '':
        return name
    name_str = str(name).upper()
    if name_str == 'BATE PUTEH':
        return 'BATEE PUTEH'
    return name_str

# Academic titles that should preserve their formatting
ACADEMIC_TITLES = [
    'S.Sos', 'S.Sos.I', 'S.STP', 'S.Tr.IP', 'S.Tr.Ip', 'S.KOM', 'S.Kom', 'S.E', 'SE', 
    'S.H', 'SH', 'S.Pd', 'S.Ag', 'S.IP', 'S.I.Kom', 'S.T', 'ST', 'S.Si', 'S.Hut',
    'M.M', 'MM', 'M.Si', 'MSI', 'M.Pd', 'M.H', 'MH', 'M.Kom', 'M.A', 'MA', 'MAP',
    'M.Sc', 'MSP', 'M.AP', 'M.Si', 'M.Kes', 'M.Ag',
    'Dr', 'DR', 'Drs', 'DRS', 'Ir', 'IR', 'Prof', 'PROF',
    'H', 'Hj', 'HJ', 'T', 'Tgk', 'TGK', 'Teuku', 'Cut',
    'S.SMS', 'SSTP', 'S.IP'
]

# Compile regex pattern for academic titles
TITLE_PATTERN = re.compile(
    r'\b(' + '|'.join(re.escape(title) for title in ACADEMIC_TITLES) + r')\b',
    re.IGNORECASE
)

def format_name_with_titles(name):
    """
    Convert name to uppercase while preserving proper formatting for academic titles
    Example: "muhammad hatta, s.sos" -> "MUHAMMAD HATTA, S.Sos"
    """
    if pd.isna(name) or name == '':
        return name
    
    name = str(name)
    
    # First, convert everything to uppercase
    result = name.upper()
    
    # Dictionary for title replacements (uppercase key -> proper case value)
    title_replacements = {
        'S.SOS.I': 'S.Sos.I',
        'S.SOS': 'S.Sos',
        'S.STP': 'S.STP',
        'S.TR.IP': 'S.Tr.IP',
        'S.KOM': 'S.Kom',
        'S.E': 'SE',
        'S.H': 'SH',
        'S.PD': 'S.Pd',
        'S.AG': 'S.Ag',
        'S.IP': 'S.IP',
        'S.I.KOM': 'S.I.Kom',
        'S.T': 'ST',
        'S.SI': 'S.Si',
        'S.HUT': 'S.Hut',
        'M.M': 'MM',
        'M.SI': 'M.Si',
        'MSI': 'M.Si',
        'M.PD': 'M.Pd',
        'M.H': 'MH',
        'M.KOM': 'M.Kom',
        'M.A': 'MA',
        'M.SC': 'M.Sc',
        'M.AP': 'MAP',
        'M.KES': 'M.Kes',
        'M.AG': 'M.Ag',
        'DRS': 'Drs',
        'PROF': 'Prof',
        'S.SMS': 'S.SMS',
        'SSTP': 'SSTP',
        'TGK': 'Tgk',
        'TEUKU': 'Teuku',
        'CUT': 'Cut',
        # Common patterns
        ', S.SOS.I': ', S.Sos.I',
        ', S.SOS': ', S.Sos',
        ', S.STP': ', S.STP',
        ', S.TR.IP': ', S.Tr.IP',
        ', S.KOM': ', S.Kom',
        ', SE': ', SE',
        ', SH': ', SH',
        ', MM': ', MM',
        ', MAP': ', MAP',
        ', MSP': ', MSP',
        ', MH': ', MH',
    }
    
    # Apply replacements
    for upper_title, proper_title in title_replacements.items():
        result = result.replace(upper_title, proper_title)
    
    return result

def capitalize_dataframe(df, name_columns):
    """
    Capitalize all text in dataframe, preserving title formatting for name columns
    """
    df_copy = df.copy()
    
    for col in df_copy.columns:
        if df_copy[col].dtype == 'object':
            if col in name_columns:
                # Apply special formatting for name columns
                df_copy[col] = df_copy[col].apply(format_name_with_titles)
            else:
                # Simple uppercase for other columns
                df_copy[col] = df_copy[col].apply(lambda x: str(x).upper() if pd.notna(x) and x != '' else x)
    
    return df_copy

def load_data():
    """Load data from Google Sheets (if available) or Excel file"""
    # Try Google Sheets first (for cloud deployment)
    try:
        from utils.google_sheets_handler import is_google_sheets_available, load_data_from_sheets
        
        if is_google_sheets_available():
            df_gampong, df_geuchik = load_data_from_sheets()
            if df_gampong is not None and df_geuchik is not None:
                # Apply data formatting
                name_columns = ['NAMA CAMAT', 'NAMA MUKIM', 'NAMA GEUCHIK']
                df_gampong = capitalize_dataframe(df_gampong, name_columns)
                df_gampong['GAMPONG'] = df_gampong['GAMPONG'].apply(fix_gampong_name)
                
                if 'NAMA_GEUCHIK' in df_geuchik.columns:
                    df_geuchik['NAMA_GEUCHIK'] = df_geuchik['NAMA_GEUCHIK'].apply(format_name_with_titles)
                df_geuchik['GAMPONG'] = df_geuchik['GAMPONG'].apply(fix_gampong_name)
                
                return df_gampong, df_geuchik
    except Exception as e:
        print(f"Google Sheets not available, falling back to Excel: {e}")
    
    # Fallback to local Excel file
    try:
        # Load Sheet 1: Data Gampong
        df_gampong = pd.read_excel(EXCEL_FILE_PATH, sheet_name='Data Gampong', header=0)
        
        # Capitalize all text with proper title formatting
        name_columns = ['NAMA CAMAT', 'NAMA MUKIM', 'NAMA GEUCHIK']
        df_gampong = capitalize_dataframe(df_gampong, name_columns)
        
        # Fix gampong name: BATE PUTEH -> BATEE PUTEH
        df_gampong['GAMPONG'] = df_gampong['GAMPONG'].apply(fix_gampong_name)
        
        # Try to load Sheet 2 from Excel first (to preserve saved data)
        try:
            df_geuchik = pd.read_excel(EXCEL_FILE_PATH, sheet_name='Data Geuchik 2026', header=0)
            # Fix gampong names in geuchik data too
            df_geuchik['GAMPONG'] = df_geuchik['GAMPONG'].apply(fix_gampong_name)
            # Format names with proper title formatting
            if 'NAMA_GEUCHIK' in df_geuchik.columns:
                df_geuchik['NAMA_GEUCHIK'] = df_geuchik['NAMA_GEUCHIK'].apply(format_name_with_titles)
        except Exception:
            # If Sheet 2 doesn't exist or has issues, create from gampong data
            df_geuchik = create_geuchik_dataframe(df_gampong)
        
        return df_gampong, df_geuchik
    except Exception as e:
        print(f"Error loading data: {e}")
        return create_sample_data()

def create_geuchik_dataframe(df_gampong):
    """Create geuchik DataFrame from gampong data"""
    geuchik_data = []
    
    for idx, row in df_gampong.iterrows():
        # Get kecamatan name and its code
        kecamatan = str(row['KECAMATAN']).upper() if pd.notna(row['KECAMATAN']) else ''
        kode_kec = KECAMATAN_KODE.get(kecamatan, '')
        
        # Fix gampong name (BATE PUTEH -> BATEE PUTEH)
        gampong = fix_gampong_name(row['GAMPONG'])
        
        # Desa number is sequential (1 to 66)
        kode_desa = idx + 1
        
        geuchik_row = {
            'KODE_PROV': 11,
            'PROVINSI': 'ACEH',
            'KODE_KAB': 11.74,
            'KAB_KOTA': 'LANGSA',
            'KODE_KEC': kode_kec,
            'KECAMATAN': kecamatan,
            'KODE_DESA': kode_desa,
            'GAMPONG': gampong,
            'NAMA_GEUCHIK': format_name_with_titles(row['NAMA GEUCHIK']),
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
        geuchik_data.append(geuchik_row)
    
    return pd.DataFrame(geuchik_data)

def create_sample_data():
    """Create sample data if Excel file not found"""
    gampong_data = [
        {'NO': 1, 'KECAMATAN': 'LANGSA KOTA', 'NAMA CAMAT': 'JEFFRANNY SSTP, MM', 'KEMUKIMAN': 'LANGSA KUTA', 'NAMA MUKIM': 'IMRAN, S.SMS', 'GAMPONG': 'ALUE BEURAWE', 'NAMA GEUCHIK': 'NURDIN'},
        {'NO': 2, 'KECAMATAN': 'LANGSA KOTA', 'NAMA CAMAT': 'JEFFRANNY SSTP, MM', 'KEMUKIMAN': 'LANGSA KUTA', 'NAMA MUKIM': 'IMRAN, S.SMS', 'GAMPONG': 'BLANG', 'NAMA GEUCHIK': 'JUNAIDI'},
        {'NO': 3, 'KECAMATAN': 'LANGSA KOTA', 'NAMA CAMAT': 'JEFFRANNY SSTP, MM', 'KEMUKIMAN': 'LANGSA KUTA', 'NAMA MUKIM': 'IMRAN, S.SMS', 'GAMPONG': 'TEUNGOH', 'NAMA GEUCHIK': 'SYARIFUDDIN, S.Sos.I'},
    ]
    
    df_gampong = pd.DataFrame(gampong_data)
    df_geuchik = create_geuchik_dataframe(df_gampong)
    
    return df_gampong, df_geuchik

def save_to_session(df_gampong, df_geuchik):
    """Save data to session state"""
    return df_gampong, df_geuchik

def create_backup():
    """Create a backup of the Excel file before modification"""
    import shutil
    from datetime import datetime
    
    if not os.path.exists(EXCEL_FILE_PATH):
        return None
    
    try:
        # Create backup directory if not exists
        backup_dir = os.path.join(os.path.dirname(EXCEL_FILE_PATH), 'backup')
        if not os.path.exists(backup_dir):
            os.makedirs(backup_dir)
        
        # Create backup filename with timestamp
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        backup_filename = f"backup_{timestamp}_Data_Gampong_dan_Geuchik.xlsx"
        backup_path = os.path.join(backup_dir, backup_filename)
        
        # Copy file
        shutil.copy2(EXCEL_FILE_PATH, backup_path)
        
        # Keep only last 5 backups to save space
        backup_files = sorted([f for f in os.listdir(backup_dir) if f.startswith('backup_')], reverse=True)
        for old_backup in backup_files[5:]:
            os.remove(os.path.join(backup_dir, old_backup))
        
        return backup_path
    except Exception as e:
        print(f"Warning: Could not create backup: {e}")
        return None

def save_to_excel(df_gampong, df_geuchik):
    """
    Save data to Google Sheets (if available) or local Excel file.
    Returns tuple (success: bool, message: str)
    """
    # Try Google Sheets first (for cloud deployment)
    try:
        from utils.google_sheets_handler import is_google_sheets_available, save_data_to_sheets
        
        if is_google_sheets_available():
            success, message = save_data_to_sheets(df_gampong, df_geuchik)
            return (success, message)
    except Exception as e:
        print(f"Google Sheets save failed, trying local Excel: {e}")
    
    # Fallback to local Excel file
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
        
        # Create backup before saving
        backup_path = create_backup()
        
        wb = Workbook()
        
        # ===== Sheet 1: Data Gampong =====
        ws1 = wb.active
        ws1.title = "Data Gampong"
        
        # Header style
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="1a365d", end_color="1a365d", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Write headers
        headers1 = ['NO', 'KECAMATAN', 'NAMA CAMAT', 'KEMUKIMAN', 'NAMA MUKIM', 'GAMPONG', 'NAMA GEUCHIK']
        for col, header in enumerate(headers1, 1):
            cell = ws1.cell(row=1, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = thin_border
        
        # Write data
        for row_idx, row in df_gampong.iterrows():
            for col_idx, header in enumerate(headers1):
                if header in df_gampong.columns:
                    cell = ws1.cell(row=row_idx + 2, column=col_idx + 1, value=row[header])
                    cell.border = thin_border
                    cell.alignment = Alignment(vertical="center")
        
        # Adjust column widths
        column_widths1 = [5, 15, 25, 15, 25, 20, 30]
        for col, width in enumerate(column_widths1, 1):
            ws1.column_dimensions[chr(64 + col)].width = width
        
        # ===== Sheet 2: Data Geuchik =====
        ws2 = wb.create_sheet(title="Data Geuchik 2026")
        
        # Write headers
        headers2 = list(df_geuchik.columns)
        for col, header in enumerate(headers2, 1):
            cell = ws2.cell(row=1, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = thin_border
        
        # Write data
        for row_idx, row in df_geuchik.iterrows():
            for col_idx, header in enumerate(headers2):
                value = row[header]
                # Special handling for NO_HP - preserve leading zeros
                if header == 'NO_HP' and value != '' and pd.notna(value):
                    value_str = str(value)
                    # If it's a float like 81370168278.0, convert properly
                    if '.' in value_str:
                        value_str = value_str.split('.')[0]
                    # Add leading zero if missing and looks like Indonesian phone number
                    if value_str and not value_str.startswith('0') and len(value_str) >= 10:
                        value_str = '0' + value_str
                    cell = ws2.cell(row=row_idx + 2, column=col_idx + 1, value=value_str)
                    cell.number_format = '@'  # Text format
                else:
                    cell = ws2.cell(row=row_idx + 2, column=col_idx + 1, value=value)
                cell.border = thin_border
                cell.alignment = Alignment(vertical="center")
        
        # Adjust column widths for sheet 2
        column_widths2 = [12, 10, 12, 10, 12, 18, 12, 20, 30, 10, 10, 10, 8, 12, 15, 15, 15, 15]
        for col, width in enumerate(column_widths2, 1):
            if col <= len(headers2):
                ws2.column_dimensions[chr(64 + col) if col <= 26 else 'A' + chr(64 + col - 26)].width = width
        
        # Save the file
        wb.save(EXCEL_FILE_PATH)
        
        # Verify file was saved by checking modification time
        import time
        file_mtime = os.path.getmtime(EXCEL_FILE_PATH)
        if time.time() - file_mtime > 5:  # File should be modified within last 5 seconds
            return (False, "File tidak berhasil disimpan. Periksa apakah file Excel sedang dibuka.")
        
        return (True, "Data berhasil disimpan ke file Excel!")
        
    except PermissionError:
        return (False, "Gagal menyimpan: File Excel sedang dibuka. Tutup file Excel terlebih dahulu.")
    except Exception as e:
        return (False, f"Gagal menyimpan: {str(e)}")

def get_statistics(df_gampong):
    """Get statistics from gampong data"""
    return {
        'total_gampong': len(df_gampong),
        'total_kecamatan': df_gampong['KECAMATAN'].nunique(),
        'total_kemukiman': df_gampong['KEMUKIMAN'].nunique(),
        'total_camat': df_gampong['NAMA CAMAT'].nunique(),
        'total_mukim': df_gampong['NAMA MUKIM'].nunique()
    }

def sync_gampong_to_geuchik(df_gampong, df_geuchik, gampong_name, new_geuchik_name):
    """Sync geuchik name from gampong to geuchik sheet"""
    mask = df_geuchik['GAMPONG'] == gampong_name
    if mask.any():
        df_geuchik.loc[mask, 'NAMA_GEUCHIK'] = format_name_with_titles(new_geuchik_name)
    return df_geuchik

def sync_geuchik_to_gampong(df_gampong, df_geuchik, gampong_name, new_geuchik_name):
    """Sync geuchik name from geuchik to gampong sheet"""
    mask = df_gampong['GAMPONG'] == gampong_name
    if mask.any():
        df_gampong.loc[mask, 'NAMA GEUCHIK'] = format_name_with_titles(new_geuchik_name)
    return df_gampong

# JABATAN options for dropdown
JABATAN_OPTIONS = ['KEPALA DESA', 'PJ KEPALA DESA']
