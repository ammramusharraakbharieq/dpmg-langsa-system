import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles.numbers import FORMAT_TEXT
from io import BytesIO
import os

# Path to original Excel file for reference
ORIGINAL_FILE_PATH = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'Data_Gampong_dan_Geuchik_20260125.xlsx')

def export_to_excel(df_gampong, df_geuchik):
    """
    Export data to Excel with format identical to original file
    Returns BytesIO object for download
    """
    output = BytesIO()
    wb = Workbook()
    
    # Remove default sheet
    wb.remove(wb.active)
    
    # Create Sheet 1: Data Gampong
    ws1 = wb.create_sheet("Data Gampong")
    create_data_gampong_sheet(ws1, df_gampong)
    
    # Create Sheet 2: Data Geuchik 2025
    ws2 = wb.create_sheet("Data Geuchik 2025")
    create_data_geuchik_sheet(ws2, df_geuchik)
    
    # Save to BytesIO
    wb.save(output)
    output.seek(0)
    
    return output.getvalue()

def create_data_gampong_sheet(ws, df):
    """Create Data Gampong sheet with proper formatting"""
    
    # Define styles
    header_font = Font(name='Arial', size=11, bold=True)
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    cell_font = Font(name='Arial', size=10)
    cell_alignment = Alignment(horizontal='left', vertical='center')
    center_alignment = Alignment(horizontal='center', vertical='center')
    
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Headers
    headers = ['NO', 'KECAMATAN', 'NAMA CAMAT', 'KEMUKIMAN', 'NAMA MUKIM', 'GAMPONG', 'NAMA GEUCHIK']
    
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = Font(name='Arial', size=11, bold=True, color='FFFFFF')
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border
    
    # Data rows
    for row_idx, row_data in df.iterrows():
        excel_row = row_idx + 2  # Start from row 2
        
        ws.cell(row=excel_row, column=1, value=row_data['NO']).alignment = center_alignment
        ws.cell(row=excel_row, column=2, value=row_data['KECAMATAN'])
        ws.cell(row=excel_row, column=3, value=row_data['NAMA CAMAT'])
        ws.cell(row=excel_row, column=4, value=row_data['KEMUKIMAN'])
        ws.cell(row=excel_row, column=5, value=row_data['NAMA MUKIM'])
        ws.cell(row=excel_row, column=6, value=row_data['GAMPONG'])
        ws.cell(row=excel_row, column=7, value=row_data['NAMA GEUCHIK'])
        
        # Apply styling to each cell
        for col_idx in range(1, 8):
            cell = ws.cell(row=excel_row, column=col_idx)
            cell.font = cell_font
            if col_idx != 1:
                cell.alignment = cell_alignment
            cell.border = thin_border
    
    # Set column widths
    column_widths = [5, 18, 30, 22, 20, 25, 30]
    for col_idx, width in enumerate(column_widths, 1):
        ws.column_dimensions[chr(64 + col_idx)].width = width

def create_data_geuchik_sheet(ws, df):
    """
    Create Data Geuchik 2025 sheet with format 100% identical to original
    Based on analysis of original file structure
    """
    
    # Define styles
    title_font = Font(name='Arial', size=12, bold=True)
    header_font = Font(name='Arial', size=10, bold=True)
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    subheader_fill = PatternFill(start_color='8EA9DB', end_color='8EA9DB', fill_type='solid')
    number_fill = PatternFill(start_color='D9E2F3', end_color='D9E2F3', fill_type='solid')
    
    header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell_font = Font(name='Arial', size=9)
    cell_alignment = Alignment(horizontal='left', vertical='center')
    center_alignment = Alignment(horizontal='center', vertical='center')
    
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # ===== ROW 1: Title =====
    ws.merge_cells('A1:R1')
    title_cell = ws.cell(row=1, column=1, value='FORMAT PENDATAAN KEPALA DESA')
    title_cell.font = title_font
    title_cell.alignment = Alignment(horizontal='center', vertical='center')
    title_cell.border = thin_border
    
    # Apply border to merged title cells
    for col in range(1, 19):
        ws.cell(row=1, column=col).border = thin_border
    
    # ===== ROW 2: Main Headers =====
    # Merged cells based on original file analysis
    
    # A2:B2 - PROVINSI
    ws.merge_cells('A2:B2')
    cell = ws.cell(row=2, column=1, value='PROVINSI')
    cell.font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border
    ws.cell(row=2, column=2).border = thin_border
    
    # C2:D2 - KABUPATEN/KOTA
    ws.merge_cells('C2:D2')
    cell = ws.cell(row=2, column=3, value='KABUPATEN/KOTA')
    cell.font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border
    ws.cell(row=2, column=4).border = thin_border
    
    # E2:F2 - KECAMATAN
    ws.merge_cells('E2:F2')
    cell = ws.cell(row=2, column=5, value='KECAMATAN')
    cell.font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border
    ws.cell(row=2, column=6).border = thin_border
    
    # G2:H2 - DESA
    ws.merge_cells('G2:H2')
    cell = ws.cell(row=2, column=7, value='DESA')
    cell.font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border
    ws.cell(row=2, column=8).border = thin_border
    
    # I2:I3 - NAMA LENGKAP (merged vertically)
    ws.merge_cells('I2:I3')
    cell = ws.cell(row=2, column=9, value='NAMA\nLENGKAP')
    cell.font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border
    ws.cell(row=3, column=9).border = thin_border
    
    # J2:L2 - KELAHIRAN
    ws.merge_cells('J2:L2')
    cell = ws.cell(row=2, column=10, value='KELAHIRAN')
    cell.font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border
    ws.cell(row=2, column=11).border = thin_border
    ws.cell(row=2, column=12).border = thin_border
    
    # M2:M3 - JENIS KELAMIN (merged vertically)
    ws.merge_cells('M2:M3')
    cell = ws.cell(row=2, column=13, value='JENIS\nKELAMIN')
    cell.font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border
    ws.cell(row=3, column=13).border = thin_border
    
    # N2:N3 - PENDIDIKAN (merged vertically)
    ws.merge_cells('N2:N3')
    cell = ws.cell(row=2, column=14, value='PENDIDIKAN')
    cell.font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border
    ws.cell(row=3, column=14).border = thin_border
    
    # O2:P2 - SK PENGANGKATAN
    ws.merge_cells('O2:P2')
    cell = ws.cell(row=2, column=15, value='SK PENGANGKATAN')
    cell.font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border
    ws.cell(row=2, column=16).border = thin_border
    
    # Q2:Q3 - JABATAN (merged vertically)
    ws.merge_cells('Q2:Q3')
    cell = ws.cell(row=2, column=17, value='JABATAN')
    cell.font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border
    ws.cell(row=3, column=17).border = thin_border
    
    # R2:R3 - NO HP (merged vertically)
    ws.merge_cells('R2:R3')
    cell = ws.cell(row=2, column=18, value='NO HP')
    cell.font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border
    ws.cell(row=3, column=18).border = thin_border
    
    # ===== ROW 3: Sub headers =====
    sub_headers = {
        1: 'NO', 2: 'NAMA',  # PROVINSI
        3: 'NO', 4: 'NAMA',  # KABUPATEN/KOTA
        5: 'NO', 6: 'NAMA',  # KECAMATAN
        7: 'NO', 8: 'NAMA',  # DESA
        # 9: merged from row 2
        10: 'TGL', 11: 'BLN', 12: 'THN',  # KELAHIRAN
        # 13, 14, 17, 18: merged from row 2
        15: 'NOMOR', 16: 'TANGGAL'  # SK PENGANGKATAN
    }
    
    for col_idx, text in sub_headers.items():
        cell = ws.cell(row=3, column=col_idx, value=text)
        cell.font = Font(name='Arial', size=9, bold=True)
        cell.fill = subheader_fill
        cell.alignment = header_alignment
        cell.border = thin_border
    
    # ===== ROW 4: Column numbers =====
    for col_idx in range(1, 19):
        cell = ws.cell(row=4, column=col_idx, value=str(col_idx))
        cell.font = Font(name='Arial', size=8)
        cell.fill = number_fill
        cell.alignment = center_alignment
        cell.border = thin_border
    
    # ===== DATA ROWS (starting from row 5) =====
    for row_idx, row_data in df.iterrows():
        excel_row = row_idx + 5
        
        # Column mapping based on original file structure:
        # A(1): KODE_PROV, B(2): PROVINSI
        # C(3): KODE_KAB, D(4): KAB_KOTA
        # E(5): KODE_KEC, F(6): KECAMATAN
        # G(7): KODE_DESA, H(8): GAMPONG
        # I(9): NAMA_GEUCHIK
        # J(10): TGL_LAHIR, K(11): BLN_LAHIR, L(12): THN_LAHIR
        # M(13): JENIS_KELAMIN
        # N(14): PENDIDIKAN
        # O(15): SK_NOMOR, P(16): SK_TANGGAL
        # Q(17): JABATAN
        # R(18): NO_HP
        
        ws.cell(row=excel_row, column=1, value=row_data.get('KODE_PROV', 11))
        ws.cell(row=excel_row, column=2, value=row_data.get('PROVINSI', 'ACEH'))
        ws.cell(row=excel_row, column=3, value=row_data.get('KODE_KAB', '11.74'))
        ws.cell(row=excel_row, column=4, value=row_data.get('KAB_KOTA', 'LANGSA'))
        ws.cell(row=excel_row, column=5, value=row_data.get('KODE_KEC', ''))
        ws.cell(row=excel_row, column=6, value=row_data.get('KECAMATAN', ''))
        ws.cell(row=excel_row, column=7, value=row_data.get('KODE_DESA', ''))
        ws.cell(row=excel_row, column=8, value=row_data.get('GAMPONG', ''))
        ws.cell(row=excel_row, column=9, value=row_data.get('NAMA_GEUCHIK', ''))
        ws.cell(row=excel_row, column=10, value=row_data.get('TGL_LAHIR', ''))
        ws.cell(row=excel_row, column=11, value=row_data.get('BLN_LAHIR', ''))
        ws.cell(row=excel_row, column=12, value=row_data.get('THN_LAHIR', ''))
        ws.cell(row=excel_row, column=13, value=row_data.get('JENIS_KELAMIN', ''))
        ws.cell(row=excel_row, column=14, value=row_data.get('PENDIDIKAN', ''))
        ws.cell(row=excel_row, column=15, value=row_data.get('SK_NOMOR', ''))
        ws.cell(row=excel_row, column=16, value=row_data.get('SK_TANGGAL', ''))
        ws.cell(row=excel_row, column=17, value=row_data.get('JABATAN', ''))
        
        # NO_HP - store as text to preserve leading zeros
        no_hp = row_data.get('NO_HP', '')
        if no_hp != '' and pd.notna(no_hp):
            # Convert to string and ensure leading zero is preserved
            no_hp_str = str(no_hp)
            # If it's a float like 81370168278.0, convert properly
            if '.' in no_hp_str:
                no_hp_str = no_hp_str.split('.')[0]
            # Add leading zero if missing and looks like Indonesian phone number
            if no_hp_str and not no_hp_str.startswith('0') and len(no_hp_str) >= 10:
                no_hp_str = '0' + no_hp_str
            hp_cell = ws.cell(row=excel_row, column=18, value=no_hp_str)
        else:
            hp_cell = ws.cell(row=excel_row, column=18, value='')
        hp_cell.number_format = FORMAT_TEXT  # Format as text
        
        # Apply styling to each cell
        for col_idx in range(1, 19):
            cell = ws.cell(row=excel_row, column=col_idx)
            cell.font = cell_font
            cell.border = thin_border
            # Center alignment for code columns and date columns
            if col_idx in [1, 3, 5, 7, 10, 11, 12, 13]:
                cell.alignment = center_alignment
            else:
                cell.alignment = cell_alignment
    
    # ===== Set column widths =====
    column_widths = {
        'A': 4, 'B': 8, 'C': 6, 'D': 10, 'E': 6, 'F': 15,
        'G': 6, 'H': 22, 'I': 28, 'J': 5, 'K': 5, 'L': 6,
        'M': 5, 'N': 12, 'O': 18, 'P': 12, 'Q': 15, 'R': 15
    }
    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width
    
    # Set row heights
    ws.row_dimensions[1].height = 20
    ws.row_dimensions[2].height = 30
    ws.row_dimensions[3].height = 18
    ws.row_dimensions[4].height = 15

def export_to_excel_file(df_gampong, df_geuchik, filename):
    """
    Export data to Excel file on disk
    """
    excel_data = export_to_excel(df_gampong, df_geuchik)
    with open(filename, 'wb') as f:
        f.write(excel_data)
    return filename
