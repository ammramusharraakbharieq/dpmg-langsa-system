"""
Google Sheets Handler untuk Sistem Manajemen Data Gampong DPMG Langsa
Modul ini menangani koneksi dan operasi CRUD dengan Google Sheets
"""

import streamlit as st
import pandas as pd
from typing import Tuple, Optional
import gspread
from google.oauth2.service_account import Credentials

# Scopes yang diperlukan untuk Google Sheets API
SCOPES = [
    'https://www.googleapis.com/auth/spreadsheets',
    'https://www.googleapis.com/auth/drive'
]

# Nama sheets
SHEET_GAMPONG = 'Data Gampong'
SHEET_GEUCHIK = 'Data Geuchik 2026'


def get_google_credentials():
    """
    Mendapatkan credentials dari Streamlit secrets atau file lokal
    Returns: Credentials object atau None jika tidak tersedia
    """
    try:
        # Coba ambil dari Streamlit secrets (untuk deployment)
        if hasattr(st, 'secrets') and 'gcp_service_account' in st.secrets:
            credentials_dict = dict(st.secrets['gcp_service_account'])
            credentials = Credentials.from_service_account_info(
                credentials_dict,
                scopes=SCOPES
            )
            return credentials
        
        # Fallback: coba dari file lokal (untuk development)
        import os
        local_creds_path = os.path.join(
            os.path.dirname(os.path.dirname(__file__)), 
            '.streamlit', 
            'google_credentials.json'
        )
        if os.path.exists(local_creds_path):
            credentials = Credentials.from_service_account_file(
                local_creds_path,
                scopes=SCOPES
            )
            return credentials
            
    except Exception as e:
        st.warning(f"Google Sheets credentials tidak ditemukan: {e}")
    
    return None


def get_spreadsheet_id():
    """
    Mendapatkan Spreadsheet ID dari secrets atau environment
    """
    try:
        if hasattr(st, 'secrets') and 'spreadsheet_id' in st.secrets:
            return st.secrets['spreadsheet_id']
    except Exception:
        pass
    
    # Default untuk development (ganti dengan ID spreadsheet Anda)
    return None


@st.cache_resource(ttl=300)
def connect_to_sheets():
    """
    Membuat koneksi ke Google Sheets
    Returns: gspread client atau None
    """
    credentials = get_google_credentials()
    if credentials is None:
        return None
    
    try:
        client = gspread.authorize(credentials)
        return client
    except Exception as e:
        st.error(f"Gagal koneksi ke Google Sheets: {e}")
        return None


def get_spreadsheet(client, spreadsheet_id: str = None):
    """
    Mendapatkan spreadsheet object
    """
    if client is None:
        return None
    
    try:
        if spreadsheet_id is None:
            spreadsheet_id = get_spreadsheet_id()
        
        if spreadsheet_id is None:
            st.error("Spreadsheet ID tidak dikonfigurasi")
            return None
            
        return client.open_by_key(spreadsheet_id)
    except Exception as e:
        st.error(f"Gagal membuka spreadsheet: {e}")
        return None


def load_data_from_sheets() -> Tuple[Optional[pd.DataFrame], Optional[pd.DataFrame]]:
    """
    Membaca data dari Google Sheets
    Returns: Tuple (df_gampong, df_geuchik) atau (None, None) jika gagal
    """
    client = connect_to_sheets()
    if client is None:
        return None, None
    
    spreadsheet = get_spreadsheet(client)
    if spreadsheet is None:
        return None, None
    
    try:
        # Load Sheet 1: Data Gampong
        ws_gampong = spreadsheet.worksheet(SHEET_GAMPONG)
        data_gampong = ws_gampong.get_all_records()
        df_gampong = pd.DataFrame(data_gampong)
        
        # Load Sheet 2: Data Geuchik
        ws_geuchik = spreadsheet.worksheet(SHEET_GEUCHIK)
        data_geuchik = ws_geuchik.get_all_records()
        df_geuchik = pd.DataFrame(data_geuchik)
        
        return df_gampong, df_geuchik
        
    except Exception as e:
        st.error(f"Gagal membaca data dari Google Sheets: {e}")
        return None, None


def save_data_to_sheets(df_gampong: pd.DataFrame, df_geuchik: pd.DataFrame) -> Tuple[bool, str]:
    """
    Menyimpan data ke Google Sheets (overwrite semua data)
    Returns: Tuple (success, message)
    """
    client = connect_to_sheets()
    if client is None:
        return False, "Tidak dapat terhubung ke Google Sheets"
    
    spreadsheet = get_spreadsheet(client)
    if spreadsheet is None:
        return False, "Spreadsheet tidak ditemukan"
    
    try:
        # Save Sheet 1: Data Gampong
        ws_gampong = spreadsheet.worksheet(SHEET_GAMPONG)
        
        # Clear existing data
        ws_gampong.clear()
        
        # Prepare data with headers
        df_gampong_clean = df_gampong.fillna('')
        headers_gampong = df_gampong_clean.columns.tolist()
        values_gampong = [headers_gampong] + df_gampong_clean.values.tolist()
        
        # Update sheet
        ws_gampong.update('A1', values_gampong)
        
        # Save Sheet 2: Data Geuchik
        ws_geuchik = spreadsheet.worksheet(SHEET_GEUCHIK)
        
        # Clear existing data
        ws_geuchik.clear()
        
        # Prepare data with headers
        df_geuchik_clean = df_geuchik.fillna('')
        headers_geuchik = df_geuchik_clean.columns.tolist()
        values_geuchik = [headers_geuchik] + df_geuchik_clean.values.tolist()
        
        # Update sheet
        ws_geuchik.update('A1', values_geuchik)
        
        return True, "Data berhasil disimpan ke Google Sheets!"
        
    except Exception as e:
        return False, f"Gagal menyimpan ke Google Sheets: {str(e)}"


def add_row_to_sheet(sheet_name: str, row_data: dict) -> Tuple[bool, str]:
    """
    Menambah baris baru ke sheet
    """
    client = connect_to_sheets()
    if client is None:
        return False, "Tidak dapat terhubung ke Google Sheets"
    
    spreadsheet = get_spreadsheet(client)
    if spreadsheet is None:
        return False, "Spreadsheet tidak ditemukan"
    
    try:
        worksheet = spreadsheet.worksheet(sheet_name)
        
        # Get headers
        headers = worksheet.row_values(1)
        
        # Prepare row values in order of headers
        row_values = [str(row_data.get(h, '')) for h in headers]
        
        # Append row
        worksheet.append_row(row_values)
        
        return True, "Baris baru berhasil ditambahkan!"
        
    except Exception as e:
        return False, f"Gagal menambah baris: {str(e)}"


def update_row_in_sheet(sheet_name: str, row_index: int, row_data: dict) -> Tuple[bool, str]:
    """
    Update baris tertentu di sheet (row_index adalah 0-indexed dari data, bukan sheet)
    Di sheet, row 1 adalah header, jadi data dimulai dari row 2
    """
    client = connect_to_sheets()
    if client is None:
        return False, "Tidak dapat terhubung ke Google Sheets"
    
    spreadsheet = get_spreadsheet(client)
    if spreadsheet is None:
        return False, "Spreadsheet tidak ditemukan"
    
    try:
        worksheet = spreadsheet.worksheet(sheet_name)
        
        # Get headers
        headers = worksheet.row_values(1)
        
        # Sheet row (1-indexed, +2 because row 1 is header)
        sheet_row = row_index + 2
        
        # Prepare row values in order of headers
        row_values = [str(row_data.get(h, '')) for h in headers]
        
        # Update the specific row
        cell_range = f'A{sheet_row}:{chr(65 + len(headers) - 1)}{sheet_row}'
        worksheet.update(cell_range, [row_values])
        
        return True, "Data berhasil diupdate!"
        
    except Exception as e:
        return False, f"Gagal update data: {str(e)}"


def delete_row_from_sheet(sheet_name: str, row_index: int) -> Tuple[bool, str]:
    """
    Hapus baris dari sheet (row_index adalah 0-indexed dari data)
    """
    client = connect_to_sheets()
    if client is None:
        return False, "Tidak dapat terhubung ke Google Sheets"
    
    spreadsheet = get_spreadsheet(client)
    if spreadsheet is None:
        return False, "Spreadsheet tidak ditemukan"
    
    try:
        worksheet = spreadsheet.worksheet(sheet_name)
        
        # Sheet row (1-indexed, +2 because row 1 is header)
        sheet_row = row_index + 2
        
        # Delete the row
        worksheet.delete_rows(sheet_row)
        
        return True, "Baris berhasil dihapus!"
        
    except Exception as e:
        return False, f"Gagal menghapus baris: {str(e)}"


def is_google_sheets_available() -> bool:
    """
    Cek apakah Google Sheets tersedia dan terkonfigurasi
    """
    credentials = get_google_credentials()
    spreadsheet_id = get_spreadsheet_id()
    
    return credentials is not None and spreadsheet_id is not None


def initialize_sheets_from_excel(df_gampong: pd.DataFrame, df_geuchik: pd.DataFrame) -> Tuple[bool, str]:
    """
    Inisialisasi Google Sheets dengan data dari Excel (untuk migrasi awal)
    """
    if not is_google_sheets_available():
        return False, "Google Sheets tidak terkonfigurasi"
    
    return save_data_to_sheets(df_gampong, df_geuchik)
