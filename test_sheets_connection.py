"""
Script untuk test koneksi Google Sheets
Jalankan: python test_sheets_connection.py
"""

import sys
sys.path.insert(0, '.')

# Load Streamlit secrets manually for testing
import toml
import os

# Read secrets
secrets_path = os.path.join('.streamlit', 'secrets.toml')
if os.path.exists(secrets_path):
    secrets = toml.load(secrets_path)
    print("✅ Secrets file loaded successfully")
else:
    print("❌ Secrets file not found")
    sys.exit(1)

# Test Google Sheets connection
try:
    import gspread
    from google.oauth2.service_account import Credentials
    
    SCOPES = [
        'https://www.googleapis.com/auth/spreadsheets',
        'https://www.googleapis.com/auth/drive'
    ]
    
    credentials_dict = secrets['gcp_service_account']
    credentials = Credentials.from_service_account_info(
        credentials_dict,
        scopes=SCOPES
    )
    print("✅ Google credentials created successfully")
    
    # Connect to Google Sheets
    client = gspread.authorize(credentials)
    print("✅ Connected to Google Sheets API")
    
    # Open spreadsheet
    spreadsheet_id = secrets['spreadsheet_id']
    spreadsheet = client.open_by_key(spreadsheet_id)
    print(f"✅ Opened spreadsheet: {spreadsheet.title}")
    
    # List all worksheets
    worksheets = spreadsheet.worksheets()
    print(f"\n📋 Sheets found ({len(worksheets)}):")
    for ws in worksheets:
        print(f"   - {ws.title} ({ws.row_count} rows x {ws.col_count} cols)")
    
    # Check for required sheets
    sheet_names = [ws.title for ws in worksheets]
    
    if 'Data Gampong' in sheet_names:
        print("\n✅ Sheet 'Data Gampong' found")
        ws = spreadsheet.worksheet('Data Gampong')
        data = ws.get_all_records()
        print(f"   Data rows: {len(data)}")
    else:
        print("\n⚠️ Sheet 'Data Gampong' NOT FOUND - Please create it")
    
    if 'Data Geuchik 2026' in sheet_names:
        print("✅ Sheet 'Data Geuchik 2026' found")
        ws = spreadsheet.worksheet('Data Geuchik 2026')
        data = ws.get_all_records()
        print(f"   Data rows: {len(data)}")
    else:
        print("⚠️ Sheet 'Data Geuchik 2026' NOT FOUND - Please create it")
    
    print("\n" + "="*50)
    print("🎉 CONNECTION TEST SUCCESSFUL!")
    print("="*50)
    
except Exception as e:
    print(f"\n❌ ERROR: {e}")
    import traceback
    traceback.print_exc()
