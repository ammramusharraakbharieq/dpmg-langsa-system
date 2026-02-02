# Sistem Manajemen Data Gampong - DPMG Kota Langsa

Sistem informasi untuk mengelola data Gampong, Geuchik, Camat, dan Mukim di Kota Langsa, Provinsi Aceh.

## 🌟 Fitur

- 📊 **Dashboard** - Visualisasi statistik data gampong
- 📋 **Data Gampong** - Kelola data gampong dan kemukiman
- 👤 **Data Geuchik** - Kelola data geuchik dengan detail lengkap
- ✏️ **Edit Data** - Edit data Geuchik, Camat, dan Mukim
- 📥 **Export Excel** - Export data ke file Excel

## 🚀 Cara Menjalankan

### Development (Lokal)

```bash
# Install dependencies
pip install -r requirements.txt

# Jalankan aplikasi
streamlit run app.py
```

### Production (Streamlit Cloud)

Lihat panduan lengkap di file `SETUP_GOOGLE_SHEETS.md`.

## 📁 Struktur File

```
Project_DPMG_Langsa/
├── app.py                  # Aplikasi utama Streamlit
├── requirements.txt        # Dependencies Python
├── SETUP_GOOGLE_SHEETS.md  # Panduan setup Google Sheets
├── utils/
│   ├── __init__.py
│   ├── data_handler.py         # Handler data (Excel/Google Sheets)
│   ├── excel_exporter.py       # Export ke Excel
│   └── google_sheets_handler.py # Integrasi Google Sheets API
├── .streamlit/
│   └── secrets.toml.example    # Template konfigurasi secrets
└── Data_Gampong_dan_Geuchik_20260125.xlsx  # Data awal
```

## 🔧 Konfigurasi

### Untuk Development
Aplikasi akan menggunakan file Excel lokal sebagai database.

### Untuk Production (Cloud)
Aplikasi akan menggunakan Google Sheets sebagai database. Ikuti panduan di `SETUP_GOOGLE_SHEETS.md`.

## 📋 Requirements

- Python 3.8+
- Streamlit
- Pandas
- OpenPyXL
- Plotly
- gspread
- google-auth

## 📞 Kontak

Dinas Pemberdayaan Masyarakat dan Gampong (DPMG)
Kota Langsa, Provinsi Aceh
