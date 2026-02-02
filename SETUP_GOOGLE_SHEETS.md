# Panduan Setup Google Sheets untuk DPMG Langsa

## Langkah 1: Buat Google Cloud Project

1. Buka [Google Cloud Console](https://console.cloud.google.com/)
2. Klik tombol **"Select a project"** di bagian atas
3. Klik **"New Project"**
4. Masukkan nama project: `DPMG-Langsa-System`
5. Klik **"Create"** dan tunggu beberapa detik

## Langkah 2: Aktifkan API

1. Di menu sebelah kiri, pilih **"APIs & Services"** > **"Library"**
2. Cari **"Google Sheets API"** dan klik
3. Klik tombol **"Enable"**
4. Kembali ke Library, cari **"Google Drive API"** dan klik
5. Klik tombol **"Enable"**

## Langkah 3: Buat Service Account

1. Di menu sebelah kiri, pilih **"APIs & Services"** > **"Credentials"**
2. Klik **"Create Credentials"** > **"Service Account"**
3. Masukkan:
   - Service account name: `dpmg-langsa-service`
   - Service account ID: (otomatis terisi)
   - Description: `Service account untuk sistem DPMG Langsa`
4. Klik **"Create and Continue"**
5. Klik **"Done"** (skip role selection)

## Langkah 4: Download Credentials JSON

1. Di halaman Credentials, klik nama service account yang baru dibuat
2. Pilih tab **"Keys"**
3. Klik **"Add Key"** > **"Create new key"**
4. Pilih format **"JSON"**
5. Klik **"Create"**
6. File JSON akan otomatis terdownload - **SIMPAN FILE INI DENGAN AMAN!**

## Langkah 5: Buat Google Sheets

1. Buka [Google Sheets](https://sheets.google.com)
2. Klik **"+ Blank"** untuk buat spreadsheet baru
3. Beri nama: `Data_DPMG_Langsa`
4. Buat 2 sheet dengan cara:
   - Klik kanan tab "Sheet1" > **"Rename"** > ketik `Data Gampong`
   - Klik tombol **"+"** di samping tab untuk tambah sheet baru
   - Rename sheet baru menjadi `Data Geuchik 2026`

## Langkah 6: Share Spreadsheet ke Service Account

1. Buka file JSON yang didownload tadi
2. Cari baris `"client_email"` - copy email-nya (contoh: `dpmg-langsa-service@nama-project.iam.gserviceaccount.com`)
3. Di Google Sheets, klik tombol **"Share"** (pojok kanan atas)
4. Paste email service account
5. Pilih akses **"Editor"**
6. Klik **"Send"** (tanpa notify)

## Langkah 7: Salin Spreadsheet ID

1. Lihat URL spreadsheet Anda, contoh:
   ```
   https://docs.google.com/spreadsheets/d/1ABCdefghIJKLmnop123456789/edit
   ```
2. Bagian `1ABCdefghIJKLmnop123456789` adalah **Spreadsheet ID**
3. Catat ID ini untuk digunakan nanti

## Langkah 8: Deploy ke Streamlit Cloud

1. Push kode ke GitHub repository
2. Buka [Streamlit Cloud](https://share.streamlit.io/)
3. Login dengan GitHub
4. Klik **"New app"**
5. Pilih repository dan branch
6. Main file path: `app.py`
7. Klik **"Deploy!"**

## Langkah 9: Konfigurasi Secrets di Streamlit Cloud

1. Setelah app deployed, klik **"Settings"** > **"Secrets"**
2. Paste konfigurasi berikut:

```toml
spreadsheet_id = "SPREADSHEET_ID_ANDA_DISINI"

[gcp_service_account]
# Paste isi dari file JSON credentials di sini
type = "service_account"
project_id = "..."
private_key_id = "..."
private_key = "..."
client_email = "..."
# ... (semua field dari file JSON)
```

3. Klik **"Save"**
4. App akan otomatis restart

## Selesai!

Setelah semua langkah di atas selesai, sistem DPMG Langsa akan:
- ✅ Dapat diakses oleh semua pegawai via URL Streamlit
- ✅ Data tersimpan permanen di Google Sheets
- ✅ Semua perubahan data langsung sync ke cloud
- ✅ Export Excel tetap berfungsi
