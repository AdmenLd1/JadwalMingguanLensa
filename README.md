# Jadwal Mingguan Pegawai — Puskesmas Lendah I

Frontend GitHub Pages memakai backend Google Apps Script dan database Google Sheets/Drive. `index.html` berasal dari `Index.html` asli; hanya loader bridge ditambahkan. Tampilan tidak didesain ulang.

## Isi
- `index.html`: frontend asli.
- `backend/Code.gs`: seluruh backend lama + dispatcher bridge.
- `backend/Bridge.html`: iframe bridge.
- `assets/js/config.js`: URL deployment GAS.
- `assets/js/gas-bridge.js`: adapter kompatibilitas `google.script.run`.

## Setup backend GAS
1. Buat project Apps Script baru.
2. Salin `backend/Code.gs` ke file `Code.gs`.
3. Buat file HTML bernama `Bridge`, lalu salin `backend/Bridge.html`.
4. Pada **Project Settings → Script Properties**, atur:
   - `SPREADSHEET_ID` — ID spreadsheet database portal.
   - `ADMIN_PASSWORD` — password admin yang dipilih pengelola.
   - `MASTER_EMPLOYEE_SPREADSHEET_ID` — ID spreadsheet master pegawai.
   - `SUKET_TEMPLATE_FILE_ID` — ID file template SUKET.
   - `SUKET_NATIVE_TEMPLATE_ID` — jika template Google Docs native sudah dikonfigurasi.
   - `REKAP_CUTI_MASTER_ID` — ID spreadsheet master rekap cuti.
   - `SUKET_TJ_TEMPLATE_ID_V2` dan `SUKET_GANGGUAN_TEMPLATE_ID_V2` — ID dokumen template SUKET Turun Jaga dan Gangguan Sistem.
   - Folder modul sesuai project lama: `TJ_PRESENSI_ROOT_FOLDER_ID`, `TJ_PRESENSI_PHOTO_FOLDER_ID`, `TJ_PRESENSI_SIGNATURE_FOLDER_ID`, `TJ_SUKET_DOC_FOLDER_ID`, dan `TJ_SUKET_PDF_FOLDER_ID`.
   - `AGENT_API_KEY` jika AI Agent akan digunakan.
5. Berikan akses yang sesuai kepada akun pemilik/deployment untuk spreadsheet master dan folder/file Drive.
6. Deploy sebagai **Web app**, Execute as **Me**. Atur akses agar pegawai yang dituju dapat memuat bridge.
7. Salin URL deployment, tambahkan `?bridge=1`, lalu isi `GAS_BRIDGE_URL` di `assets/js/config.js`. Jangan masukkan password atau API key ke file frontend.
8. Deploy ulang setiap kali backend berubah.

## GitHub Pages
Buka **Settings → Pages → Deploy from a branch**, pilih branch `main` dan folder `/ (root)`. URL proyek: https://admenld1.github.io/JadwalMingguanLensa/

## Keamanan & pengujian
ID spreadsheet/master/template dan password admin sudah dipindahkan dari source publik ke Script Properties. Jika `ADMIN_PASSWORD` belum diisi, login admin gagal secara aman. Bridge menerima pesan hanya dari origin `https://admenld1.github.io` dan hanya meneruskan fungsi yang masuk allowlist. Uji seluruh alur, khususnya upload foto/tanda tangan, pembuatan PDF, hak akses Drive, SUKET, presensi, dan rekap cuti sebelum portal baru digunakan operasional.
