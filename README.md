# Sistem Informasi Manajemen Stok Gudang GRC

Aplikasi berbasis Web (**Python Flask + SQLite**) untuk pemantauan stok, pemetaan lokasi palet multi-gedung (Gedung, Lorong, Baris, Tingkat), pemindaian **QR Code**, dan ekspor laporan inventori ke **Microsoft Excel (`.xlsx`)**.

## Fitur Utama
- **Pemetaan Lokasi Gudang Presisi:** Pemantauan kapasitas slot palet lintas gedung (`A–G`), lorong, baris, dan tingkat dengan indikator warna okupansi (*Kosong*, *Sedikit*, *Sedang*, *Penuh*).
- **Pemindaian QR Code:** Integrasi `html5-qrcode` untuk pencatatan keluar-masuk barang secara cepat melalui kamera.
- **Ekspor Laporan Excel:** Pembuatan laporan stok rapi menggunakan `openpyxl`.
- **Autentikasi Keamanan:** Manajemen sesi pengguna dengan *password hashing* (`Werkzeug`).

## Cara Menjalankan
```bash
pip install -r requirements.txt
python app.py
```

## Pembuat
**Muhamad Irpan Perdiansah** — Rekayasa Industri
