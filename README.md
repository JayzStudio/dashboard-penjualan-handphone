# Dashboard Analisis Penjualan HP (Jayz Studio)

Aplikasi web Streamlit yang dibangun dari `coding_exam1.py`.

## Menjalankan di komputer
```
pip install -r requirements.txt
streamlit run app.py
```
Browser akan terbuka otomatis di http://localhost:8501

## Fitur
- Upload CSV / Excel milik klien; nama kolom dicocokkan otomatis (bisa diubah di sidebar)
- Pembersihan data: hapus baris kosong, hapus duplikat, buang outlier harga (IQR)
- Filter brand, storage, dan rentang harga
- Tab: Brand & Model, Warna, Storage & Harga, Kualitas Data, Data & Laporan
- Download laporan Excel (ringkasan + tabel per kategori) dan CSV data bersih
- Jika file klien punya kolom jumlah/qty, perhitungan unit memakai kolom itu; jika tidak, 1 baris = 1 unit

## Deploy gratis (link untuk klien)
1. Upload folder ini ke repo GitHub
2. Buka share.streamlit.io, lalu pilih repo dan `app.py`
3. Bagikan link-nya ke klien
