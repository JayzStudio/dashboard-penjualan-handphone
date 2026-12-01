# 📱 Dashboard Analisis Penjualan HP

Dashboard interaktif untuk reseller HP: upload data penjualan (CSV/Excel), lalu langsung dapat analisis brand, model, warna, storage, dan harga, plus laporan Excel siap download.

**🔗 Live demo:** https://dashboard-penjualan-hp-jayzstudio.streamlit.app/

Dibuat oleh **Jayz Studio** dengan Python, Pandas, Plotly, dan Streamlit.

## Pertanyaan bisnis yang dijawab
1. Brand mana yang paling banyak terjual?
2. Warna apa yang paling diminati pelanggan?
3. Berapa rata-rata harga HP?
4. Apakah kapasitas storage memengaruhi harga dan penjualan?
5. Model mana yang paling populer?

## Fitur
- Upload CSV / Excel milik klien; nama kolom dicocokkan otomatis (bisa diubah di sidebar)
- Pembersihan data: hapus baris kosong, hapus duplikat, buang outlier harga (IQR)
- Filter brand, storage, dan rentang harga
- Tab: Brand & Model, Warna, Storage & Harga, Kualitas Data, Data & Laporan
- Download laporan Excel lengkap: ringkasan & temuan utama, Brand, Model, Warna, Storage & Harga (dengan grafik), Kualitas Data, dan Data Bersih yang diurutkan per brand
- Download CSV data bersih
- Jika file punya kolom jumlah/qty, unit dihitung dari kolom itu; jika tidak, 1 baris = 1 unit
- Password opsional untuk versi klien

## Menjalankan di komputer
```
pip install -r requirements.txt
python -m streamlit run app.py
```

## Mengaktifkan password (Streamlit Cloud)
Buka app → **Settings → Secrets**, isi:
```
APP_PASSWORD = "password-kamu"
```
Simpan. Jika Secrets dikosongkan, dashboard kembali terbuka untuk umum.

## Dataset demo
`SmartphonesDataset.csv`: data listing smartphone publik (harga dalam Euro), dipakai sebagai contoh saat belum ada file yang di-upload.
