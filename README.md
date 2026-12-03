# 📱 Dashboard Analisis Penjualan HP

Dashboard interaktif untuk reseller HP: upload data penjualan (CSV/Excel), lalu langsung dapat analisis brand, model, warna, storage, dan harga, plus laporan Excel siap download.

**🔗 Live demo:** https://dashboard-penjualan-hp-jayzstudio.streamlit.app/

Dibuat oleh **Jayz Studio** dengan Python, Pandas, Plotly, dan Streamlit.
<img width="600" height="300" alt="Screenshot 2026-12-01 183003" src="https://github.com/user-attachments/assets/83a7629f-78f8-40e4-847b-24d8616a9279" />
<img width="600" height="300" alt="Screenshot 2026-12-01 183038" src="https://github.com/user-attachments/assets/b83e7cbc-fd4a-45ec-83cf-27a1c7157fb9" />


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
- Dua bahasa: Indonesia & English (dashboard dan laporan Excel)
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
