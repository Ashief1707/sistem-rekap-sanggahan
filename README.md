# Sistem Rekap Sanggahan BCA

Kode untuk membuat **REKAP DT harian** dari file *Laporan DT Harian Pengelola ADVANTAGE*.

- `rekap_dt.py` – semua logika & format (disalin dari sheet REKAP DT file Rekap Sanggahan).
- `Rekap_DT_Harian_Colab.ipynb` – notebook Colab kecil yang selalu mengambil `rekap_dt.py` versi terbaru dari repo ini.

## Cara pakai di Colab
1. Buka notebook di Colab, klik **Runtime → Run all**.
2. Klik **Choose Files**, pilih file Laporan DT Harian (boleh beberapa hari).
   Untuk **menyambung** rekap yang sudah ada, pilih juga file REKAP DT hasil download sebelumnya
   (tahan Ctrl untuk memilih beberapa file sekaligus). Tanggal baru ditambahkan di bawahnya.
3. Kalau ada tanggal yang sudah ada di rekap, muncul **peringatan** dengan tombol **Lanjut** (data lama
   tanggal itu diganti data baru) atau **Batal** (tidak ada file yang dibuat).
4. Klik tombol hijau **Download** untuk mengunduh hasil.

Kalau kode di repo ini diperbarui, cukup **Run all** lagi.
