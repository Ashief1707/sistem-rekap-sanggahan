# Sistem Rekap Sanggahan BCA

Kode untuk membuat **REKAP DT harian (berjalan per bulan)** dari file *Laporan DT Harian Pengelola ADVANTAGE*.

- `rekap_dt.py` – semua logika & format (disalin dari sheet REKAP DT file Rekap Sanggahan).
- `Rekap_DT_Harian_Colab.ipynb` – notebook Colab kecil yang selalu mengambil `rekap_dt.py` versi terbaru dari repo ini.

## Cara pakai di Colab
1. Buka notebook di Colab, klik **Runtime → Run all**.
2. Izinkan akses **Google Drive** (pilih akun yang login di Colab).
3. **Cara A (disarankan untuk banyak file / 1 bulan):** taruh semua file di folder
   **My Drive/Rekap Sanggahan/INPUT**, lalu Run all. Setelah diproses, file dipindah ke INPUT/SUDAH DIPROSES.
   **Cara B (file sedikit):** kalau folder INPUT kosong, klik **Choose Files**, pilih file Laporan DT Harian (boleh beberapa hari) file **OASE**, dan file **RepOverTicket**. Semua file boleh .xlsx, .xls (termasuk .xls hasil export HTML/XML), atau .csv.
4. Rekap bulan itu disimpan/ditambah otomatis di **My Drive/Rekap Sanggahan/REKAP DT <Bulan> <Tahun>.xlsx**
   (versi sebelumnya disimpan sebagai "(cadangan sebelumnya)").
5. Kalau tanggal sudah ada di rekap, muncul **peringatan** dengan tombol **Lanjut** (data lama tanggal itu
   diganti data baru) atau **Batal** (rekap di Drive tidak diubah).
6. Sheet **SANGGAHAN** berisi mesin dengan Total DUR ≥ 60 menit. K1/K2 = Start/End Time OASE
   (event COM-ATM HAS BEEN MARKED DOWN, WSID + tanggal, kejadian terlama, dibulatkan ke menit), DURASI = K2 − K1.
   Kategori DCT = kolom I (Problem) RepOverTicket, Kategori OASE = kolom U (Comment) OASE,
   keduanya dicari pakai WSID + tanggal; kalau tidak ada diisi "-".
7. Tombol hijau **Download** tetap ada untuk mengunduh hasil.

Kalau kode di repo ini diperbarui, cukup **Run all** lagi.
