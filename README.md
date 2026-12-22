# Dashboard Admin Rincian Pengeluaran

Halaman admin untuk memantau rincian tiap divisi, mengubah isinya, dan mengunduh file Excel-nya.
Saat ini memakai **data contoh (dummy)**; database (Turso) menyusul.

## Menjalankan
1. Pasang Python 3.10 atau lebih baru.
2. `pip install -r requirements.txt`
3. (Disarankan) salin `.streamlit/secrets.toml.example` menjadi `.streamlit/secrets.toml`
   lalu isi `DIVISION_PASSWORD` (satu akun untuk semua divisi) dan `ADMIN_PASSWORD`.
   Tanpa file ini, login tidak memakai kata sandi (mode pengembangan).
4. `streamlit run app.py`

## Isi proyek
- `app.py`: dashboard (filter, ringkasan, tabel, unduhan) dan halaman ubah rincian.
- `excel_export.py`: pembuat file Excel sesuai template.
- `data_source.py`: sumber data. Saat ini dummy. Untuk beralih ke Turso, ganti isi
  `list_divisions()`, `list_rincian()`, `get_rincian()`, `save_rincian()`, `create_rincian()` dan
  daftar kode (`PARENT_CODES`, `SUB_CODES`) dengan query database, dengan bentuk data yang sama
  (dijelaskan di bagian atas file).

## Catatan
- Tidak ada status. Kemajuan terlihat dari jumlah entri, total, dan waktu pembaruan terakhir;
  divisi tanpa rincian di periode terpilih ditandai "Belum ada rincian".
- Periode lama tetap tersimpan dan bisa dipilih di filter.
- Rumus Excel (SUM) dihitung otomatis saat file dibuka di Excel.

## Mengubah rincian divisi (admin)
- Di dashboard, klik **Ubah** pada baris divisi. Divisi tanpa rincian di periode terpilih punya tombol **Buat**.
- Di halaman ubah: tambah, ubah, hapus, dan urutkan kode induk dan entri lewat popup.
  Perubahan langsung tersimpan; tombol "Kembali ke dashboard" ada di bagian atas.
- Data contoh disimpan di memori server, jadi kembali ke kondisi awal bila aplikasi dijalankan ulang.

## Daftar Kode (admin)
- Menu **Daftar Kode** punya dua daftar terpisah: Kode Induk dan Kode Sub Kegiatan,
  masing-masing dengan kolom Kode dan Uraian, kolom pencarian, tombol **+ Tambah**, dan tombol **Ubah** per baris.
- Kode baru dan perubahan langsung dipakai di dropdown rincian.
- Mengubah kode atau uraian **tidak** mengubah rincian yang sudah tersimpan.
- Belum ada fitur hapus kode, supaya rincian lama tidak kehilangan acuan.

## Sisi divisi
- Login memilih akun **Divisi** atau **Admin**, masing-masing dengan kata sandinya sendiri.
- Akun divisi dipakai bersama oleh semua divisi: setelah masuk, pilih divisi, lalu periode
  (bulan berjalan sebagai default, periode lama dan "Periode lain" tersedia), lalu isi rincian
  dengan kode induk, entri, popup, dan unduhan Excel yang sama seperti di sisi admin.
- Akun divisi tidak melihat dashboard admin dan daftar kode.
- Karena akunnya bersama, aplikasi hanya mencatat waktu pembaruan terakhir, bukan siapa yang mengubah.
