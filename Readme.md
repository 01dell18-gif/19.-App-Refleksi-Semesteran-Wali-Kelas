# Portal Refleksi Pembagian Rapor & Generator Paket Dokumen (`.docx` & `.pdf`)

**Versi Saat Ini:** `v2.9.0` (Final Release)

Aplikasi web terintegrasi berbasis **HTML5/JavaScript** dan **Google Apps Script (Google Spreadsheet)** untuk mengelola pengisian **Kartu Refleksi Diri Siswa** dan **Kartu Refleksi Orang Tua / Wali** secara daring, sekaligus menghasilkan **Profil Capaian Belajar** dan paket dokumen cetak **Microsoft Word (`.docx`)** maupun **PDF Vektor (`.pdf`)** secara otomatis.

---

## 1. Fitur Utama Aplikasi

1. **Form Refleksi Publik Berurutan (`Siswa` & `Orang Tua / Wali`) + Filter Otomatis Siswa Sudah Mengisi**
   - **Urutan Pengisian Berjenjang**:
     1. **Status Sebagai** (*Siswa* atau *Orang Tua / Wali*)
     2. **Kelas** (*Dropdown* interaktif dari database yang juga **dapat diketik** untuk mencari kelas)
     3. **Nama Siswa / Anak** (*Dropdown* & pencarian otomatis menyesuaikan **Kelas** yang dipilih, serta menampilkan NIS/NISN secara otomatis).
   - **Filter Otomatis Siswa Sudah Mengisi & Perlindungan Anti-Duplikat**:
     - Nama siswa yang **sudah mengisi** refleksi pada database otomatis **disembunyikan** dari daftar pilihan dropdown (terpisah untuk *Form Siswa* dan *Form Orang Tua*, sehingga siswa yang baru mengisi *Form Siswa* tetap muncul pada *Form Orang Tua*).
     - Dilengkapi pengecekan ulang di server (`Code.gs`) untuk mencegah pengiriman ganda untuk siswa yang sama pada status yang sama.
   - **Pratinjau Dokumen Real-Time**: Setiap pilihan radio maupun jawaban esai yang diketik langsung muncul secara *live* di lembar pratinjau A4 di sisi kanan (atau tab *Pratinjau Dokumen* di mode seluler).
   - **Tanda Tangan (TTD) Digital Wajib untuk Orang Tua**: Dilengkapi kanvas tanda tangan sentuh/mouse yang **wajib diisi** sebelum refleksi orang tua disimpan ke database, sekaligus ditampilkan pada pratinjau dan disisipkan ke dokumen `.docx` serta `.pdf`.
   - **Auto-Unduh PDF Profil Capaian Belajar Anak (Orang Tua)**: Sesaat setelah Orang Tua/Wali menekan **Kirim & Simpan Refleksi Orang Tua**, sistem menampilkan *popup* **Profil Capaian Belajar Anak** dan langsung mengunduh file `.pdf` vektor presisi ke perangkat orang tua.

2. **Panel Wali Kelas / Admin (Terproteksi Password Database)**
   - Akses panel dikunci menggunakan password yang tersimpan di sheet `Pengaturan` (kolom B).
   - **Filter Database & Unduh DOCX Sesuai Tampilan**:
     - Pilihan **Filter Kelas**, **Filter Semester**, dan **Filter Tahun Pelajaran** bersumber langsung dari database.
     - Mengubah filter otomatis menyaring **Daftar Siswa**, statistik ringkas, pratinjau 3 halaman A4, serta jumlah siswa yang diunduh pada tombol **`Unduh Paket_Refleksi_Semester (.docx)`**.
   - **Menu Export PDF (3 Halaman Lengkap) Sesuai Siswa Terpilih di Pratinjau**:
     - Tersedia tombol **`Export PDF (3 Halaman)`** di panel aksi utama Wali Kelas serta tombol **`Export PDF`** di bilah Pratinjau dokumen.
     - Mengekspor dokumen PDF A4 vektor lengkap **3 halaman** sesuai nama siswa yang sedang dipilih dan tampil pada Pratinjau:
       - **Halaman 1**: *PROFIL CAPAIAN BELAJAR* (Identitas Siswa, 1. Ringkasan Akademik, 2. Tiga Capaian Akademik Terbaik, 3. Mata Pelajaran yang Perlu Terus Ditingkatkan, 4. Catatan Apresiasi & Motivasi Wali Kelas).
       - **Halaman 2**: *KARTU REFLEKSI DIRI SISWA* (Identitas Siswa, checkbox vektor pilihan perasaan, serta jawaban isian dari database atau garis tulis putus-putus jika belum diisi).
       - **Halaman 3**: *KARTU REFLEKSI ORANG TUA* (Identitas Anak & Orang Tua/Wali, checkbox vektor perkembangan anak, jawaban isian, serta blok tanda tangan kanan bawah lengkap dengan gambar **TTD Digital** dari database).
   - **Tombol `Hapus Data` (Reset Database)**: Mengosongkan seluruh data operasional (`Data_Siswa`, `Data_Mapel`, `Nilai_Leger`, `Refleksi_Siswa`, `Refleksi_Orang_Tua`) dengan dialog konfirmasi modern **tanpa menghapus** konfigurasi dan password di sheet `Pengaturan`.

3. **Parser Leger Excel Cerdas & Dukungan Multi-Kelas**
   - Membaca otomatis metadata **Kelas**, **Semester**, dan **Tahun Pelajaran** dari baris awal file Excel leger.
   - Membaca bagian **`KETERANGAN MAPEL :`** secara berurutan (antrean FIFO), sehingga kode mata pelajaran yang sama (misalnya `BI` untuk *Bahasa Indonesia* dan *Bahasa Inggris*) tetap terpetakan akurat ke nama lengkap masing-masing.
   - Menyimpan data ke database secara **Upsert per Kelas/Semester/Tahun Pelajaran** tanpa menimpa data kelas lain yang sudah tersimpan sebelumnya.

4. **Antarmuka Responsif Desktop & Mode Mobile + Info Versi**
   - Dilengkapi **Bottom Navigation Bar** mengambang di bagian bawah layar ponsel (*Form Siswa*, *Orang Tua*, *Wali Kelas*) serta **Tab Switcher Mobile** (*Isi Formulir* vs *Pratinjau Dokumen*).
   - Dilengkapi penanda **Versi Aplikasi (`Versi 2.8.0`)** di bagian *footer* (tampil pada mode desktop maupun mobile) yang menampilkan *popup* minimalis berisi rincian fitur saat diklik.

---

## 2. Arsitektur & Struktur File

```text
Portal-Refleksi-Rapor/
├── Code.gs      # Backend Google Apps Script (API GET/POST, Pengaturan, Anti-Duplikat, Reset & Upsert Multi-Kelas)
├── index.html   # Antarmuka Web Responsif (Form Publik, TTD Digital, Panel Wali Kelas, Generator DOCX & PDF 3 Halaman)
└── Readme.md    # Dokumentasi Teknis, Panduan Instalasi & Riwayat Pembaruan
```

### Pustaka Eksternal (CDN) yang Digunakan di `index.html`
- **Tailwind CSS** — Tata letak responsif dan komponen UI modern.
- **Lucide Icons** — Ikon antarmuka vektor ringan.
- **SheetJS (`xlsx` v0.20.3)** — Membaca file leger Excel (`.xlsx` / `.xls`) langsung di peramban.
- **docx.js (`v8.5.0`) & FileSaver.js (`v2.0.5`)** — Menghasilkan file Microsoft Word (`.docx`) multi-halaman lengkap dengan gambar tanda tangan digital.
- **jsPDF (`v2.5.1`)** — Menghasilkan dokumen `.pdf` vektor presisi untuk *Profil Capaian Belajar Anak* (auto-unduh Orang Tua) maupun *Paket Refleksi 3 Halaman* (Export PDF Wali Kelas).

---

## 3. Struktur Database Google Spreadsheet

Aplikasi terhubung ke Google Spreadsheet (`SPREADSHEET_ID` di `Code.gs`) dan membuat **6 sheet** secara otomatis:

| Nama Sheet | Fungsi Utama | Struktur Kolom |
| :--- | :--- | :--- |
| **`Pengaturan`** | Menyimpan URL Web App & daftar Password Wali Kelas | `URL Web App`, `Password Wali Kelas` |
| **`Data_Siswa`** | Master daftar siswa per kelas, semester & tahun pelajaran | `NIS`, `NISN`, `Nama Siswa`, `Kelas`, `Semester`, `Tahun Pelajaran` |
| **`Data_Mapel`** | Daftar mata pelajaran per kelas, semester & tahun pelajaran | `No`, `Kode Mapel`, `Mata Pelajaran`, `Kelas`, `Semester`, `Tahun Pelajaran` |
| **`Nilai_Leger`** | Rekap nilai rata-rata, 3 terbaik, perlu ditingkatkan & nilai per mapel | `NIS`, `NISN`, `Nama Siswa`, `Kelas`, `Semester`, `Tahun Pelajaran`, `Rata-Rata`, `3 Mapel Tertinggi`, `Perlu Ditingkatkan`, `[Kolom Mapel...]` |
| **`Refleksi_Siswa`** | Jawaban kartu refleksi yang dikirim siswa | `Timestamp`, `NIS`, `NISN`, `Nama Siswa`, `Kelas`, `1. Perasaan...`, `2. Hal Paling Dibanggakan...`, `3. Pelajaran Paling Disukai...`, `4. Hal yang Masih Ingin Ditingkatkan...`, `5. Target Semester Depan` |
| **`Refleksi_Orang_Tua`** | Jawaban kartu refleksi & data gambar TTD digital Orang Tua | `Timestamp`, `NIS`, `NISN`, `Nama Anak`, `Kelas`, `Nama Orang Tua/Wali`, `1. Perkembangan...`, `2. Hal Paling Membanggakan...`, `3. Hal yang Perlu Didampingi...`, `4. Dukungan...`, `5. Harapan...`, `TTD Digital Orang Tua` |

---

## 4. Panduan Pemasangan (*Deployment*) di Google Apps Script

1. Buka Google Spreadsheet Anda, lalu pilih menu **Ekstensi (`Extensions`) → Apps Script**.
2. Salin seluruh kode dari **`Code.gs`** ke dalam editor skrip (pastikan `SPREADSHEET_ID` sesuai dengan ID Spreadsheet Anda).
3. Buat file HTML baru bernama **`Index`** (huruf kapital `I`), lalu tempelkan seluruh kode dari **`index.html`**.
4. Jalankan fungsi **`setupSheets`** satu kali dari editor Apps Script untuk membuat seluruh sheet beserta header standarnya, lalu ubah password default (`admin123`) pada sheet **`Pengaturan`** kolom **B** sesuai kebutuhan.
5. Klik **Terapkan (`Deploy`) → Deployment baru (`New deployment`)**:
   - **Jenis (`Select type`)**: Aplikasi Web (`Web app`)
   - **Jalankan sebagai (`Execute as`)**: Saya (`Me`)
   - **Yang memiliki akses (`Who has access`)**: Siapa saja (`Anyone`)
6. Salin **URL Web App (`/exec`)** yang dihasilkan, lalu tempelkan ke sheet **`Pengaturan`** sel **`A2`**.

---

## 5. Alur Penggunaan Aplikasi

### A. Untuk Siswa & Orang Tua / Wali (Publik)
1. Buka tautan Web App portal refleksi.
2. Pada langkah **1. Status Sebagai**, pilih **Siswa** atau **Orang Tua / Wali**.
3. Pada langkah **2. Kelas**, ketik atau pilih kelas dari daftar dropdown.
4. Pada langkah **3. Nama Siswa / Anak**, ketik atau pilih nama siswa yang sesuai (siswa yang sudah mengisi otomatis tidak ditampilkan lagi).
5. Lengkapi seluruh pertanyaan refleksi sambil memantau **Pratinjau Dokumen Real-Time**.
6. Khusus **Orang Tua / Wali**: Bubuhkan **Tanda Tangan (TTD) Digital** pada kotak kanvas yang disediakan, lalu klik **Kirim & Simpan Refleksi Orang Tua**. Setelah tersimpan, *Profil Capaian Belajar Anak* akan tampil dan terunduh otomatis dalam format `.pdf`.

### B. Untuk Wali Kelas / Admin
1. Klik menu **Wali Kelas / Unduh DOCX** (atau ikon **Wali Kelas** pada bilah navigasi bawah di ponsel), lalu masukkan password yang terdaftar.
2. **Mengunggah Data Leger Baru**:
   - Unggah file Excel leger (`.xlsx` / `.xls`), periksa hasil deteksi kelas, semester, tahun pelajaran, siswa, dan mata pelajaran, lalu klik **`Simpan Data Siswa, Mapel & Nilai ke Database`**.
3. **Memfilter & Mengunduh Paket Dokumen (`.docx` atau `.pdf`)**:
   - Gunakan **Filter Kelas**, **Filter Semester**, dan **Filter Tahun Pelajaran** untuk menampilkan daftar siswa yang diinginkan.
   - Klik **`Unduh Paket_Refleksi_Semester (.docx)`** untuk mengunduh paket dokumen Word massal (3 halaman A4 per siswa sesuai daftar siswa yang tampil).
   - Klik nama salah satu siswa pada **Daftar Siswa** untuk melihat pratinjau 3 halamannya, lalu klik tombol **`Export PDF (3 Halaman)`** (atau **`Export PDF`** di header pratinjau) untuk mengunduh file `.pdf` lengkap 3 halaman (*Profil Capaian Belajar*, *Kartu Refleksi Diri Siswa*, dan *Kartu Refleksi Orang Tua* beserta TTD digital) khusus untuk siswa tersebut.
4. **Menghapus Data untuk Kelas / Semester Baru**:
   - Klik tombol **`Hapus Data`** di pojok kanan atas panel Wali Kelas dan konfirmasi untuk mengosongkan seluruh data operasional secara bersih tanpa menghapus pengaturan login.

---

## 6. Catatan Pemeliharaan

- **Tanpa Dialog Browser Bawaan**: Seluruh notifikasi status dan konfirmasi tindakan menggunakan komponen antarmuka internal (*alert banner* dan *modal dialog*) sehingga berjalan mulus di dalam *iframe* Google Apps Script maupun peramban seluler.
- **Keamanan Autentikasi**: Verifikasi password dan penghapusan data divalidasi langsung di sisi server (`Code.gs`).

---

## 7. Riwayat Pembaruan (*Changelog*)

> **Aturan Pemeliharaan Dokumentasi**: File `Readme.md` ini wajib selalu diperbarui setiap kali terdapat perubahan fitur, struktur sheet database, atau alur kerja pada `Code.gs` maupun `index.html`.

### `v2.9.0` (Final Release)
- **Audit Keamanan, Konkurensi & Efektivitas**: Menambahkan autentikasi wajib pada `syncStudents`, isolasi payload publik vs Wali Kelas, kunci konkurensi `LockService` + `SpreadsheetApp.flush()`, kompresi TTD digital `< 48.000` karakter, perbaikan parser Excel (`KETERANGAN MAPEL` & deteksi kelas tanpa hardcoded fallback), *auto page-break* PDF, filter status pengisian (*Semua / Blm Siswa / Blm Ortu / Lengkap*), tombol *Salin Link Portal*, dukungan penuh **GitHub Pages** (`index.html` + `.nojekyll`), serta perubahan label tombol menjadi **`Unduh Paket_Refleksi_Semester (.docx)`** agar berlaku untuk Semester Ganjil maupun Genap.

### `v2.8.0` (Final Release)
- **Menu & Tombol Export PDF (3 Halaman) di Panel Wali Kelas**: Menambahkan tombol **`Export PDF (3 Halaman)`** pada panel aksi utama Wali Kelas serta tombol **`Export PDF`** di header Pratinjau untuk mengekspor paket PDF vektor A4 lengkap 3 halaman (**1. Profil Capaian Belajar**, **2. Kartu Refleksi Diri Siswa**, dan **3. Kartu Refleksi Orang Tua** lengkap dengan gambar TTD digital dari database) sesuai nama siswa yang sedang dipilih dan tampil pada Pratinjau.
- **Modularisasi Fungsi Render PDF Vektor (`renderProfilCapaianPdfPage`, `renderRefleksiSiswaPdfPage`, `renderRefleksiOrtuPdfPage`)**: Menyatukan mesin pembuatan halaman PDF agar konsisten antara unduhan otomatis Orang Tua dan ekspor paket 3 halaman Wali Kelas.

### `v2.7.6` (Final Release)
- **Perbaikan Tabel Bagian 2 & 3 pada PDF Profil Capaian Belajar**: Menambahkan pemanggilan `drawGradesTablePdf()` yang sempat terlewat untuk **2. Tiga Capaian Akademik Terbaik** dan **3. Mata Pelajaran yang Perlu Terus Ditingkatkan** agar seluruh 4 bagian profil tampil utuh di dalam file PDF.
- **Penyempurnaan Jarak Titik Dua (`:`) di PDF**: Menyesuaikan koordinat kolom titik dua pada kotak *1. Ringkasan Akademik* agar memiliki jarak spasi yang lebih lega dari teks labelnya.

### `v2.7.5` (Final Release)
- **Perataan Paragraf Justify & Penyempurnaan PDF Profil Capaian Belajar**: Menyempurnakan tampilan kotak *4. Catatan Apresiasi & Motivasi Wali Kelas* pada PDF agar rata kiri-kanan (*justify*), memadukan header tabel menjadi satu blok biru `#1E6091` yang bersih, serta menyelaraskan titik dua pada kotak *1. Ringkasan Akademik*.

### `v2.7.4` (Final Release)
- **Filter Otomatis Siswa yang Sudah Mengisi Refleksi**: Menyembunyikan nama siswa yang sudah mengisi refleksi dari daftar pilihan dropdown pada *Form Siswa* maupun *Form Orang Tua*, disertai badge sisa siswa per kelas dan validasi anti-duplikat di `Code.gs`.

### `v2.7.3` (Final Release)
- **Penyempurnaan Urutan Form Publik & Presisi Cetak PDF**: Mengatur urutan pengisian *Status Sebagai → Kelas → Nama Siswa / Anak* dan merancang ulang generator PDF *Profil Capaian Belajar* berbasis vektor `jsPDF`.

### `v2.7.2` (Final Release)
- **Popup Informasi Versi pada Footer & Mode Mobile**: Menambahkan indikator `Versi` di bagian bawah halaman desktop dan ponsel yang membuka modal ringkasan fitur aplikasi saat diklik.

### `v2.7.0` (Final Release)
- **Filter Database Multi-Kelas, Reset Data & TTD Digital Orang Tua**: Menambahkan filter *Kelas / Semester / Tahun Pelajaran* pada panel Wali Kelas, tombol *Hapus Data*, kanvas *TTD Digital* wajib bagi Orang Tua, dan *Bottom Navigation Bar* pada tampilan mobile.