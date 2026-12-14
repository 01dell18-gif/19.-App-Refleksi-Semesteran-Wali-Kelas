# Catatan Pengembangan & Riwayat Teknis Aplikasi

> **ATURAN WAJIB SEBELUM UPDATE:**
> **SELALU BACA FILE `Catatan.md` INI PERTAMA KALI** sebelum melakukan modifikasi, penambahan fitur, atau deployment berikutnya pada aplikasi ini agar tidak merusak skema database, URL integrasi, ataupun mekanisme dual-hosting (*Google Apps Script* & *GitHub Pages*).

---

## 1. Identitas & Tautan Proyek

| Komponen | Nilai / URL |
| :--- | :--- |
| **Nama Aplikasi** | Portal Refleksi Pembagian Rapor & Generator Paket Dokumen (`.docx` & `.pdf`) |
| **Versi Terakhir** | **`v2.9.0`** (Updated: 2026-12-14) |
| **Default Web App URL (`/exec`)** | `https://script.google.com/macros/s/AKfycbx3NUBuGcM0usAuTtpJM_pP5SXtH0gt41V3Mopq4f4HoKZam46WNyYj15VPJnQYvWgjXw/exec` |
| **Active Deployment ID** | `AKfycbx3NUBuGcM0usAuTtpJM_pP5SXtH0gt41V3Mopq4f4HoKZam46WNyYj15VPJnQYvWgjXw` |
| **Apps Script Project ID** | `1S2kESXKuhtrIjTWbgLF_dfRyxT2AIc-0-1G6ZXJF1N7brjkr20QVxCpA` |
| **Apps Script Editor URL** | https://script.google.com/u/0/home/projects/1S2kESXKuhtrIjTWbgLF_dfRyxT2AIc-0-1G6ZXJF1N7brjkr20QVxCpA/edit |
| **Database Spreadsheet ID** | `1Jc6-MxqIb-lQ78cBa_rr352rATPZD-Mg48hoxMONxVY` |
| **Database Spreadsheet URL** | https://docs.google.com/spreadsheets/d/1Jc6-MxqIb-lQ78cBa_rr352rATPZD-Mg48hoxMONxVY/edit |
| **Repository GitHub** | https://github.com/01dell18-gif/19.-App-Refleksi-Semesteran-Wali-Kelas.git |

---

## 2. Struktur File Proyek

| File | Fungsi |
| :--- | :--- |
| `Code.gs` | Backend Google Apps Script: routing `doGet`/`doPost`, validasi password, `ScriptLock` konkurensi, isolasi data publik vs admin, upsert multi-kelas, dan penyimpanan refleksi + TTD digital. |
| `index.html` | Antarmuka frontend tunggal (*Single-File SPA*) untuk GitHub Pages sekaligus sumber file `Index` di Google Apps Script. |
| `Teknik Pembuatan.md` | Dokumentasi teknis arsitektur dual-hosting (GitHub Pages + Apps Script), CORS workaround, kompresi TTD, dan panduan deploy. |
| `Catatan.md` | Catatan utama proyek (file ini) — rujukan wajib sebelum update selanjutnya. |
| `Readme.md` | Dokumentasi umum, panduan pengguna, dan changelog ringkas. |
| `.nojekyll` | Penanda agar GitHub Pages menyajikan `index.html` secara statis tanpa pemrosesan Jekyll. |

> **Catatan Penamaan File HTML**: Di repository Git & lokal disimpan sebagai **`index.html`** (huruf kecil) agar kompatibel dengan **GitHub Pages** (server Linux *case-sensitive*). Saat di-push ke Google Apps Script melalui API, file ini dipetakan ke nama file **`Index`** (`type: HTML`). `Code.gs` juga menggunakan `createHtmlTemplateSafe_()` yang mendukung nama `'Index'` maupun `'index'`.

---

## 3. Struktur Database Google Spreadsheet (6 Sheet)

**Jangan mengubah urutan kolom yang sudah ada tanpa menyiapkan migrasi data**, karena parser membaca indeks kolom maupun nama header secara langsung:

1. **`Pengaturan`**: `URL Web App` (Kolom A), `Password Wali Kelas` (Kolom B — mendukung multi-baris password). Tidak ikut terhapus saat tombol *Hapus Data* ditekan.
2. **`Data_Siswa`**: `NIS`, `NISN`, `Nama Siswa`, `Kelas`, `Semester`, `Tahun Pelajaran`.
3. **`Data_Mapel`**: `No`, `Kode Mapel`, `Mata Pelajaran`, `Kelas`, `Semester`, `Tahun Pelajaran`.
4. **`Nilai_Leger`**: `NIS`, `NISN`, `Nama Siswa`, `Kelas`, `Semester`, `Tahun Pelajaran`, `Rata-Rata`, `3 Mapel Tertinggi`, `Perlu Ditingkatkan`, lalu kolom dinamis per nama mata pelajaran (mulai indeks 9).
5. **`Refleksi_Siswa`**: `Timestamp`, `NIS`, `NISN`, `Nama Siswa`, `Kelas`, `1. Perasaan Menjalani Semester Ini`, `2. Hal Paling Dibanggakan Semester Ini`, `3. Pelajaran Paling Disukai`, `4. Hal yang Masih Ingin Ditingkatkan`, `5. Target Semester Depan`.
6. **`Refleksi_Orang_Tua`**: `Timestamp`, `NIS`, `NISN`, `Nama Anak`, `Kelas`, `Nama Orang Tua/Wali`, `1. Perkembangan Belajar Anak`, `2. Hal Paling Membanggakan dari Anak`, `3. Hal yang Perlu Didampingi di Rumah`, `4. Dukungan yang Akan Diberikan`, `5. Harapan untuk Semester Depan`, `TTD Digital Orang Tua`.

---

## 4. Kontrak API Backend (`Code.gs`)

- **`GET ?action=getStudents`** / `getPublicDataForClient()`:
  - Mengembalikan `{ status, webAppUrl, students, filledStatus: { siswa, ortu } }`.
  - **Sengaja tidak mengembalikan** `fullStudents`, nilai leger, isi esai refleksi, ataupun `ttdDataUrl` demi privasi data siswa/orang tua.
- **`POST action: "verifyPassword"`** / `verifyPasswordFromClient(password)`:
  - Memverifikasi password terhadap sheet `Pengaturan` dan langsung mengembalikan `adminData` (`students`, `subjects`, `fullStudents`, `reflections`) dalam 1 kali panggilan agar login lebih cepat.
- **`POST action: "getAdminData"`** / `getAdminDataFromClient(password)`:
  - Mengambil ulang seluruh data admin setelah autentikasi valid.
- **`POST action: "submitReflection"`** / `submitReflectionFromClient(payload)`:
  - Menyimpan refleksi `siswa` atau `ortu` dengan `LockService.getScriptLock()` + anti-duplikat berbasis NIS/Kelas.
  - Khusus `role === 'ortu'`, memvalidasi TTD (`data:image/...`, maks. 48.000 karakter) dan mengembalikan `studentProfile` milik **1 anak tersebut saja** untuk auto-download PDF Profil Capaian Belajar Anak.
- **`POST action: "syncStudents"`** / `syncStudentsFromClient(payload)`:
  - **Wajib menyertakan `password` Wali Kelas yang valid**. Melakukan upsert multi-kelas ke `Data_Siswa`, `Data_Mapel`, dan `Nilai_Leger` dalam `ScriptLock`.
- **`POST action: "clearAllDatabase"`** / `clearAllDatabaseFromClient(password)`:
  - **Wajib menyertakan `password` Wali Kelas yang valid**. Mengosongkan 5 sheet operasional dalam `ScriptLock` tanpa menyentuh `Pengaturan`.

---

## 5. Apa Saja yang Sudah Dilakukan di Web Ini (Ringkasan Kronologis)

### Versi Sebelumnya (`v2.7.0` – `v2.8.0`)
- Pembuatan portal form publik berjenjang (*Status Sebagai → Kelas → Nama Siswa/Anak*) dengan filter otomatis siswa yang sudah mengisi dan pratinjau A4 *real-time*.
- Kanvas Tanda Tangan (TTD) Digital wajib untuk Orang Tua/Wali + modal *auto-download* PDF vektor *Profil Capaian Belajar Anak*.
- Panel Wali Kelas terproteksi password: upload & parser file Excel leger (mendukung `KETERANGAN MAPEL :` FIFO untuk kode ganda seperti `BI`), upsert multi-kelas, filter *Kelas / Semester / Tahun Pelajaran*, hapus data operasional, pratinjau 3 halaman A4, generator massal `.docx` (`docx.js`), dan tombol *Export PDF (3 Halaman)* per siswa.
- Dukungan tampilan seluler (*Bottom Navigation Bar*, tab Form vs Pratinjau) dan modal informasi versi di footer.

### Pembaruan & Audit Kritis Terkini (`v2.9.0` — 2026-12-14)
Berdasarkan audit kritis & skeptis terhadap keamanan, integritas data, dan efektivitas sistem:
1. **Perubahan Label Tombol DOCX (Fleksibel Ganjil/Genap)**:
   - Teks tombol pada menu *Wali Kelas / Unduh DOCX* diubah menjadi **`Unduh Paket_Refleksi_Semester (.docx)`** (statis/netral di HTML maupun JS) agar dapat digunakan untuk Semester Ganjil maupun Genap.
2. **Penutupan Celah Keamanan Kritis**:
   - Menambahkan verifikasi password wajib di `processSyncStudents` (`Code.gs`) dan mengirim `adminSessionPassword` dari `syncStudentsToSpreadsheet()` (`index.html`), menutup celah penimpaan database leger tanpa login.
   - Mengisolasi endpoint publik (`getPublicDataForClient`) agar tidak lagi membocorkan nilai leger seluruh siswa, isi esai refleksi, dan gambar TTD digital orang tua ke pengunjung publik.
   - Menambahkan pengembalian `studentProfile` khusus 1 siswa saat Orang Tua berhasil submit agar auto-unduh PDF Profil Anak tetap berjalan tanpa mengekspos nilai siswa lain.
3. **Pencegahan Race Condition & Tabrakan Data**:
   - Membungkus seluruh operasi tulis (`processSubmitReflection`, `processSyncStudents`, `processClearAllDatabase`) dengan `LockService.getScriptLock()` (`withScriptLock_`) dan `SpreadsheetApp.flush()`.
   - Memperbaiki kunci peta refleksi menggunakan kunci komposit (`nk:<nis>|<kelas>`, `mk:<nama>|<kelas>`) dan memperbaiki `hasReflectionSubmitted()` agar dua siswa berbeda yang kebetulan bernama sama (dengan NIS berbeda) tidak saling memblokir.
4. **Perbaikan Batas Sel Spreadsheet & Stabilitas Kanvas TTD**:
   - Menambahkan `exportNormalizedSignatureDataUrl()` yang menormalkan gambar TTD ke `480x180` px PNG (~5–15 KB) agar tidak pernah menabrak batas 50.000 karakter per sel Google Sheets pada HP berlayar Retina/DPR tinggi.
   - Mencegah kanvas TTD ter-reset/berkedip saat keyboard virtual mobile muncul (`Math.abs(canvas.width - targetW) > 3`).
5. **Perbaikan Parser Excel, PDF, & DOCX**:
   - Menghapus fallback kelas hardcoded `'XI DKV 2'` di `extractExcelHeaderMetadata()`, memperbaiki regex nama file agar tidak menyerap kata `Semester Ganjil/Genap`, memperluas pemindaian header hingga 30 baris, dan menyaring baris tanda tangan (`NIP`, `WALI`, `KEPALA`, dll.) pada `KETERANGAN MAPEL`.
   - Memperbaiki fallback indeks kolom mapel di `Code.gs` (`7` → `HEADERS_NILAI_LEGER_BASE.length` yaitu `9`) serta parsing angka desimal koma (`,`).
   - Menambahkan sanitasi karakter emoji/non-WinAnsi (`toPdfSafeText`) dan *auto page-break* (`ensurePdfPageSpace`) pada PDF Halaman 2 & 3 agar jawaban panjang tidak terpotong di bawah A4.
   - Menambahkan penanganan aman untuk catatan wali kelas jika mapel < 3 dan menyertakan `type` eksplisit + `try/catch` pada `ImageRun` di generator `.docx`.
6. **Peningkatan Efektivitas 2x (UX & Performa)**:
   - Login Wali Kelas kini hanya 1 round-trip (`verifyPassword` langsung mengembalikan `adminData`).
   - Menambahkan **Filter Cepat Status Refleksi** (`Semua`, `Blm Siswa`, `Blm Ortu`, `Lengkap`) beserta penghitung progres (`Siswa X/N • Ortu Y/N`) di Daftar Siswa Panel Wali Kelas.
   - Menambahkan tombol **`Salin Link Portal`** di header Panel Wali Kelas.
   - Menambahkan `fetchGasJson()` dengan timeout 25 detik, cache-buster `&_t=`, `Content-Type: text/plain;charset=utf-8` untuk POST GitHub Pages, serta validasi input form agar jawaban berisi spasi saja ditolak.
   - Mengganti nama file HTML di repo menjadi `index.html` + `.nojekyll` agar GitHub Pages langsung aktif di root URL `/`.

---

## 6. Checklist Wajib Sebelum Push Update Berikutnya

1. **Baca file `Catatan.md` ini terlebih dahulu**.
2. Pastikan `DEFAULT_WEB_APP_URL` di `index.html` sesuai dengan Deployment ID `/exec` aktif.
3. Pastikan setiap perubahan JavaScript di `Code.gs` dan `index.html` lolos pengecekan sintaks (`node --check`).
4. Saat melakukan push ke Google Apps Script:
   - Upload isi `Code.gs` (`SERVER_JS`) dan `index.html` sebagai `Index` (`HTML`).
   - **Buat versi baru (`versions`) lalu perbarui deployment aktif (`deployments`) ke versi terbaru tersebut** — jika tidak, URL `/exec` publik akan tetap menjalankan versi lama!
5. Push perubahan ke repository GitHub (`index.html` huruf kecil + `.nojekyll` tetap ada).
