# Nilai Spreadsheet

Google Apps Script untuk mengelola nilai mahasiswa di Google Sheets. Semua fitur diakses lewat menu **Nilai** di *spreadsheet*.

- Daftar mahasiswa dengan validasi NIM ganda
- Komponen nilai biasa (tugas, kuis, dll.) dan ujian pilihan ganda dengan beberapa kode soal yang dinilai otomatis
- Impor nilai dari Excel, dicocokkan per NIM
- Rekap berbobot dengan nilai huruf, statistik, penyesuaian (*adjust*) per komponen, dan distribusi nilai
- Ekspor rekap ke PDF
- Pemeriksaan data dan salin struktur ke kelas baru

## Daftar isi

- [Pemasangan](#pemasangan)
- [Alur penggunaan](#alur-penggunaan)
- [Daftar menu](#daftar-menu)
- [Fitur](#fitur)
- [Sheet yang dibuat](#sheet-yang-dibuat)
- [Konfigurasi](#konfigurasi)
- [Struktur repo](#struktur-repo)
- [Lisensi](#lisensi)

## Pemasangan

1. Buat Google Sheets baru, lalu buka **Ekstensi → Apps Script**.
2. Salin isi `Code.gs` ke *file* `Code.gs` di editor (ganti seluruh isinya).
3. Buat *file* HTML (**+ → HTML**) dengan nama persis berikut, lalu salin isinya dari repo ini (tanpa akhiran `.html`, editor menambahkannya sendiri):

   | Nama *file* di editor | Isi dari |
   |---|---|
   | `Panduan` | `Panduan.html` |
   | `DialogRekap` | `DialogRekap.html` |
   | `DialogImpor` | `DialogImpor.html` |
   | `DialogSalin` | `DialogSalin.html` |
   | `Dialoghapus` | `Dialoghapus.html` |
   | `Dialogrename` | `Dialogrename.html` |

4. Buka **Setelan proyek** (ikon roda gigi), centang **Tampilkan file manifes "appsscript.json" di editor**, lalu ganti isi `appsscript.json` dengan isi `appsscript.json` dari repo ini.
5. Simpan, lalu muat ulang *spreadsheet*. Menu **Nilai** muncul di bilah menu.
6. Saat pertama menjalankan menu, Google meminta izin. Izin yang diminta:
   - akses ke *spreadsheet* ini;
   - Google Drive, untuk Export PDF dan Salin struktur ke kelas baru;
   - koneksi ke layanan luar, untuk Export PDF dan mengunduh pembaruan dari GitHub;
   - mengelola proyek Apps Script, untuk menimpa *script* saat pembaruan.

### Memperbarui ke versi terbaru

Setelah pemasangan, versi baru tidak perlu disalin manual lagi:

1. Sekali saja: buka https://script.google.com/home/usersettings dan aktifkan **Google Apps Script API**.
2. Jalankan *Nilai → Perbarui skrip dari GitHub*. Dialog menampilkan versi terbaru di repo, lalu meminta konfirmasi.
3. Muat ulang *spreadsheet* (F5).

Yang terjadi saat pembaruan:

- Semua *file* `.gs`, `.html`, dan `appsscript.json` di proyek diganti dengan versi terbaru dari repo. Zona waktu proyek tetap dipertahankan.
- *File* di editor yang tidak ada di repo **dihapus**. Namanya ditampilkan dulu di dialog konfirmasi.
- Data di *spreadsheet* tidak tersentuh.

**Bila muncul galat "Apps Script API has not been used in project …"**, buka tautan di pesan galat itu, klik **Enable**, tunggu beberapa menit, lalu coba lagi. Bila halaman itu tidak bisa dibuka (proyek bawaan Apps Script tersembunyi), pindahkan skrip ke proyek Google Cloud sendiri:

1. Di https://console.cloud.google.com buat proyek baru. Satu proyek cukup untuk semua *spreadsheet*.
2. **APIs & Services → Library**, cari **Apps Script API**, klik **Enable**.
3. **Google Auth Platform / OAuth consent screen**: isi nama aplikasi dan email. Pilih **Internal** bila memakai akun institusi.
4. Salin **Project number** dari halaman Dashboard proyek.
5. Di editor Apps Script: **Setelan proyek → Proyek Google Cloud Platform (GCP) → Ubah proyek**, tempel nomor tadi.
6. Jalankan lagi menu pembaruan dan setujui izinnya.

Pembaruan berlaku per *spreadsheet*. Salinan dari *Salin struktur ke kelas baru* diperbarui sendiri-sendiri lewat menu yang sama.

## Alur penggunaan

1. **Daftar mahasiswa:** *Nilai → Mahasiswa → Buat daftar mahasiswa*, masukkan jumlah mahasiswa, lalu isi NIM dan nama.
2. **Komponen nilai:** tambahkan setiap komponen lewat *Nilai → Komponen nilai*, sebagai *sheet* nilai biasa, ujian pilihan ganda, atau hasil impor dari Excel.
3. **Rekap:** *Nilai → Rekap → Buat rekap*, pilih dan urutkan komponen, lalu isi bobot di *sheet* **Bobot** (total harus 100).
4. **Ekspor:** *Nilai → Rekap → Export PDF*.

Panduan yang sama, lengkap dengan status bobot saat ini, bisa dibuka dari *Nilai → Panduan*.

## Daftar menu

| Menu | Fungsi |
|---|---|
| **Mahasiswa → Buat daftar mahasiswa** | Membuat *sheet* Mahasiswa (No., NIM, Nama) |
| **Mahasiswa → Tambah mahasiswa** | Menambah baris di Mahasiswa dan semua *sheet* komponen nilai |
| **Komponen nilai → Buat sheet nilai** | Komponen nilai biasa, diisi manual |
| **Komponen nilai → Buat ujian pilihan ganda** | *Sheet* Kunci dan Jawaban, nilai dihitung otomatis |
| **Komponen nilai → Impor nilai dari Excel** | Impor nilai, dicocokkan per NIM |
| **Komponen nilai → Hapus komponen nilai** | Menghapus komponen (pasangan Kunci ikut terhapus) |
| **Komponen nilai → Ganti nama komponen nilai** | Mengganti nama komponen (pasangan Kunci ikut berganti) |
| **Rekap → Buat rekap** | Memilih komponen, membuat Bobot, Nilai, Rekap, Distribusi |
| **Rekap → Perbarui rekap** | Memperbarui Rekap dan Distribusi tanpa menghapus bobot |
| **Rekap → Export PDF** | Rekap dan Distribusi ke PDF di Google Drive |
| **Reset → Hapus rekap** | Menghapus Bobot, Nilai, Rekap, Distribusi |
| **Reset → Hapus semua sheet** | Mengembalikan *spreadsheet* ke kondisi awal (tidak bisa dibatalkan) |
| **Periksa data** | Mencari data yang kosong, ganda, atau tidak valid |
| **Salin struktur ke kelas baru** | Membuat salinan kosong untuk kelas lain |
| **Panduan** | Panduan penggunaan dan status |
| **Perbarui skrip dari GitHub** | Mengambil versi terbaru *script* dari repo ini |

## Fitur

### Daftar mahasiswa

- NIM disimpan sebagai teks, sehingga angka nol di depan dan NIM panjang tidak berubah.
- NIM ganda ditolak oleh validasi dan ditandai warna.
- Menambah mahasiswa otomatis menambah baris di semua *sheet* komponen nilai.

### Komponen nilai biasa

- Satu kolom nilai per mahasiswa, rentang 0–100.
- Warna sel mengikuti nilai (hijau = tinggi, merah = rendah).
- Nilai yang bukan angka atau di luar 0–100 ditandai merah tua. Ini termasuk nilai hasil *paste* yang lolos dari validasi bawaan.

### Ujian pilihan ganda

- Masukkan nama ujian, jumlah soal, dan daftar kode soal (mis. `A,B,C`).
- Dua *sheet* dibuat:
  - **`<nama>: Kunci`**: satu baris kunci jawaban per kode soal.
  - **`<nama>: Jawaban`**: kode soal dan jawaban tiap mahasiswa. Nilai dihitung otomatis sebagai jumlah jawaban benar × 100 / jumlah soal.

### Impor nilai dari Excel

1. Jalankan *Komponen nilai → Impor nilai dari Excel*. Pada kali pertama, *sheet* **Impor** dibuat dengan format teks.
2. Tempel data dari Excel ke *sheet* Impor mulai sel A1, sebaiknya dengan Ctrl+Shift+V.
3. Jalankan menu yang sama lagi. Dialog impor terbuka dengan pilihan berikut:
   - **Kolom NIM** (pencocok) dan **kolom nilai**. Keduanya ditebak otomatis: kolom NIM dari yang paling banyak cocok dengan daftar mahasiswa, kolom nilai dari judul kolom seperti "Nilai", "Total", atau "Score".
   - **Baris judul:** apakah baris pertama berisi judul kolom.
   - **Skala:** *Otomatis* (0–10 bila semua nilai ≤ 10), *0–100*, atau *0–10* (dikali 10).
   - **Tujuan:** *sheet* nilai yang sudah ada, atau *sheet* nilai baru yang namanya diambil dari judul kolom.
   - **Timpa nilai yang sudah ada** atau hanya isi sel yang kosong.
   - **Hapus *sheet* Impor** setelah selesai.
4. Pratinjau menampilkan contoh hasil konversi, NIM yang tidak terdaftar, NIM ganda (yang dipakai kemunculan pertama), nilai tidak valid, mahasiswa tanpa nilai, dan jumlah nilai yang akan ditimpa.

Titik dan koma sama-sama dibaca sebagai tanda desimal (`7.25` = `7,25`). Nilai dibulatkan ke 2 desimal.

### Rekap

- Dialog *Buat rekap* menampilkan semua komponen nilai dengan kotak centang dan tombol ↑/↓ untuk mengatur urutan kolom.
- Pilihan dan urutan disimpan di *spreadsheet*. Keduanya dipakai lagi oleh *Perbarui rekap* dan menjadi pilihan awal saat dialog dibuka lagi.
- Komponen baru ditaruh di akhir dan tercentang, **kecuali namanya berawalan `#`** (mis. `#Kuis latihan`). Komponen seperti ini tidak ikut rekap sampai Anda mencentangnya sendiri. Menambah atau membuang awalan `#` lewat menu *Ganti nama* mengembalikan centangnya ke aturan ini.
- Sebelum rekap dibuat, muncul peringatan bila ada nilai yang belum diisi. Nilai kosong dihitung 0.

Nilai akhir = Σ(nilai komponen × bobot) / 100 + *adjust*, dibatasi 0–100.

*Sheet* yang dibuat:

- **Bobot:** bobot tiap komponen. Sel Total berwarna hijau bila = 100 dan merah bila belum.
- **Nilai:** batas nilai huruf.
- **Rekap:**
  - Nilai per komponen, nilai akhir, dan nilai huruf berwarna sesuai *grade*.
  - Baris statistik: Min, Average, Max, Std. Dev.
  - Baris **Adjust** untuk menggeser nilai tiap komponen dan nilai akhir.
- **Distribusi:** jumlah mahasiswa per nilai huruf untuk nilai akhir (dengan diagram batang) dan untuk tiap komponen.

*Sheet* Nilai dan Distribusi diproteksi dengan peringatan agar formulanya tidak terubah tanpa sengaja.

### Export PDF

Mengekspor Rekap dan Distribusi sebagai PDF *landscape* ke *folder* Google Drive yang sama dengan *spreadsheet*. Nama *file* mengikuti nama *spreadsheet*.

### Periksa data

Melaporkan temuan per *sheet* dan baris:

- **Mahasiswa:** NIM kosong, NIM ganda, nama kosong.
- ***Sheet* nilai:** nilai bukan angka, nilai di luar 0–100, nilai belum diisi.
- **Jawaban pilihan ganda:** jawaban tanpa kode soal, atau kode soal tanpa jawaban.
- **Kunci pilihan ganda:** kunci jawaban kosong.

Penanda merah untuk nilai tidak valid juga dipasang ulang di semua *sheet* nilai, termasuk *sheet* yang dibuat oleh versi lama.

### Salin struktur ke kelas baru

Membuat salinan *spreadsheet* di *folder* yang sama, termasuk *script*-nya, sehingga menu **Nilai** tetap ada.

- **Ikut tersalin:** komponen nilai, bobot, batas nilai huruf, serta pilihan dan urutan rekap.
- **Dikosongkan:** semua isian nilai dan jawaban.
- **Daftar mahasiswa:** bisa dikosongkan dengan jumlah baris baru, atau dipertahankan.
- **Kunci jawaban** pilihan ganda bisa dipertahankan.
- **Tidak disalin:** Rekap, Distribusi, dan Impor. Jalankan *Perbarui rekap* di *spreadsheet* baru setelah nilai terisi.

## Sheet yang dibuat

| *Sheet* | Dibuat oleh | Isi |
|---|---|---|
| Mahasiswa | Buat daftar mahasiswa | No., NIM, Nama |
| `<nama>` | Buat *sheet* nilai / Impor | No., NIM, Nama, Nilai |
| `<nama>: Kunci` | Buat ujian pilihan ganda | Kunci jawaban per kode soal |
| `<nama>: Jawaban` | Buat ujian pilihan ganda | Kode soal, jawaban, nilai otomatis |
| Impor | Impor nilai dari Excel | Data tempelan sementara |
| Bobot | Buat rekap | Bobot per komponen |
| Nilai | Buat rekap | Batas nilai huruf |
| Rekap | Buat rekap | Rekap nilai dan statistik |
| Distribusi | Buat rekap | Distribusi nilai huruf |

## Konfigurasi

Pengaturan ada di objek `CONFIG` di awal `Code.gs`, antara lain nama *sheet*, akhiran `: Kunci`/`: Jawaban`, dan lebar kolom.

Batas nilai huruf bawaan (`CONFIG.GRADE_DATA`) disalin ke *sheet* **Nilai** saat rekap dibuat. Batasnya bisa diubah langsung di *sheet* tersebut.

| Min | Max | Huruf |
|---:|---:|:---:|
| 80 | 100 | A |
| 75 | 80 | B+ |
| 69 | 75 | B |
| 60 | 69 | C+ |
| 55 | 60 | C |
| 50 | 55 | D+ |
| 44 | 50 | D |
| 0 | 44 | E |

## Struktur repo

```
Code.gs             Seluruh logika: menu, pembuatan sheet, impor, rekap, periksa data, salin kelas, pembaruan
appsscript.json     Manifes proyek (runtime V8 dan daftar izin)
Panduan.html        Panduan di dalam spreadsheet (Nilai → Panduan)
DialogRekap.html    Dialog pilih dan urutkan komponen rekap
DialogImpor.html    Dialog impor nilai dari Excel
DialogSalin.html    Dialog salin struktur ke kelas baru
Dialoghapus.html    Dialog hapus komponen nilai
Dialogrename.html   Dialog ganti nama komponen nilai
```

## Lisensi

[MIT](LICENSE) © 2026 Randy Cahya Wihandika
