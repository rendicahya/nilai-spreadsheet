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

Seluruh fitur berjalan dari **library** Apps Script bernama **NilaiLib**. Setiap *spreadsheet* hanya berisi skrip penghubung kecil (folder `pemasang/`) yang tidak perlu diubah lagi. Karena itu, pembaruan di *library* langsung berlaku di semua *spreadsheet*.

1. Buka Google Sheets (baru atau yang sudah ada), lalu buka **Ekstensi → Apps Script**.
2. Buka **Setelan proyek** (ikon roda gigi), lalu centang **Tampilkan file manifes "appsscript.json" di editor**.
3. Kembali ke **Editor**:
   - Ganti seluruh isi `appsscript.json` dengan isi [`pemasang/appsscript.json`](pemasang/appsscript.json).
   - Ganti seluruh isi `Code.gs` dengan isi [`pemasang/Code.gs`](pemasang/Code.gs).
   - Bila ada *file* lain dari pemasangan lama (`Panduan`, `DialogRekap`, `DialogImpor`, `DialogSalin`, `Dialoghapus`, `Dialogrename`, atau `.gs` lain), hapus semuanya.
4. Simpan, lalu muat ulang *spreadsheet*. Menu **Nilai** muncul di bilah menu.
5. Saat pertama menjalankan menu, Google meminta izin. Izin yang diminta:
   - akses ke *spreadsheet* ini;
   - Google Drive, untuk Export PDF dan Salin struktur ke kelas baru;
   - koneksi ke layanan luar, untuk Export PDF.

Pada pembukaan pertama, menu **Nilai** hanya berisi **Muat menu**. Klik item itu dan setujui izinnya. Menu lengkap langsung muncul, dan sejak itu menu lengkap beserta panduan tampil setiap kali *spreadsheet* dibuka.

Alasannya: `onOpen` berjalan sebagai *simple trigger* dengan izin terbatas, sehingga tidak bisa memanggil *library*. Skrip penghubung menyimpan susunan menu dan isi panduan di *Document Properties* setiap kali *library* berhasil dipanggil (saat **Muat menu** atau menu apa pun diklik), lalu memakai simpanan itu saat *spreadsheet* dibuka. Akibatnya, menu baru dari pembaruan *library* baru tampil setelah satu kali klik menu, lalu F5.

Data di *spreadsheet* lama tidak berubah saat skripnya diganti, karena struktur *sheet*-nya tetap sama.

### Memperbarui ke versi terbaru

Tidak ada yang perlu dilakukan. Skrip penghubung memakai *library* dalam mode pengembangan (*head deployment*), sehingga selalu menjalankan kode terbaru. Perubahan fitur langsung berlaku. Perubahan susunan menu terlihat setelah satu kali klik menu apa pun, lalu F5. Versi yang sedang berjalan tampil di baris paling bawah menu **Nilai**.

Salinan dari *Salin struktur ke kelas baru* ikut membawa skrip penghubung, jadi juga selalu memakai versi terbaru.

### Dipakai orang lain

Google hanya mengizinkan pengguna dengan **akses edit ke proyek library** memakai mode pengembangan. Bila *spreadsheet* dibagikan ke rekan yang juga perlu menjalankan menu **Nilai**, bagikan juga proyek *library* NilaiLib kepada mereka sebagai **Editor**, di [script.google.com](https://script.google.com) → NilaiLib → **Bagikan**.

### Untuk pengembang: mengunggah ke library

*Library* dikelola dengan [clasp](https://github.com/google/clasp) dari akar repo ini. `.clasp.json` berisi ID proyeknya, dan `.claspignore` membatasi *file* yang diunggah ke `Code.gs`, `*.html`, dan `appsscript.json`.

```
npm install -g @google/clasp
clasp login          # sekali; aktifkan dulu Apps Script API di https://script.google.com/home/usersettings
clasp push --force   # unggah ke library; langsung berlaku di semua spreadsheet
```

Aturan saat menambah fitur:

- Fungsi untuk menu didaftarkan di `MENU_SLOT` dan `MENU_FN_` dengan nomor slot baru (maksimal 40). Nomor lama tidak boleh diubah atau dipakai ulang.
- Fungsi yang dipanggil dari dialog HTML didaftarkan di `RPC_FN_` dan dipanggil dengan `google.script.run.rpc('namaFungsi', [argumen])`.
- Izin (`oauthScopes`) baru juga harus ditambahkan ke `pemasang/appsscript.json`, dan berarti setiap *spreadsheet* perlu memperbarui manifesnya.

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
| **Komponen nilai → Tambah komponen** | Komponen nilai biasa, diisi manual, bisa langsung dengan subkomponen |
| **Komponen nilai → Tambah subkomponen** | Menambah subkomponen (mis. Tugas 1, Tugas 2) ke *sheet* nilai yang sedang dibuka |
| **Komponen nilai → Buat ujian pilihan ganda** | *Sheet* Kunci dan Jawaban, nilai dihitung otomatis |
| **Komponen nilai → Komponen tugas** | *Sheet* tugas berkotak centang (dikumpulkan/tidak), tombol centang/kosongkan semua, tambah tugas, atur nilai |
| **Komponen nilai → Keaktifan (nilai tambahan)** | *Sheet* Keaktifan: hitungan keaktifan per mahasiswa, bonusnya ditambahkan ke Nilai Akhir |
| **Komponen nilai → Remedial** | Kolom Remedial dan Nilai Akhir (nilai terbaik atau rata-rata) untuk komponen yang dipilih |
| **Komponen nilai → Impor nilai dari Excel** | Impor nilai, dicocokkan per NIM |
| **Komponen nilai → Hapus komponen** | Menghapus komponen (pasangan Kunci ikut terhapus) |
| **Komponen nilai → Ganti nama komponen** | Mengganti nama komponen (pasangan Kunci ikut berganti) |
| **Rekap → Buat rekap** | Memilih komponen, membuat Bobot, Nilai, Rekap, Distribusi |
| **Rekap → Perbarui rekap** | Memperbarui Rekap dan Distribusi tanpa menghapus bobot |
| **Rekap → Export PDF** | Rekap dan Distribusi ke PDF di Google Drive |
| **Rekap → Isi nilai ke format SIADO** | Mengisi kolom file xlsx SIADO (yang ditempel ke *sheet* SIADO) dari Rekap, dicocokkan per NIM |
| **Reset → Hapus rekap** | Menghapus Bobot, Nilai, Rekap, Distribusi |
| **Reset → Hapus semua sheet** | Mengembalikan *spreadsheet* ke kondisi awal (tidak bisa dibatalkan) |
| **Periksa data** | Mencari data yang kosong, ganda, atau tidak valid |
| **Kunci nilai** / **Buka kunci nilai** | Memproteksi semua *sheet* setelah nilai final, atau melepasnya |
| **Salin struktur ke kelas baru** | Membuat salinan kosong untuk kelas lain |
| **Panduan** | Panduan penggunaan dan status |
| `v<yy>.<mm>.<dd>` | Versi *library* yang sedang berjalan |

## Fitur

### Daftar mahasiswa

- NIM disimpan sebagai teks, sehingga angka nol di depan dan NIM panjang tidak berubah.
- NIM ganda ditolak oleh validasi dan ditandai warna.
- Menambah mahasiswa otomatis menambah baris di semua *sheet* komponen nilai.

### Komponen nilai biasa

- Satu kolom nilai per mahasiswa, rentang 0–100.
- Warna sel mengikuti nilai (hijau = tinggi, merah = rendah).
- Nilai yang bukan angka atau di luar 0–100 ditandai merah tua. Ini termasuk nilai hasil *paste* yang lolos dari validasi bawaan.

### Subkomponen

Satu komponen nilai bisa tersusun dari beberapa subkomponen, misalnya Tugas = Tugas 1, Tugas 2, Tugas 3.

- Saat *Tambah komponen*, isi daftar subkomponen dipisah koma, atau kosongkan untuk satu kolom nilai saja.
- Untuk *sheet* yang sudah ada, buka *sheet*-nya lalu jalankan *Komponen nilai → Tambah subkomponen*. Kolom baru disisipkan sebelum kolom Nilai. Menu yang sama dipakai untuk menambah subkomponen berikutnya.
- Bila kolom Nilai sudah berisi nilai saat subkomponen pertama ditambahkan, nilai itu dipindah menjadi subkomponen pertama (namanya ditanyakan).
- Kolom Nilai menjadi rumus rata-rata semua subkomponen: jumlah nilai subkomponen / banyak subkomponen, dengan subkomponen kosong dihitung 0. Nilai kosong bila semua subkomponen masih kosong.
- Rekap tetap membaca kolom Nilai, jadi tidak ada yang berubah di rekap.
- Impor nilai dari Excel ditujukan ke subkomponen (`Tugas › Tugas 2`), bukan ke kolom Nilai. *Periksa data* dan peringatan nilai kosong juga melaporkan per subkomponen.
- Nama subkomponen bisa diganti langsung di judul kolomnya. Untuk menghapus subkomponen, hapus kolomnya; rumus Nilai menyesuaikan sendiri.

### Ujian pilihan ganda

- Masukkan nama ujian, jumlah soal, dan daftar kode soal (mis. `A,B,C`).
- Dua *sheet* dibuat:
  - **`<nama>: Kunci`**: satu baris kunci jawaban per kode soal.
  - **`<nama>: Jawaban`**: kode soal dan jawaban tiap mahasiswa. Nilai dihitung otomatis sebagai jumlah jawaban benar × 100 / jumlah soal.

### Komponen tugas

Untuk tugas yang hanya dicek dikumpulkan atau tidak, tanpa menilai isinya.

- *Buat sheet*: dalam satu dialog, masukkan nama *sheet* dan jumlah tugas (mis. `5`, menjadi Tugas 1–5) atau nama tugas dipisah koma. Susunannya: No., NIM, Nama, satu kolom kotak centang per tugas, lalu Nilai.
- Nilai = rata-rata semua tugas; tugas yang dicentang bernilai 100 dan yang tidak 0. Kedua angka bisa diubah lewat *Atur nilai dikumpulkan/tidak* (mis. tidak mengumpulkan = 40), dari *sheet* mana pun: pilih satu *sheet* tugas atau semua *sheet* tugas sekaligus.
- Tombol **Centang semua** dan **Kosongkan semua** dipasang di kanan tabel. Klik dulu satu sel di kolom tugas yang dimaksud, lalu klik tombolnya; seluruh kolom itu berubah untuk semua mahasiswa. Bila tidak ada kolom tugas yang dipilih, Anda ditanya apakah semua tugas diubah. Beberapa sel sekaligus juga bisa dicentang dengan memilihnya lalu menekan Spasi.
- *Tambah tugas* menambah kolom tugas baru tanpa mengubah centang yang sudah ada.

### Keaktifan (nilai tambahan)

Untuk nilai tambahan berupa hitungan (berapa kali mahasiswa aktif), bukan nilai 0–100.

- *Sheet* **Keaktifan**: No., NIM, Nama, **Keaktifan** (jumlah, diisi 0, 1, 2, ...), dan **Bonus** = keaktifan × poin per keaktifan.
- **Poin per keaktifan** ada di sel kuning H1 (bawaan 1). Bisa diubah langsung atau lewat menu yang sama.
- Bonus ditambahkan langsung ke Nilai Akhir: Σ(nilai komponen × bobot) / 100 + bonus + *adjust*, tetap dibatasi 0–100. Keaktifan tidak punya bobot dan tidak muncul di daftar komponen rekap.
- Rekap mendapat kolom **Bonus Keaktifan** sebelum Nilai Akhir. Jalankan *Perbarui rekap* setelah *sheet* ini dibuat.
- *Sheet* dikenali lewat metadata, jadi namanya boleh diganti. Ikut bertambah saat *Tambah mahasiswa*, dan dikosongkan (0) saat *Salin struktur ke kelas baru*.

### Remedial

- Pilih komponen yang diremedial (komponen biasa, bersubkomponen, pilihan ganda, atau pengumpulan tugas) dan cara menghitung nilai akhir: **nilai terbaik** atau **rata-rata** nilai awal dan remedial.
- Kolom **Remedial** dan **Nilai Akhir** ditambahkan di paling kanan *sheet* komponen; judul kolom Nilai menjadi *Nilai Awal*.
- Mahasiswa yang kolom Remedial-nya kosong tetap memakai nilai awal. Rekap otomatis memakai Nilai Akhir.
- Nilai remedial bisa diketik atau diimpor lewat *Impor nilai dari Excel* dengan tujuan `<komponen> › Remedial`.
- Buka menu ini lagi untuk mengganti cara hitung atau menghapus kolom remedial.

### Impor nilai dari Excel

1. Jalankan *Komponen nilai → Impor nilai dari Excel*. Pada kali pertama, *sheet* **Impor** dibuat dengan format teks.
2. Tempel data dari Excel ke *sheet* Impor mulai sel A1, sebaiknya dengan Ctrl+Shift+V.
3. Jalankan menu yang sama lagi. Dialog impor terbuka dengan pilihan berikut:
   - **Kolom NIM** (pencocok) dan **kolom nilai**. Keduanya ditebak otomatis: kolom NIM dari yang paling banyak cocok dengan daftar mahasiswa, kolom nilai default-nya kolom paling kanan yang berisi data.
   - **Baris judul:** apakah baris pertama berisi judul kolom.
   - **Skala:** *Otomatis* (0–10 bila semua nilai ≤ 10), *0–100*, atau *0–10* (dikali 10).
   - **Tujuan:** *sheet* nilai yang sudah ada (atau subkomponennya, atau kolom Remedial-nya), atau *sheet* nilai baru yang namanya diambil dari judul kolom.
   - **Timpa nilai yang sudah ada** atau hanya isi sel yang kosong.
   - **Hapus *sheet* Impor** setelah selesai.
4. Pratinjau menampilkan contoh hasil konversi, NIM yang tidak terdaftar, NIM ganda (yang dipakai kemunculan pertama), nilai tidak valid, mahasiswa tanpa nilai, dan jumlah nilai yang akan ditimpa.

Titik dan koma sama-sama dibaca sebagai tanda desimal (`7.25` = `7,25`). Nilai dibulatkan ke 2 desimal.

### Rekap

- Dialog *Buat rekap* menampilkan semua komponen nilai dengan kotak centang dan tombol ↑/↓ untuk mengatur urutan kolom.
- Pilihan dan urutan disimpan di *spreadsheet*. Keduanya dipakai lagi oleh *Perbarui rekap* dan menjadi pilihan awal saat dialog dibuka lagi.
- Komponen baru ditaruh di akhir dan tercentang, **kecuali namanya berawalan `#`** (mis. `#Kuis latihan`). Komponen seperti ini tidak ikut rekap sampai Anda mencentangnya sendiri. Menambah atau membuang awalan `#` lewat menu *Ganti nama* mengembalikan centangnya ke aturan ini.
- Sebelum rekap dibuat, muncul peringatan bila ada nilai yang belum diisi. Nilai kosong dihitung 0.

Nilai akhir = Σ(nilai komponen × bobot) / 100 + bonus keaktifan (bila ada) + *adjust*, dibatasi 0–100.

*Sheet* yang dibuat:

- **Bobot:** bobot tiap komponen. Sel Total berwarna hijau bila = 100 dan merah bila belum.
- **Nilai:** batas nilai huruf.
- **Rekap:**
  - Nilai per komponen, nilai akhir, dan nilai huruf berwarna sesuai *grade*.
  - Baris statistik: Min, Average, Average (tanpa 0) (rata-rata yang mengabaikan nilai 0, mis. mahasiswa yang tidak ikut), Median, Max, Std. Dev.
  - Kotak centang **Color scale** di kanan tabel menyalakan/mematikan skala warna merah–kuning–hijau pada nilai komponen, Nilai Akhir, dan baris Average. Statusnya dipertahankan saat rekap dibuat ulang dan tidak ikut diekspor ke PDF.
  - Baris **Adjust** untuk menggeser nilai tiap komponen dan nilai akhir. Nilai 0 dianggap tidak ikut ujian sehingga tidak digeser (juga tidak menerima sebaran bonus keaktifan saat isi SIADO).
- **Distribusi:**
  - Jumlah dan persentase mahasiswa per nilai huruf untuk nilai akhir.
  - Ringkasan nilai akhir: jumlah mahasiswa, rata-rata, median, minimum, maksimum, simpangan baku, jumlah lulus/tidak lulus, dan persentase kelulusan. **Batas lulus** (default D) bisa diubah di sel kuningnya dan tetap dipakai saat rekap diperbarui.
  - Sebaran nilai akhir per rentang 10.
  - Statistik tiap komponen: rata-rata, median, min, max, simpangan baku, % lulus, dan jumlah tiap nilai huruf (mengikuti batas di *sheet* Nilai).
  - Grafik distribusi nilai huruf, sebaran nilai akhir, dan rata-rata per komponen.

*Sheet* Nilai dan Distribusi diproteksi dengan peringatan agar formulanya tidak terubah tanpa sengaja.

### Export PDF

Mengekspor Rekap dan Distribusi sebagai PDF *landscape* ke *folder* Google Drive yang sama dengan *spreadsheet*. Nama *file* mengikuti nama *spreadsheet*.

### Isi nilai ke format SIADO

1. Unduh file xlsx nilai dari SIADO.
2. Jalankan *Rekap → Isi nilai ke format SIADO*. Pada kali pertama, *sheet* **SIADO** dibuat dengan format teks.
3. Salin seluruh isi file xlsx (Ctrl+A, Ctrl+C) dan tempel ke *sheet* SIADO mulai sel A1 dengan Ctrl+Shift+V.
4. Jalankan menu yang sama lagi. Dialog menampilkan:
   - Kolom NIM dan baris judul yang dikenali otomatis, NIM di file yang tidak terdaftar, dan mahasiswa yang tidak ada di file.
   - Daftar semua nilai Rekap (tiap komponen, Nilai Akhir, Nilai Huruf, dan Bonus Keaktifan bila ada), masing-masing dengan pilihan kolom SIADO tujuannya. Pasangannya dipilih otomatis dari judul kolom (mis. **NA** → Nilai Akhir, **NH** → Nilai Huruf, "Nilai UTS" → UTS; tiap kolom dipakai sekali). Nilai yang tidak ketemu pasangannya ditandai "tidak ketemu kolom yang cocok" agar dipilih sendiri atau dibiarkan tidak dimasukkan.
   - Pembulatan (apa adanya, bulat, 1 atau 2 desimal) dan pilihan menimpa isi yang sudah ada.
   - Bila ada bonus keaktifan dan kolom komponen ikut diisi: pilihan *Masukkan bonus keaktifan ke nilai komponen* (tercentang). SIADO menghitung nilai akhir sendiri dari komponen tanpa keaktifan, jadi bonus tiap mahasiswa disebar ke komponen yang diisi (dinaikkan sama rata, maks. 100, sisanya dialihkan ke komponen lain) sehingga Σ bobot × komponen di SIADO = Nilai Akhir di Rekap. Bobot di SIADO harus sama dengan sheet Bobot.
5. Klik *Isi nilai*. Salin kolom yang sudah terisi dan tempel sebagai nilai ke sel yang sama di file xlsx, simpan, lalu unggah ke SIADO.

Hanya baris mahasiswa yang NIM-nya terdaftar yang diisi; baris judul dan baris lain tidak diubah. Bila daftar mahasiswa berubah setelah rekap dibuat, jalankan *Perbarui rekap* dulu.

### Periksa data

Melaporkan temuan per *sheet* dan baris:

- **Mahasiswa:** NIM kosong, NIM ganda, nama kosong.
- ***Sheet* nilai:** nilai bukan angka, nilai di luar 0–100, nilai belum diisi.
- **Kolom Remedial:** nilai bukan angka atau di luar 0–100.
- **Jawaban pilihan ganda:** jawaban tanpa kode soal, atau kode soal tanpa jawaban.
- **Kunci pilihan ganda:** kunci jawaban kosong.

Penanda merah untuk nilai tidak valid juga dipasang ulang di semua *sheet* nilai, termasuk *sheet* yang dibuat oleh versi lama.

### Kunci nilai

*Kunci nilai* memproteksi semua *sheet* kecuali Impor dan SIADO, agar nilai final tidak berubah tanpa sengaja. *Buka kunci nilai* melepasnya lagi.

- **Mode biasa:** siapa pun yang mengedit, termasuk pemilik, mendapat peringatan dulu dari Google Sheets.
- **Mode ketat:** ditawarkan bila *spreadsheet* punya editor lain. Editor lain tidak bisa mengedit sama sekali; pemilik dan Anda tetap bisa.
- Selama terkunci, menu yang mengubah data ditolak. Export PDF, Periksa data, Isi nilai ke format SIADO, dan Salin struktur ke kelas baru tetap bisa dipakai.
- Hanya proteksi buatan fitur ini yang dilepas; proteksi buatan sendiri tidak disentuh. Salinan kelas baru tidak ikut terkunci.

### Salin struktur ke kelas baru

Membuat salinan *spreadsheet* di *folder* yang sama, termasuk *script*-nya, sehingga menu **Nilai** tetap ada.

- **Ikut tersalin:** komponen nilai, bobot, batas nilai huruf, serta pilihan dan urutan rekap.
- **Dikosongkan:** semua isian nilai, jawaban, nilai remedial, dan centang pengumpulan tugas.
- **Daftar mahasiswa:** bisa dikosongkan dengan jumlah baris baru, atau dipertahankan.
- **Kunci jawaban** pilihan ganda bisa dipertahankan.
- **Tidak disalin:** Rekap, Distribusi, Impor, dan SIADO. Jalankan *Perbarui rekap* di *spreadsheet* baru setelah nilai terisi.

## Sheet yang dibuat

| *Sheet* | Dibuat oleh | Isi |
|---|---|---|
| Mahasiswa | Buat daftar mahasiswa | No., NIM, Nama |
| `<nama>` | Tambah komponen / Impor | No., NIM, Nama, [subkomponen…], Nilai, [Remedial, Nilai Akhir] |
| `<nama>` | Buat *sheet* pengumpulan | No., NIM, Nama, kotak centang per tugas, Nilai, [Remedial, Nilai Akhir] |
| `<nama>: Kunci` | Buat ujian pilihan ganda | Kunci jawaban per kode soal |
| `<nama>: Jawaban` | Buat ujian pilihan ganda | Kode soal, jawaban, nilai otomatis |
| Keaktifan | Keaktifan (nilai tambahan) | No., NIM, Nama, Keaktifan, Bonus; poin per keaktifan di H1 |
| Impor | Impor nilai dari Excel | Data tempelan sementara |
| SIADO | Isi nilai ke format SIADO | Isi file xlsx SIADO yang ditempel, lalu diisi nilai |
| Bobot | Buat rekap | Bobot per komponen |
| Nilai | Buat rekap | Batas nilai huruf |
| Rekap | Buat rekap | Rekap nilai dan statistik |
| Distribusi | Buat rekap | Distribusi nilai huruf, ringkasan dan statistik, grafik |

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
Code.gs             Library NilaiLib: menu, pembuatan sheet, impor, remedial, rekap, SIADO, periksa data, salin kelas
appsscript.json     Manifes library (runtime V8 dan daftar izin)
Panduan.html        Panduan di dalam spreadsheet (Nilai → Panduan)
DialogRekap.html    Dialog pilih dan urutkan komponen rekap
DialogImpor.html    Dialog impor nilai dari Excel
DialogSalin.html    Dialog salin struktur ke kelas baru
DialogRemedial.html Dialog remedial komponen nilai
DialogSiakad.html   Dialog isi nilai ke format SIADO
assets/             Gambar tombol Centang semua / Kosongkan semua (diambil dari repo saat dipasang)
DialogHapus.html    Dialog hapus komponen nilai
DialogRename.html   Dialog ganti nama komponen nilai
pemasang/Code.gs     Skrip penghubung yang dipasang di setiap spreadsheet
pemasang/appsscript.json  Manifes skrip penghubung (dependensi library dan izin)
.clasp.json         ID proyek library untuk clasp
```

## Lisensi

[MIT](LICENSE) © 2026 Randy Cahya Wihandika
