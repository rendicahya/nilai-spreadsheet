// ===================== Library & penghubung =====================
// Proyek ini dipakai sebagai library Apps Script (identifier: NilaiLib). Setiap spreadsheet
// hanya berisi skrip penghubung (folder pemasang/) yang meneruskan semua panggilan ke sini,
// sehingga perubahan di library langsung berlaku di semua spreadsheet.
//
// Menu spreadsheet harus memanggil fungsi global milik skrip penghubung, jadi penghubung
// menyediakan slot tetap m1..m40 yang memanggil NilaiLib.menu(n). Nomor slot di bawah
// TIDAK BOLEH diubah atau dipakai ulang; fitur baru memakai nomor berikutnya (maks. 40)
// dan menambahkan fungsi m<n> di bawah.
const MENU_SLOT = {
  buatSheetMahasiswa: 1,
  tambahMahasiswa: 2,
  buatScoreSheet: 3,
  buatTestSheet: 4,
  showImporNilai: 5,
  showHapusSheetUjian: 6,
  showRenameSheetUjian: 7,
  buatSummary: 8,
  perbaruiRekap: 9,
  exportPDF: 10,
  resetRekap: 11,
  resetSemua: 12,
  periksaData: 13,
  showSalinKelas: 14,
  showPanduan: 15,
  infoVersi: 16,
  tambahSubkomponen: 17,
  showRemedial: 18,
  showIsiSiakad: 19,
  buatSheetPengumpulan: 20,
  centangSemua: 21,
  kosongkanCentang: 22,
  aturNilaiPengumpulan: 23,
  tambahTugasPengumpulan: 24,
  kunciNilai: 25,
  bukaKunciNilai: 26,
  aturKeaktifan: 27,
};

function menuFn_(nama) {
  if (!MENU_SLOT[nama]) throw new Error(`Fungsi menu tanpa slot: ${nama}`);
  return `m${MENU_SLOT[nama]}`;
}

/** Dipanggil slot menu m<n> di skrip penghubung. */
function menu(slot) {
  const nama = Object.keys(MENU_SLOT).find(k => MENU_SLOT[k] === slot);
  if (!nama) throw new Error(`Menu ${slot} tidak dikenal. Muat ulang halaman (F5).`);
  if (tolakSaatTerkunci_(nama)) return;
  migrasiSekali_();
  return MENU_FN_[nama]();
}

// Perbaikan untuk spreadsheet buatan versi lama, dijalankan sekali per spreadsheet saat
// menu pertama kali dipakai. Penandanya disimpan sebagai metadata spreadsheet.
const KUNCI_MIGRASI = "nilai.migrasi";
const VERSI_MIGRASI = "2";

function migrasiSekali_() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const meta = ss.getDeveloperMetadata().find(m => m.getKey() === KUNCI_MIGRASI);
    if (meta && meta.getValue() === VERSI_MIGRASI) return;
    perbaikiFormatLama_(ss);
    if (meta) meta.setValue(VERSI_MIGRASI);
    else ss.addDeveloperMetadata(KUNCI_MIGRASI, VERSI_MIGRASI);
  } catch (e) {
    console.warn("Migrasi gagal: " + e);
  }
}

// ===================== Pemisah argumen rumus =====================
// Rumus di kode ini ditulis dengan koma. Di sebagian lokal (mis. Indonesia) Sheets memakai
// titik koma, jadi pemisah yang dipakai dideteksi sekali per lokal dengan rumus uji, lalu
// disimpan sebagai metadata spreadsheet.
const KUNCI_PEMISAH = "nilai.pemisah";
let pemisahCache_ = null;

function pemisah_() {
  if (pemisahCache_) return pemisahCache_;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const locale = ss.getSpreadsheetLocale();
  const meta = ss.getDeveloperMetadata().find(m => m.getKey() === KUNCI_PEMISAH);
  const tersimpan = meta ? String(meta.getValue()).split("|") : [];
  if (tersimpan[0] === locale && (tersimpan[1] === "," || tersimpan[1] === ";")) {
    return (pemisahCache_ = tersimpan[1]);
  }

  let p = ",";
  const aktif = ss.getActiveSheet();
  const uji = ss.insertSheet();
  try {
    const c = uji.getRange(1, 1);
    c.setFormula("=IF(TRUE,1,0)");
    SpreadsheetApp.flush();
    if (c.getValue() !== 1) {
      c.setFormula("=IF(TRUE;1;0)");
      SpreadsheetApp.flush();
      if (c.getValue() === 1) p = ";";
    }
  } catch (e) {
    p = ";";
  } finally {
    ss.deleteSheet(uji);
    if (aktif) aktif.activate();
  }

  const nilai = `${locale}|${p}`;
  if (meta) meta.setValue(nilai);
  else ss.addDeveloperMetadata(KUNCI_PEMISAH, nilai);
  return (pemisahCache_ = p);
}

/** Sesuaikan pemisah argumen rumus (string atau array 2D) dengan lokal spreadsheet. */
function lokal_(f) {
  if (Array.isArray(f)) return f.map(lokal_);
  if (typeof f !== "string" || !f.startsWith("=") || !f.includes(",")) return f;
  if (pemisah_() === ",") return f;
  let out = "", dq = false, sq = false;
  for (const ch of f) {
    if (ch === '"' && !sq) dq = !dq;
    else if (ch === "'" && !dq) sq = !sq;
    out += ch === "," && !dq && !sq ? ";" : ch;
  }
  return out;
}

/** Dipanggil google.script.run.rpc(nama, args) dari dialog, lewat skrip penghubung. */
function rpc(nama, args) {
  if (!Object.prototype.hasOwnProperty.call(RPC_FN_, nama)) throw new Error(`Fungsi tidak dikenal: ${nama}`);
  return RPC_FN_[nama].apply(null, args || []);
}

// Slot yang sama juga didefinisikan di sini, agar Code.gs tetap berfungsi bila disalin
// langsung ke spreadsheet tanpa library (mis. lewat menu pembaruan versi lama).
function m1() { return menu(1); }
function m2() { return menu(2); }
function m3() { return menu(3); }
function m4() { return menu(4); }
function m5() { return menu(5); }
function m6() { return menu(6); }
function m7() { return menu(7); }
function m8() { return menu(8); }
function m9() { return menu(9); }
function m10() { return menu(10); }
function m11() { return menu(11); }
function m12() { return menu(12); }
function m13() { return menu(13); }
function m14() { return menu(14); }
function m15() { return menu(15); }
function m16() { return menu(16); }
function m17() { return menu(17); }
function m18() { return menu(18); }
function m19() { return menu(19); }
function m20() { return menu(20); }
function m21() { return menu(21); }
function m22() { return menu(22); }
function m23() { return menu(23); }
function m24() { return menu(24); }
function m25() { return menu(25); }
function m26() { return menu(26); }
function m27() { return menu(27); }

// Susunan menu sebagai data. Skrip penghubung menyimpannya (lihat dataPembuka) agar menu
// lengkap bisa langsung dipasang saat spreadsheet dibuka. onOpen sebagai simple trigger
// berjalan dengan izin terbatas dan tidak selalu bisa memanggil library.
// Bentuk: [judul, namaFungsi] = item, "-" = pemisah, [judul, [...]] = submenu.
function menuSpec() {
  const i = (judul, fn) => [judul, menuFn_(fn)];
  return [
    ["Mahasiswa", [
      i("Buat daftar mahasiswa", "buatSheetMahasiswa"),
      i("Tambah mahasiswa", "tambahMahasiswa"),
    ]],
    ["Komponen nilai", [
      i("Tambah komponen", "buatScoreSheet"),
      i("Tambah subkomponen", "tambahSubkomponen"),
      i("Buat ujian pilihan ganda", "buatTestSheet"),
      ["Komponen tugas", [
        i("Buat sheet", "buatSheetPengumpulan"),
        i("Tambah tugas", "tambahTugasPengumpulan"),
        "-",
        i("Atur nilai dikumpulkan/tidak", "aturNilaiPengumpulan"),
      ]],
      i("Keaktifan (nilai tambahan)", "aturKeaktifan"),
      i("Remedial", "showRemedial"),
      i("Impor nilai dari Excel", "showImporNilai"),
      "-",
      i("Hapus komponen", "showHapusSheetUjian"),
      i("Ganti nama komponen", "showRenameSheetUjian"),
    ]],
    ["Rekap", [
      i("Buat rekap", "buatSummary"),
      i("Perbarui rekap", "perbaruiRekap"),
      i("Export PDF", "exportPDF"),
      i("Isi nilai ke format SIADO", "showIsiSiakad"),
    ]],
    ["Reset", [
      i("Hapus rekap", "resetRekap"),
      i("Hapus semua sheet", "resetSemua"),
    ]],
    "-",
    i("Periksa data", "periksaData"),
    i("Kunci nilai", "kunciNilai"),
    i("Buka kunci nilai", "bukaKunciNilai"),
    i("Salin struktur ke kelas baru", "showSalinKelas"),
    "-",
    i("Panduan", "showPanduan"),
    "-",
    i(VERSION, "infoVersi"),
  ];
}

function isiMenu_(ui, menu, spec) {
  spec.forEach(e => {
    if (e === "-") menu.addSeparator();
    else if (Array.isArray(e[1])) menu.addSubMenu(isiMenu_(ui, ui.createMenu(e[0]), e[1]));
    else menu.addItem(e[0], e[1]);
  });
  return menu;
}

const PANDUAN_JUDUL = "Panduan Penggunaan";
const PANDUAN_LEBAR = 300;

/** Semua yang dibutuhkan skrip penghubung untuk memasang menu dan panduan tanpa library. */
function dataPembuka() {
  return {
    versi: VERSION,
    menu: menuSpec(),
    panduan: HtmlService.createHtmlOutputFromFile("Panduan").getContent(),
    panduanJudul: PANDUAN_JUDUL,
    panduanLebar: PANDUAN_LEBAR,
  };
}

// Panduan hanya dibuka saat spreadsheet dibuka (ada event e), bukan saat "Muat menu"
// di skrip penghubung, yang memanggil onOpen() tanpa argumen.
function onOpen(e) {
  const ui = SpreadsheetApp.getUi();
  isiMenu_(ui, ui.createMenu("Nilai"), menuSpec()).addToUi();
  if (e) showPanduan();
}

function showPanduan() {
  const html = HtmlService.createHtmlOutputFromFile("Panduan")
    .setTitle(PANDUAN_JUDUL)
    .setWidth(PANDUAN_LEBAR);
  SpreadsheetApp.getUi().showSidebar(html);
}

function getStatus() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const mahasiswaSheet = ss.getSheetByName(CONFIG.MAHASISWA_SHEET);
  const jumlahMahasiswa = mahasiswaSheet ? Math.max(0, mahasiswaSheet.getLastRow() - 1) : 0;

  const jumlahKomponen = getExamSheets(ss).length;

  const weightsSheet = ss.getSheetByName(CONFIG.WEIGHTS_SHEET);
  let totalBobot = null;
  if (weightsSheet) {
    const lastRow = weightsSheet.getLastRow();
    totalBobot = lastRow >= 2
      ? weightsSheet.getRange(lastRow, 3).getValue()
      : 0;
  }

  return { jumlahMahasiswa, jumlahKomponen, totalBobot };
}

const CONFIG = {
  MAHASISWA_SHEET: "Mahasiswa",
  WEIGHTS_SHEET: "Bobot",
  GRADE_SHEET: "Nilai",
  SUMMARY_SHEET: "Rekap",
  DISTRIBUTION_SHEET: "Distribusi",
  IMPORT_SHEET: "Impor",
  SIAKAD_SHEET: "SIADO",
  EXCLUDED_SHEETS: ["Home", "Mahasiswa", "Bobot", "Nilai", "Rekap", "Distribusi", "Impor", "SIADO", "SIAKAD"],
  KEY_SUFFIX: ": Kunci",
  ANSWER_SUFFIX: ": Jawaban",

  COLUMN_WIDTHS: {
    NO: 60,
    NIM: 120,
    NAMA: "auto", // menyesuaikan isi sel terpanjang (lihat sesuaikanLebarKolom_)
    SCORE: 100,
    QUESTION: 50,
    CODE: 90
  },

  GRADE_DATA: [
    [0, 44, "E"],
    [44, 50, "D"],
    [50, 55, "D+"],
    [55, 60, "C"],
    [60, 69, "C+"],
    [69, 75, "B"],
    [75, 80, "B+"],
    [80, 100, "A"]
  ],

  // Nilai huruf terendah yang dihitung lulus di statistik Distribusi (bisa diubah di sheet itu)
  BATAS_LULUS_DEFAULT: "D"
};

function getExamSheets(ss) {
  return ss.getSheets()
    .filter(sheet => !CONFIG.EXCLUDED_SHEETS.includes(sheet.getName()))
    .filter(sheet => !sheet.getName().endsWith(CONFIG.KEY_SUFFIX))
    .filter(sheet => !isKeaktifan_(sheet))
    .map(sheet => sheet.getName())
    .map(name => ({
      sheetName: name,
      label: name.endsWith(CONFIG.ANSWER_SUFFIX)
        ? name.slice(0, -CONFIG.ANSWER_SUFFIX.length)
        : name
    }));
}

function validasiSebelumRekap(ss, ui, examSheets, mahasiswaCount) {
  if (examSheets.length === 0) {
    ui.alert("Tidak ada sheet ujian. Tambahkan sheet nilai terlebih dahulu.");
    return false;
  }

  for (const exam of examSheets) {
    const sh = ss.getSheetByName(exam.sheetName);
    if (sh.getLastRow() - 1 < mahasiswaCount) {
      ui.alert(`Sheet "${exam.sheetName}" memiliki baris lebih sedikit dari jumlah mahasiswa (${mahasiswaCount}).`);
      return false;
    }
  }

  return true;
}

function getMahasiswaFormulas(mahasiswaCount, startRow) {
  const offset = startRow || 2;
  return Array.from({ length: mahasiswaCount }, (_, i) => {
    const row = offset + i;
    return [
      `=${CONFIG.MAHASISWA_SHEET}!A${row}`,
      `=${CONFIG.MAHASISWA_SHEET}!B${row}`,
      `=${CONFIG.MAHASISWA_SHEET}!C${row}`
    ];
  });
}


// ---- Dialog isian umum (DialogForm.html) ----
// spec: { intro, tombol, aksi, konteks, fields: [...] }. aksi = nama fungsi di RPC_FN_ yang
// dipanggil dengan (nilai, timpa, konteks) dan mengembalikan { ok } / { ok:false, pesan } /
// { ok:false, konfirmasi: "teks" } (dialog bertanya, lalu memanggil ulang dengan timpa = true).
function tampilkanForm_(judul, spec, tinggi) {
  const tpl = HtmlService.createTemplateFromFile("DialogForm");
  tpl.spec = spec;
  SpreadsheetApp.getUi().showModalDialog(tpl.evaluate().setWidth(400).setHeight(tinggi), judul);
}

// Teks konfirmasi bila ada sheet berisi data yang akan dibuat ulang; null bila tidak ada
function konfirmasiTimpa_(ss, names) {
  const ada = names.filter(n => {
    const s = ss.getSheetByName(n);
    return s && s.getLastRow() > 1;
  });
  if (!ada.length) return null;
  return `Sheet ${ada.map(n => `"${n}"`).join(" dan ")} sudah ada dan berisi data. `
    + "Sheet akan dihapus dan dibuat ulang. Lanjutkan?";
}

function bacaBulat_(s, min, max, label) {
  const n = Number(String(s ?? "").trim());
  if (String(s ?? "").trim() === "" || !Number.isInteger(n) || n < min) {
    return { pesan: `${label} harus berupa angka bulat${min > 0 ? " positif" : ""}.` };
  }
  if (n > max) return { pesan: `${label} terlalu besar (maks ${max}).` };
  return { n };
}

function buatSheetMahasiswa() {
  tampilkanForm_("Buat Daftar Mahasiswa", {
    tombol: "Buat",
    aksi: "buatMahasiswaDariDialog",
    fields: [{ id: "jumlah", label: "Jumlah mahasiswa:", type: "number", min: 1, max: 1000, step: 1 }],
  }, 190);
}

function buatMahasiswaDariDialog(nilai, timpa) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const b = bacaBulat_(nilai.jumlah, 1, 1000, "Jumlah mahasiswa");
  if (b.pesan) return { ok: false, pesan: b.pesan };
  const jumlah = b.n;
  if (!timpa) {
    const k = konfirmasiTimpa_(ss, [CONFIG.MAHASISWA_SHEET]);
    if (k) return { ok: false, konfirmasi: k };
  }

  const sheet = recreateSheet(ss, CONFIG.MAHASISWA_SHEET);
  const headers = [["No.", "NIM", "Nama"]];
  const data = Array.from({ length: jumlah }, (_, i) => [i + 1, "", ""]);

  sheet.getRange(1, 1, 1, headers[0].length).setValues(headers);
  sheet.getRange(2, 1, jumlah, 3).setValues(data);

  formatHeader(sheet.getRange("A1:C1"));
  applyTableBorder(sheet, 1, 1, jumlah + 1, 3);

  pasangValidasiNIM(sheet, jumlah);

  setColumnWidths(sheet, [
    CONFIG.COLUMN_WIDTHS.NO,
    CONFIG.COLUMN_WIDTHS.NIM,
    CONFIG.COLUMN_WIDTHS.NAMA
  ]);

  sheet.setFrozenRows(1);
  removeDefaultSheet1(ss);
  sheet.activate();
  return { ok: true };
}

function tambahMahasiswa() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mahasiswaSheet = ss.getSheetByName(CONFIG.MAHASISWA_SHEET);

  if (!mahasiswaSheet) {
    ui.alert(`Sheet "${CONFIG.MAHASISWA_SHEET}" tidak ditemukan. Buat daftar mahasiswa terlebih dahulu.`);
    return;
  }

  const jumlahLama = mahasiswaSheet.getLastRow() - 1;
  tampilkanForm_("Tambah Mahasiswa", {
    intro: `Saat ini ${jumlahLama} mahasiswa.`,
    tombol: "Tambah",
    aksi: "tambahMahasiswaDariDialog",
    fields: [{
      id: "jumlah", label: "Jumlah mahasiswa yang ditambahkan:", type: "number",
      min: 1, max: Math.max(1, 1000 - jumlahLama), step: 1,
    }],
  }, 220);
}

function tambahMahasiswaDariDialog(nilai) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mahasiswaSheet = ss.getSheetByName(CONFIG.MAHASISWA_SHEET);
  if (!mahasiswaSheet) return { ok: false, pesan: `Sheet "${CONFIG.MAHASISWA_SHEET}" tidak ditemukan.` };
  const jumlahLama = mahasiswaSheet.getLastRow() - 1;
  const b = bacaBulat_(nilai.jumlah, 1, Infinity, "Jumlah mahasiswa");
  if (b.pesan) return { ok: false, pesan: b.pesan };
  if (jumlahLama + b.n > 1000) return { ok: false, pesan: "Total jumlah mahasiswa terlalu besar (maks 1000)." };

  tambahBarisMahasiswa(ss, b.n);
  ss.toast(`${b.n} mahasiswa berhasil ditambahkan. Jalankan "Perbarui rekap" untuk memperbarui rekap.`,
    "Tambah Mahasiswa", 8);
  return { ok: true };
}

function pasangValidasiNIM(sheet, jumlah) {
  sheet.getRange(2, 2, jumlah, 1).setNumberFormat("@");

  const nimRange = sheet.getRange(2, 2, jumlah, 1);

  const nimValidation = SpreadsheetApp.newDataValidation()
    .requireFormulaSatisfied(rumusNIMUnik_(jumlah, "=1"))
    .setAllowInvalid(false)
    .setHelpText("NIM sudah digunakan oleh mahasiswa lain.")
    .build();
  nimRange.setDataValidation(nimValidation);

  const nimDuplicateRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(rumusNIMUnik_(jumlah, ">1"))
    .setBackground("#F4CCCC")
    .setRanges([nimRange])
    .build();
  sheet.setConditionalFormatRules([nimDuplicateRule]);
}

// Rumus validasi dan format bersyarat disimpan apa adanya, tidak diterjemahkan ke pemisah
// lokal spreadsheet. Di lokal Indonesia (pemisah ";") rumus berkoma jadi tidak valid, jadi
// rumus di sini sengaja ditulis tanpa koma sama sekali.
function rumusNIMUnik_(jumlah, banding) {
  return `=SUMPRODUCT(--($B$2:$B$${jumlah + 1}=B2))${banding}`;
}

function rumusNilaiTidakValid_(cell) {
  return `=((${cell}<>"")*(NOT(ISNUMBER(${cell}))+(${cell}<0)+(${cell}>100)))>0`;
}

// Memperbaiki aturan berkoma dari versi lama di spreadsheet yang sudah ada, dan menghapus
// cetak tebal kolom Nilai hasil rumus. Aman dijalankan berulang.
function perbaikiFormatLama_(ss) {
  ss.getSheets().forEach(sheet => {
    const rules = sheet.getConditionalFormatRules();
    let berubah = false;
    const baru = rules.map(r => {
      const bc = r.getBooleanCondition();
      if (!bc || bc.getCriteriaType() !== SpreadsheetApp.BooleanCriteria.CUSTOM_FORMULA) return r;
      const f = String(bc.getCriteriaValues()[0]);
      if (!f.includes(",")) return r;
      const rg = r.getRanges()[0];
      const cell = columnToLetter(rg.getColumn()) + rg.getRow();
      let fBaru = null;
      if (f.includes("NOT(ISNUMBER(")) fBaru = rumusNilaiTidakValid_(cell);
      else if (/^=COUNTIF\(\$B\$2:\$B\$\d+,B2\)>1$/.test(f)) fBaru = f.replace(/^=COUNTIF\((\$B\$2:\$B\$\d+),B2\)>1$/, "=SUMPRODUCT(--($1=B2))>1");
      if (!fBaru) return r;
      berubah = true;
      return r.copy().whenFormulaSatisfied(fBaru).build();
    });
    if (berubah) sheet.setConditionalFormatRules(baru);
  });

  const mhs = ss.getSheetByName(CONFIG.MAHASISWA_SHEET);
  if (mhs && mhs.getLastRow() >= 2) {
    const dv = mhs.getRange(2, 2).getDataValidation();
    const f = dv && dv.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.CUSTOM_FORMULA
      ? String(dv.getCriteriaValues()[0]) : "";
    if (f.includes(",")) pasangValidasiNIM(mhs, mhs.getLastRow() - 1);
  }

  getScoreSheetNames(ss).forEach(nama => {
    const sheet = ss.getSheetByName(nama);
    const s = strukturSheetNilai_(sheet);
    if (s.sub.length && sheet.getLastRow() >= 2) {
      sheet.getRange(2, s.nilaiCol, sheet.getLastRow() - 1, 1).setFontWeight("normal");
    }
  });
}

// Menambah baris kosong di Mahasiswa dan semua sheet komponen nilai
function tambahBarisMahasiswa(ss, jumlahTambah) {
  const mahasiswaSheet = ss.getSheetByName(CONFIG.MAHASISWA_SHEET);
  const jumlahLama = mahasiswaSheet.getLastRow() - 1;
  const jumlahBaru = jumlahLama + jumlahTambah;
  const startRow = jumlahLama + 2;

  const dataBaru = Array.from({ length: jumlahTambah }, (_, i) => [jumlahLama + i + 1, "", ""]);
  mahasiswaSheet.getRange(startRow, 1, jumlahTambah, 3).setValues(dataBaru);

  applyTableBorder(mahasiswaSheet, 1, 1, jumlahBaru + 1, 3);
  pasangValidasiNIM(mahasiswaSheet, jumlahBaru);

  tambahMahasiswaKeKomponen(ss, jumlahLama, jumlahTambah, jumlahBaru);
}

// Menghapus baris terbawah di Mahasiswa dan semua sheet komponen nilai
function kurangiBarisMahasiswa(ss, jumlahKurang) {
  const mahasiswaSheet = ss.getSheetByName(CONFIG.MAHASISWA_SHEET);
  const jumlahLama = mahasiswaSheet.getLastRow() - 1;
  const jumlahBaru = jumlahLama - jumlahKurang;
  const startRow = jumlahBaru + 2;

  [mahasiswaSheet, ...getExamSheets(ss).map(exam => ss.getSheetByName(exam.sheetName)), sheetKeaktifan_(ss)]
    .filter(Boolean)
    .forEach(sheet => {
      const lastRow = sheet.getLastRow();
      if (lastRow >= startRow) sheet.deleteRows(startRow, lastRow - startRow + 1);
    });

  pasangValidasiNIM(mahasiswaSheet, jumlahBaru);
}

function tambahMahasiswaKeKomponen(ss, jumlahLama, jumlahTambah, jumlahBaru) {
  const startRow = jumlahLama + 2;
  const mahasiswaFormulas = getMahasiswaFormulas(jumlahTambah, startRow);

  getExamSheets(ss).forEach(exam => {
    const sheet = ss.getSheetByName(exam.sheetName);
    const fullLastCol = sheet.getLastColumn();
    const rem = infoRemedial_(sheet);
    // Kolom nilai komponen itu sendiri; kolom Remedial & Nilai Akhir (bila ada) ada sesudahnya
    const lastCol = rem ? rem.asalCol : fullLastCol;
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const isJawaban = exam.sheetName.endsWith(CONFIG.ANSWER_SUFFIX);

    sheet.getRange(startRow, 1, jumlahTambah, 3).setFormulas(lokal_(mahasiswaFormulas));

    if (isJawaban) {
      const codeCol = headers.indexOf("Kode Soal") + 1;
      const scoreCol = lastCol;
      const jumlahSoal = scoreCol - codeCol - 1;
      const firstQuestionCol = codeCol + 1;
      const lastQuestionCol = firstQuestionCol + jumlahSoal - 1;

      const kunciSheetName = exam.sheetName.slice(0, -CONFIG.ANSWER_SUFFIX.length) + CONFIG.KEY_SUFFIX;
      const kunciSheet = ss.getSheetByName(kunciSheetName);
      const kodeSoalList = kunciSheet
        ? kunciSheet.getRange(2, 1, Math.max(kunciSheet.getLastRow() - 1, 0), 1)
          .getValues()
          .flat()
          .filter(kode => kode !== "")
        : [];

      if (kodeSoalList.length > 0) {
        const codeValidation = SpreadsheetApp.newDataValidation()
          .requireValueInList(kodeSoalList, true)
          .setAllowInvalid(false)
          .build();
        sheet.getRange(startRow, codeCol, jumlahTambah, 1).setDataValidation(codeValidation);
      }

      const codeLetter = columnToLetter(codeCol);
      const firstLetter = columnToLetter(firstQuestionCol);
      const lastLetter = columnToLetter(lastQuestionCol);
      const keyFirstLetter = columnToLetter(2);
      const keyLastLetter = columnToLetter(jumlahSoal + 1);

      const scoreFormulas = Array.from({ length: jumlahTambah }, (_, i) => {
        const row = startRow + i;
        const answerRange = `${firstLetter}${row}:${lastLetter}${row}`;
        const codeCell = `${codeLetter}${row}`;
        const keyTable = `${refSheet_(kunciSheetName)}!${keyFirstLetter}2:${keyLastLetter}1000`;
        const keyCodeColumn = `${refSheet_(kunciSheetName)}!A2:A1000`;
        const keyRow = `INDEX(${keyTable},MATCH(${codeCell},${keyCodeColumn},0),0)`;
        return [
          `=IF(${codeCell}="","",SUMPRODUCT(--(${answerRange}=${keyRow}))*(100/${jumlahSoal}))`
        ];
      });

      const pgScoreRange = sheet.getRange(startRow, scoreCol, jumlahTambah, 1);
      pgScoreRange.setFormulas(lokal_(scoreFormulas));
      pgScoreRange.setFontWeight("bold");
      applyDynamicNumberFormat(pgScoreRange);
      applyColorScale(sheet, pgScoreRange);
    } else if (infoPengumpulan_(sheet)) {
      rapikanSheetPengumpulan_(sheet, jumlahBaru, startRow);
    } else if (strukturSheetNilai_(sheet).sub.length) {
      rapikanSheetSub_(sheet, jumlahBaru, lastCol);
    } else {
      const scoreCol = lastCol;
      const scoreRange = sheet.getRange(startRow, scoreCol, jumlahTambah, 1);

      scoreRange.setDataValidation(validasiNilai_());
      applyDynamicNumberFormat(scoreRange);
      applyColorScale(sheet, scoreRange);
      applyInvalidScoreRule(sheet, sheet.getRange(2, scoreCol, jumlahBaru, 1));
    }

    if (rem) rapikanRemedial_(sheet, jumlahBaru);
    applyTableBorder(sheet, 1, 1, jumlahBaru + 1, fullLastCol);
  });

  const keaktifan = sheetKeaktifan_(ss);
  if (keaktifan) rapikanKeaktifan_(keaktifan, jumlahBaru, startRow);
}

function buatScoreSheet() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mahasiswaSheet = ss.getSheetByName(CONFIG.MAHASISWA_SHEET);

  if (!mahasiswaSheet) {
    ui.alert(`Sheet "${CONFIG.MAHASISWA_SHEET}" tidak ditemukan. Buat daftar mahasiswa terlebih dahulu.`);
    return;
  }

  const mahasiswaCount = mahasiswaSheet.getLastRow() - 1;

  if (mahasiswaCount <= 0) {
    ui.alert("Data mahasiswa kosong.");
    return;
  }

  const response = ui.prompt(
    "Nama Sheet Nilai",
    "Masukkan nama sheet:",
    ui.ButtonSet.OK_CANCEL
  );

  if (response.getSelectedButton() !== ui.Button.OK) return;

  const namaSheet = response.getResponseText().trim();

  if (!namaSheet) {
    ui.alert("Nama sheet tidak boleh kosong.");
    return;
  }

  if (CONFIG.EXCLUDED_SHEETS.includes(namaSheet)) {
    ui.alert(`Nama sheet "${namaSheet}" dicadangkan untuk sistem dan tidak boleh dipakai.`);
    return;
  }

  if (namaSheet.length > 100) {
    ui.alert("Nama sheet terlalu panjang.");
    return;
  }

  const subResponse = ui.prompt(
    "Subkomponen (opsional)",
    "Bila nilai ini tersusun dari beberapa bagian, masukkan namanya dipisah koma "
      + "(contoh: Tugas 1, Tugas 2, Tugas 3). Nilai = rata-rata semua bagian, yang kosong dihitung 0.\n\n"
      + "Kosongkan untuk satu kolom nilai saja. Subkomponen juga bisa ditambah nanti.",
    ui.ButtonSet.OK_CANCEL
  );

  if (subResponse.getSelectedButton() !== ui.Button.OK) return;

  const namaSub = parseNamaSub_(subResponse.getResponseText());
  if (namaSub.length) {
    const err = cekNamaSub_(namaSub, []);
    if (err) {
      ui.alert(err);
      return;
    }
  }

  if (!confirmOverwriteIfExists(ui, ss, namaSheet)) return;

  const sheet = buatScoreSheetBaru(ss, namaSheet, mahasiswaCount);
  if (namaSub.length) sisipkanSub_(sheet, mahasiswaCount, namaSub, null);
  removeDefaultSheet1(ss);
}

function buatScoreSheetBaru(ss, namaSheet, mahasiswaCount) {
  const sheet = recreateSheet(ss, namaSheet);

  sheet
    .getRange(1, 1, 1, 4)
    .setValues([["No.", "NIM", "Nama", "Nilai"]]);

  formatHeader(sheet.getRange("A1:D1"));

  sheet
    .getRange(2, 1, mahasiswaCount, 3)
    .setFormulas(lokal_(getMahasiswaFormulas(mahasiswaCount)));

  sheet
    .getRange(2, 4, mahasiswaCount, 1)
    .setDataValidation(validasiNilai_());

  const scoreRange = sheet.getRange(2, 4, mahasiswaCount, 1);
  applyDynamicNumberFormat(scoreRange);
  applyColorScale(sheet, scoreRange);
  applyInvalidScoreRule(sheet, scoreRange);

  applyTableBorder(sheet, 1, 1, mahasiswaCount + 1, 4);

  setColumnWidths(sheet, [
    CONFIG.COLUMN_WIDTHS.NO,
    CONFIG.COLUMN_WIDTHS.NIM,
    CONFIG.COLUMN_WIDTHS.NAMA,
    CONFIG.COLUMN_WIDTHS.SCORE
  ]);

  sheet.setFrozenRows(1);
  return sheet;
}

// ===================== Subkomponen =====================
// Sheet nilai biasa bisa punya beberapa kolom subkomponen (mis. Tugas 1, Tugas 2) di antara
// Nama dan Nilai: No. | NIM | Nama | Sub 1 .. Sub n | Nilai. Kolom Nilai tetap paling kanan
// (dibaca Rekap lewat COUNTA baris judul) dan berisi rumus rata-rata subkomponen; sel
// subkomponen yang kosong dihitung 0. Nilai kosong bila semua subkomponen masih kosong.

const KOLOM_SUB_PERTAMA = 4;
const MAKS_SUB = 50;
const PEMISAH_SUB = " › ";

function validasiNilai_() {
  return SpreadsheetApp.newDataValidation()
    .requireNumberBetween(0, 100)
    .setAllowInvalid(false)
    .setHelpText("Nilai harus antara 0 dan 100")
    .build();
}

function rumusRataSub_(row, nilaiCol) {
  const rg = `${columnToLetter(KOLOM_SUB_PERTAMA)}${row}:${columnToLetter(nilaiCol - 1)}${row}`;
  return `=IF(COUNT(${rg})=0,"",SUM(${rg})/COLUMNS(${rg}))`;
}

// Struktur sheet nilai biasa. sub kosong bila sheet hanya punya satu kolom Nilai.
// Sheet dianggap bersubkomponen hanya bila kolom terakhirnya berisi rumus rata-rata dari
// fitur ini, supaya kolom tambahan buatan sendiri tidak ikut ditimpa.
function strukturSheetNilai_(sheet) {
  const nilaiCol = Math.max(KOLOM_SUB_PERTAMA, kolomNilaiDasar_(sheet));
  const hasil = { nilaiCol, sub: [], lain: nilaiCol > KOLOM_SUB_PERTAMA };
  if (nilaiCol <= KOLOM_SUB_PERTAMA || sheet.getLastRow() < 2) return hasil;

  const rumus = sheet.getRange(2, nilaiCol).getFormula();
  if (!/^=IF\(COUNT\(/i.test(rumus)) return hasil;

  const header = sheet.getRange(1, 1, 1, nilaiCol).getValues()[0];
  for (let c = KOLOM_SUB_PERTAMA; c < nilaiCol; c++) {
    hasil.sub.push({ col: c, nama: String(header[c - 1]) });
  }
  hasil.lain = false;
  return hasil;
}

function parseNamaSub_(teks) {
  return String(teks || "").split(",").map(s => s.trim()).filter(Boolean);
}

function cekNamaSub_(nama, sudahAda) {
  if (!nama.length) return "Nama subkomponen tidak boleh kosong.";
  if (sudahAda.length + nama.length > MAKS_SUB) return `Subkomponen terlalu banyak (maks ${MAKS_SUB}).`;
  const dipakai = new Set(["no.", "nim", "nama", "nilai", ...sudahAda.map(n => n.toLowerCase())]);
  for (const n of nama) {
    if (n.length > 100) return `Nama subkomponen "${n.slice(0, 20)}…" terlalu panjang.`;
    const k = n.toLowerCase();
    if (dipakai.has(k)) return `Nama "${n}" sudah dipakai di sheet ini.`;
    dipakai.add(k);
  }
  return null;
}

// Menyisipkan kolom subkomponen sebelum kolom Nilai. Bila namaPindahan diisi, isi kolom
// Nilai yang lama dipindah ke subkomponen pertama bernama namaPindahan.
function sisipkanSub_(sheet, count, nama, namaPindahan) {
  const lama = strukturSheetNilai_(sheet);
  const judul = namaPindahan ? [namaPindahan, ...nama] : nama;
  const nilaiCol = lama.nilaiCol + judul.length;

  sheet.insertColumnsBefore(lama.nilaiCol, judul.length);
  sheet.getRange(1, lama.nilaiCol, 1, judul.length).setValues([judul]);

  if (namaPindahan) {
    const isi = sheet.getRange(2, nilaiCol, count, 1).getValues();
    sheet.getRange(2, lama.nilaiCol, count, 1).setValues(isi);
  }

  rapikanSheetSub_(sheet, count, nilaiCol);
  if (infoRemedial_(sheet)) rapikanRemedial_(sheet, count);
}

// Memasang ulang format, validasi, rumus Nilai, dan border sheet bersubkomponen.
function rapikanSheetSub_(sheet, count, nilaiCol) {
  const jumlahSub = nilaiCol - KOLOM_SUB_PERTAMA;

  formatHeader(sheet.getRange(1, 1, 1, nilaiCol));

  const input = sheet.getRange(2, KOLOM_SUB_PERTAMA, count, jumlahSub);
  input.setDataValidation(validasiNilai_()).setFontWeight("normal");
  applyDynamicNumberFormat(input);

  const nilai = sheet.getRange(2, nilaiCol, count, 1);
  nilai
    .setDataValidation(null)
    .setFormulas(lokal_(Array.from({ length: count }, (_, i) => [rumusRataSub_(i + 2, nilaiCol)])))
    .setFontWeight("normal");
  applyDynamicNumberFormat(nilai);

  const semua = sheet.getRange(2, KOLOM_SUB_PERTAMA, count, jumlahSub + 1);
  sheet.setConditionalFormatRules([]);
  applyColorScale(sheet, semua);
  applyInvalidScoreRule(sheet, semua);

  applyTableBorder(sheet, 1, 1, count + 1, nilaiCol);
  for (let c = KOLOM_SUB_PERTAMA; c <= nilaiCol; c++) {
    sheet.setColumnWidth(c, CONFIG.COLUMN_WIDTHS.SCORE);
  }
}

function tambahSubkomponen() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const namaSheet = sheet.getName();

  if (!getScoreSheetNames(ss).includes(namaSheet)) {
    ui.alert(
      "Tambah Subkomponen",
      "Buka dulu sheet nilai yang ingin diberi subkomponen (bukan sheet ujian pilihan ganda atau sheet sistem), "
        + "lalu jalankan menu ini lagi.",
      ui.ButtonSet.OK
    );
    return;
  }

  if (infoPengumpulan_(sheet)) {
    ui.alert(
      "Tambah Subkomponen",
      `Sheet "${namaSheet}" adalah sheet pengumpulan tugas. Gunakan menu Komponen tugas → Tambah tugas.`,
      ui.ButtonSet.OK
    );
    return;
  }

  const mahasiswaSheet = ss.getSheetByName(CONFIG.MAHASISWA_SHEET);
  const count = mahasiswaSheet ? mahasiswaSheet.getLastRow() - 1 : 0;
  if (count <= 0) {
    ui.alert("Data mahasiswa kosong.");
    return;
  }
  if (sheet.getLastRow() - 1 < count) {
    ui.alert(`Sheet "${namaSheet}" memiliki baris lebih sedikit dari jumlah mahasiswa (${count}).`);
    return;
  }

  const struktur = strukturSheetNilai_(sheet);
  if (struktur.lain) {
    ui.alert(
      `Sheet "${namaSheet}" punya kolom tambahan yang tidak dikenali, sehingga subkomponen tidak bisa ditambahkan otomatis. `
        + "Sheet nilai yang bisa diberi subkomponen berisi kolom No., NIM, Nama, lalu Nilai."
    );
    return;
  }

  const sudahAda = struktur.sub.map(s => s.nama);
  const response = ui.prompt(
    `Tambah Subkomponen: ${namaSheet}`,
    (sudahAda.length ? `Subkomponen saat ini: ${sudahAda.join(", ")}\n\n` : "")
      + "Nama subkomponen baru, dipisah koma bila lebih dari satu (contoh: Tugas 2, Tugas 3).\n"
      + "Kolom Nilai menjadi rata-rata semua subkomponen; yang kosong dihitung 0.",
    ui.ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() !== ui.Button.OK) return;

  const nama = parseNamaSub_(response.getResponseText());
  let err = cekNamaSub_(nama, sudahAda);
  if (err) {
    ui.alert(err);
    return;
  }

  // Sheet tanpa subkomponen yang kolom Nilainya sudah terisi: nilai itu dijadikan subkomponen pertama
  let namaPindahan = null;
  if (!struktur.sub.length) {
    const terisi = sheet.getRange(2, struktur.nilaiCol, count, 1).getValues().some(r => r[0] !== "");
    if (terisi) {
      const usul = `${namaSheet} 1`;
      const r2 = ui.prompt(
        "Nilai yang Sudah Ada",
        "Kolom Nilai di sheet ini sudah berisi nilai. Nilai itu dipindah menjadi subkomponen pertama, "
          + "karena kolom Nilai akan berisi rata-rata.\n\n"
          + `Nama subkomponen untuk nilai tersebut (kosongkan untuk "${usul}"):`,
        ui.ButtonSet.OK_CANCEL
      );
      if (r2.getSelectedButton() !== ui.Button.OK) return;
      namaPindahan = r2.getResponseText().trim() || usul;
      err = cekNamaSub_([namaPindahan, ...nama], sudahAda);
      if (err) {
        ui.alert(err);
        return;
      }
    }
  }

  sisipkanSub_(sheet, count, nama, namaPindahan);
}

function jumlahMahasiswa_(ss) {
  const sheet = ss.getSheetByName(CONFIG.MAHASISWA_SHEET);
  return sheet ? Math.max(0, sheet.getLastRow() - 1) : 0;
}

// ===================== Remedial =====================
// Komponen apa pun (biasa, bersubkomponen, pilihan ganda, pengumpulan tugas) bisa diberi dua
// kolom paling kanan: Remedial (diisi) dan Nilai Akhir (rumus). Rekap membaca kolom terakhir,
// jadi otomatis memakai Nilai Akhir. Bila Remedial kosong, Nilai Akhir = nilai awal; bila
// terisi, nilai terbaik atau rata-rata keduanya. Cara hitung dibaca kembali dari rumusnya.

const JUDUL_REMEDIAL = "Remedial";
const JUDUL_NILAI_AKHIR = "Nilai Akhir";
const JUDUL_NILAI = "Nilai";
const JUDUL_NILAI_AWAL = "Nilai Awal";
const MODE_REMEDIAL = {
  terbaik: "nilai terbaik",
  rata: "rata-rata nilai awal dan remedial",
};

function infoRemedial_(sheet) {
  const last = sheet.getLastColumn();
  if (last < 6) return null;
  const h = sheet.getRange(1, last - 1, 1, 2).getValues()[0];
  if (String(h[0]).trim() !== JUDUL_REMEDIAL || String(h[1]).trim() !== JUDUL_NILAI_AKHIR) return null;
  const rumus = sheet.getLastRow() >= 2 ? sheet.getRange(2, last).getFormula() : "";
  return {
    asalCol: last - 2,
    remCol: last - 1,
    akhirCol: last,
    mode: /MAX\(/i.test(rumus) ? "terbaik" : "rata",
  };
}

// Kolom nilai milik komponen itu sendiri (sebelum kolom Remedial bila ada)
function kolomNilaiDasar_(sheet) {
  const rem = infoRemedial_(sheet);
  return rem ? rem.asalCol : sheet.getLastColumn();
}

// Nama sheet untuk dirujuk di rumus: selalu dikutip, petik di dalamnya digandakan
function refSheet_(nama) {
  return `'${String(nama).replace(/'/g, "''")}'`;
}

function rumusRemedial_(row, asalCol, remCol, mode) {
  const a = columnToLetter(asalCol) + row;
  const r = columnToLetter(remCol) + row;
  const gabung = mode === "terbaik" ? `MAX(N(${a}),${r})` : `(N(${a})+${r})/2`;
  return `=IF(${r}="",IF(${a}="","",${a}),${gabung})`;
}

// Membuang aturan format bersyarat yang rentangnya dimulai di salah satu kolom ini
function hapusAturanKolom_(sheet, kolom) {
  sheet.setConditionalFormatRules(
    sheet.getConditionalFormatRules().filter(rule => !rule.getRanges().some(rg => kolom.includes(rg.getColumn())))
  );
}

function rapikanRemedial_(sheet, count, mode) {
  const rem = infoRemedial_(sheet);
  if (!rem) return;
  const cara = mode || rem.mode;

  formatHeader(sheet.getRange(1, rem.remCol, 1, 2));

  const input = sheet.getRange(2, rem.remCol, count, 1);
  input.setDataValidation(validasiNilai_()).setFontWeight("normal");
  applyDynamicNumberFormat(input);

  const akhir = sheet.getRange(2, rem.akhirCol, count, 1);
  akhir
    .setDataValidation(null)
    .setFormulas(lokal_(Array.from({ length: count }, (_, i) => [rumusRemedial_(i + 2, rem.asalCol, rem.remCol, cara)])))
    .setFontWeight("bold");
  applyDynamicNumberFormat(akhir);

  hapusAturanKolom_(sheet, [rem.remCol, rem.akhirCol]);
  applyColorScale(sheet, sheet.getRange(2, rem.remCol, count, 2));
  applyInvalidScoreRule(sheet, input);

  applyTableBorder(sheet, 1, 1, count + 1, rem.akhirCol);
  sheet.setColumnWidth(rem.remCol, CONFIG.COLUMN_WIDTHS.SCORE);
  sheet.setColumnWidth(rem.akhirCol, CONFIG.COLUMN_WIDTHS.SCORE);
  posisikanTombol_(sheet);
}

function showRemedial() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (jumlahMahasiswa_(ss) <= 0) {
    ui.alert("Data mahasiswa kosong.");
    return;
  }
  if (getExamSheets(ss).length === 0) {
    ui.alert("Belum ada komponen nilai.");
    return;
  }
  const html = HtmlService.createHtmlOutputFromFile("DialogRemedial")
    .setWidth(420)
    .setHeight(400);
  ui.showModalDialog(html, "Remedial");
}

// Dipanggil DialogRemedial saat dibuka
function getRemedialInfo() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return {
    aktif: ss.getActiveSheet().getName(),
    komponen: getExamSheets(ss).map(exam => {
      const rem = infoRemedial_(ss.getSheetByName(exam.sheetName));
      return { nama: exam.sheetName, ada: !!rem, mode: rem ? rem.mode : "terbaik" };
    }),
  };
}

function sheetKomponen_(ss, nama) {
  if (!getExamSheets(ss).some(e => e.sheetName === nama)) throw new Error(`Komponen "${nama}" tidak ditemukan.`);
  return ss.getSheetByName(nama);
}

// Menambah kolom remedial, atau mengganti cara hitung bila kolomnya sudah ada
function simpanRemedial(nama, mode) {
  if (!MODE_REMEDIAL[mode]) throw new Error("Pilih cara menghitung nilai akhir.");
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = sheetKomponen_(ss, nama);
  const count = jumlahMahasiswa_(ss);
  if (count <= 0) throw new Error("Data mahasiswa kosong.");
  if (sheet.getLastRow() - 1 < count) {
    throw new Error(`Sheet "${nama}" memiliki baris lebih sedikit dari jumlah mahasiswa (${count}).`);
  }

  const baru = !infoRemedial_(sheet);
  if (baru) {
    const last = sheet.getLastColumn();
    sheet.insertColumnsAfter(last, 2);
    sheet.getRange(1, last + 1, 1, 2).setValues([[JUDUL_REMEDIAL, JUDUL_NILAI_AKHIR]]);
    const judulAsal = sheet.getRange(1, last);
    if (String(judulAsal.getValue()).trim() === JUDUL_NILAI) judulAsal.setValue(JUDUL_NILAI_AWAL);
  }

  rapikanRemedial_(sheet, count, mode);
  ss.setActiveSheet(sheet);
  return { baru, cara: MODE_REMEDIAL[mode] };
}

function hapusRemedial(nama) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = sheetKomponen_(ss, nama);
  const rem = infoRemedial_(sheet);
  if (!rem) throw new Error(`Komponen "${nama}" tidak punya kolom remedial.`);

  sheet.deleteColumns(rem.remCol, 2);
  const judulAsal = sheet.getRange(1, rem.asalCol);
  if (String(judulAsal.getValue()).trim() === JUDUL_NILAI_AWAL) judulAsal.setValue(JUDUL_NILAI);
  posisikanTombol_(sheet);
  return { ok: true };
}

// ===================== Pengumpulan tugas =====================
// Untuk tugas yang hanya dicek terkumpul atau tidak:
// No. | NIM | Nama | Tugas 1..n (kotak centang) | Nilai.
// Nilai = rata-rata tiap tugas, tugas tercentang bernilai "ya" dan yang tidak bernilai "tidak"
// (default 100 dan 0). Kedua angka disimpan sebagai developer metadata sheet (ikut tersalin dan
// tidak hilang saat sheet diganti nama) dan ditulis langsung ke rumus Nilai.

const PENGUMPULAN_KEY = "nilai.pengumpulan";
const PENGUMPULAN_DEFAULT = { ya: 100, tidak: 0 };
const LEBAR_KOLOM_TUGAS = 90;

// Tombol gambar di samping tabel. Gambar diambil dari repositori publik saat dipasang,
// lalu tersimpan di spreadsheet; klik tombol memanggil slot menu m<n> di skrip penghubung.
const URL_ASET = "https://raw.githubusercontent.com/rendicahya/nilai-spreadsheet/main/assets/";
const TOMBOL_PENGUMPULAN = [
  { fn: "centangSemua", gambar: "tombol-centang-semua.png", judul: "Centang semua" },
  { fn: "kosongkanCentang", gambar: "tombol-kosongkan-centang.png", judul: "Kosongkan semua centang" },
];
const TOMBOL_LEBAR = 170;
const TOMBOL_TINGGI = 32;

function infoPengumpulan_(sheet) {
  const md = sheet.getDeveloperMetadata().find(m => m.getKey() === PENGUMPULAN_KEY);
  if (!md) return null;
  let nilai = PENGUMPULAN_DEFAULT;
  try {
    const v = JSON.parse(md.getValue());
    if (typeof v.ya === "number" && typeof v.tidak === "number") nilai = { ya: v.ya, tidak: v.tidak };
  } catch (e) {
    // metadata rusak: pakai nilai default
  }
  const nilaiCol = Math.max(KOLOM_SUB_PERTAMA, kolomNilaiDasar_(sheet));
  const tugasCols = [];
  for (let c = KOLOM_SUB_PERTAMA; c < nilaiCol; c++) tugasCols.push(c);
  return { ya: nilai.ya, tidak: nilai.tidak, nilaiCol, tugasCols };
}

function setNilaiPengumpulan_(sheet, nilai) {
  sheet.getDeveloperMetadata()
    .filter(m => m.getKey() === PENGUMPULAN_KEY)
    .forEach(m => m.remove());
  sheet.addDeveloperMetadata(PENGUMPULAN_KEY, JSON.stringify({ ya: nilai.ya, tidak: nilai.tidak }));
}

function rumusPengumpulan_(row, nilaiCol, ya, tidak) {
  const rg = `${columnToLetter(KOLOM_SUB_PERTAMA)}${row}:${columnToLetter(nilaiCol - 1)}${row}`;
  // Tanpa pemisah argumen sama sekali, supaya aman di lokal mana pun (koma atau titik koma).
  // TRUE*1 = 1, FALSE/kosong*1 = 0.
  return `=${tidak}+(${ya}-${tidak})*SUMPRODUCT(${rg}*1)/COLUMNS(${rg})`;
}

// "5" berarti 5 tugas bernomor lanjutan (Tugas <mulai>..), selain itu daftar nama dipisah koma
function parseNamaTugas_(teks, mulai) {
  const s = String(teks || "").trim();
  if (/^\d+$/.test(s)) {
    const n = Number(s);
    if (n < 1 || n > MAKS_SUB) return null;
    return Array.from({ length: n }, (_, i) => `Tugas ${mulai + i}`);
  }
  return parseNamaSub_(s);
}

// Memasang ulang rumus Nilai, format, dan border. Kotak centang hanya dipasang di sel baru
// (baris mulai dariBaris dan kolom mulai dariKolom), karena insertCheckboxes menghapus centang.
// Kotak centang baru langsung tercentang (default: dikumpulkan).
function rapikanSheetPengumpulan_(sheet, count, dariBaris, dariKolom) {
  const p = infoPengumpulan_(sheet);
  const jumlahTugas = p.tugasCols.length;

  formatHeader(sheet.getRange(1, 1, 1, p.nilaiCol));

  if (jumlahTugas > 0 && dariBaris <= count + 1) {
    sheet.getRange(dariBaris, KOLOM_SUB_PERTAMA, count + 2 - dariBaris, jumlahTugas).insertCheckboxes().check();
  }
  if (dariKolom && dariKolom < p.nilaiCol) {
    sheet.getRange(2, dariKolom, count, p.nilaiCol - dariKolom).insertCheckboxes().check();
  }
  if (jumlahTugas > 0) {
    sheet.getRange(2, KOLOM_SUB_PERTAMA, count, jumlahTugas).setHorizontalAlignment("center");
  }

  const nilai = sheet.getRange(2, p.nilaiCol, count, 1);
  nilai
    .setDataValidation(null)
    .setFormulas(lokal_(Array.from({ length: count }, (_, i) => [rumusPengumpulan_(i + 2, p.nilaiCol, p.ya, p.tidak)])))
    .setFontWeight("normal");
  applyDynamicNumberFormat(nilai);

  sheet.setConditionalFormatRules([]);
  applyColorScale(sheet, nilai);

  applyTableBorder(sheet, 1, 1, count + 1, p.nilaiCol);
  p.tugasCols.forEach(c => sheet.setColumnWidth(c, LEBAR_KOLOM_TUGAS));
  sheet.setColumnWidth(p.nilaiCol, CONFIG.COLUMN_WIDTHS.SCORE);

  if (infoRemedial_(sheet)) rapikanRemedial_(sheet, count);
  posisikanTombol_(sheet);
}

function tombolPengumpulan_(sheet) {
  const skrip = TOMBOL_PENGUMPULAN.map(t => menuFn_(t.fn));
  return sheet.getImages().filter(img => {
    try {
      return skrip.includes(img.getScript());
    } catch (e) {
      return false;
    }
  });
}

function pasangTombolPengumpulan_(sheet) {
  tombolPengumpulan_(sheet).forEach(img => img.remove());
  const col = sheet.getLastColumn() + 2;
  TOMBOL_PENGUMPULAN.forEach((t, i) => {
    try {
      sheet.insertImage(URL_ASET + t.gambar, col, 1, 0, 6 + i * (TOMBOL_TINGGI + 8))
        .setWidth(TOMBOL_LEBAR)
        .setHeight(TOMBOL_TINGGI)
        .setAltTextTitle(t.judul)
        .assignScript(menuFn_(t.fn));
    } catch (e) {
      // Tanpa tombol pun fitur tetap bisa dipakai lewat menu
      console.warn(`Tombol "${t.judul}" gagal dipasang: ${e}`);
    }
  });
}

// Menggeser tombol ke samping kanan tabel setelah jumlah kolom berubah
function posisikanTombol_(sheet) {
  const col = sheet.getLastColumn() + 2;
  tombolPengumpulan_(sheet).forEach(img => img.setAnchorCell(sheet.getRange(1, col)));
}

function cekNamaSheetKomponen_(ss, nama) {
  if (!nama) return "Nama sheet tidak boleh kosong.";
  if (nama.length > 100) return "Nama sheet terlalu panjang.";
  if (CONFIG.EXCLUDED_SHEETS.includes(nama)) return `Nama sheet "${nama}" dicadangkan untuk sistem dan tidak boleh dipakai.`;
  if (nama.endsWith(CONFIG.KEY_SUFFIX) || nama.endsWith(CONFIG.ANSWER_SUFFIX)) {
    return `Nama sheet tidak boleh diakhiri "${CONFIG.KEY_SUFFIX}" atau "${CONFIG.ANSWER_SUFFIX}".`;
  }
  return null;
}

function buatSheetPengumpulan() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const count = jumlahMahasiswa_(ss);

  if (!ss.getSheetByName(CONFIG.MAHASISWA_SHEET)) {
    ui.alert(`Sheet "${CONFIG.MAHASISWA_SHEET}" tidak ditemukan. Buat daftar mahasiswa terlebih dahulu.`);
    return;
  }
  if (count <= 0) {
    ui.alert("Data mahasiswa kosong.");
    return;
  }

  const tpl = HtmlService.createTemplateFromFile("DialogPengumpulan");
  tpl.ya = PENGUMPULAN_DEFAULT.ya;
  tpl.tidak = PENGUMPULAN_DEFAULT.tidak;
  ui.showModalDialog(tpl.evaluate().setWidth(420).setHeight(330), "Buat Sheet Komponen Tugas");
}

// Dipanggil dari DialogPengumpulan. Bila sheet sudah ada dan timpa belum true, minta konfirmasi.
function buatPengumpulanDariDialog(namaSheet, teksTugas, timpa) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const count = jumlahMahasiswa_(ss);
  namaSheet = String(namaSheet || "").trim();
  let err = cekNamaSheetKomponen_(ss, namaSheet);
  if (err) return { ok: false, pesan: err };
  const tugas = parseNamaTugas_(String(teksTugas || ""), 1);
  err = tugas ? cekNamaSub_(tugas, []) : `Jumlah tugas harus 1–${MAKS_SUB}.`;
  if (err) return { ok: false, pesan: err };
  if (ss.getSheetByName(namaSheet) && !timpa) return { ok: false, konfirmasi: true };

  const sheet = recreateSheet(ss, namaSheet);
  const header = ["No.", "NIM", "Nama", ...tugas, JUDUL_NILAI];
  sheet.getRange(1, 1, 1, header.length).setValues([header]);
  sheet.getRange(2, 1, count, 3).setFormulas(lokal_(getMahasiswaFormulas(count)));
  setNilaiPengumpulan_(sheet, PENGUMPULAN_DEFAULT);

  setColumnWidths(sheet, [CONFIG.COLUMN_WIDTHS.NO, CONFIG.COLUMN_WIDTHS.NIM, CONFIG.COLUMN_WIDTHS.NAMA]);
  sheet.setFrozenRows(1);
  rapikanSheetPengumpulan_(sheet, count, 2);
  pasangTombolPengumpulan_(sheet);
  removeDefaultSheet1(ss);
  return { ok: true };
}

// Sheet aktif bila itu sheet pengumpulan; selain itu tampilkan petunjuk dan kembalikan null
function sheetPengumpulanAktif_(ui, ss, judul) {
  const sheet = ss.getActiveSheet();
  if (getExamSheets(ss).some(e => e.sheetName === sheet.getName()) && infoPengumpulan_(sheet)) return sheet;
  ui.alert(
    judul,
    "Buka dulu sheet pengumpulan tugas (dibuat lewat Komponen tugas → Buat sheet), "
      + "lalu jalankan menu ini lagi.",
    ui.ButtonSet.OK
  );
  return null;
}

function tambahTugasPengumpulan() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = sheetPengumpulanAktif_(ui, ss, "Tambah Tugas");
  if (!sheet) return;

  const count = jumlahMahasiswa_(ss);
  if (sheet.getLastRow() - 1 < count) {
    ui.alert(`Sheet "${sheet.getName()}" memiliki baris lebih sedikit dari jumlah mahasiswa (${count}).`);
    return;
  }

  const p = infoPengumpulan_(sheet);
  const sudahAda = p.tugasCols.length
    ? sheet.getRange(1, KOLOM_SUB_PERTAMA, 1, p.tugasCols.length).getValues()[0].map(String)
    : [];
  const r = ui.prompt(
    `Tambah Tugas: ${sheet.getName()}`,
    (sudahAda.length ? `Tugas saat ini: ${sudahAda.join(", ")}\n\n` : "")
      + `Jumlah tugas baru (contoh: 2, menjadi Tugas ${sudahAda.length + 1} dan Tugas ${sudahAda.length + 2}), `
      + "atau nama tugas dipisah koma.",
    ui.ButtonSet.OK_CANCEL
  );
  if (r.getSelectedButton() !== ui.Button.OK) return;

  const tugas = parseNamaTugas_(r.getResponseText(), sudahAda.length + 1);
  const err = tugas ? cekNamaSub_(tugas, sudahAda) : `Jumlah tugas harus 1–${MAKS_SUB}.`;
  if (err) {
    ui.alert(err);
    return;
  }

  sheet.insertColumnsBefore(p.nilaiCol, tugas.length);
  sheet.getRange(1, p.nilaiCol, 1, tugas.length).setValues([tugas]);
  rapikanSheetPengumpulan_(sheet, count, count + 2, p.nilaiCol);
}

function centangSemua() {
  aturCentang_(true);
}

function kosongkanCentang() {
  aturCentang_(false);
}

// Mencentang/mengosongkan kolom tugas yang selnya sedang dipilih, untuk semua mahasiswa.
// Bila tidak ada sel kolom tugas yang dipilih, tawarkan untuk semua tugas.
function aturCentang_(centang) {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const judul = centang ? "Centang Semua" : "Kosongkan Semua Centang";
  const sheet = sheetPengumpulanAktif_(ui, ss, judul);
  if (!sheet) return;

  const p = infoPengumpulan_(sheet);
  const count = jumlahMahasiswa_(ss);
  if (!p.tugasCols.length || count <= 0) return;

  const dipilih = new Set();
  const pilihan = sheet.getActiveRangeList();
  if (pilihan) {
    pilihan.getRanges().forEach(rg => {
      for (let c = rg.getColumn(); c <= rg.getLastColumn(); c++) {
        if (p.tugasCols.includes(c)) dipilih.add(c);
      }
    });
  }

  let kolom = [...dipilih].sort((a, b) => a - b);
  if (!kolom.length) {
    const jawab = ui.alert(
      judul,
      `${centang ? "Centang" : "Kosongkan centang"} SEMUA tugas (${p.tugasCols.length} kolom) untuk semua mahasiswa?\n\n`
        + "Untuk satu tugas saja, klik dulu salah satu sel di kolom tugas itu, lalu jalankan lagi.",
      ui.ButtonSet.YES_NO
    );
    if (jawab !== ui.Button.YES) return;
    kolom = p.tugasCols;
  }

  kolom.forEach(c => {
    const rg = sheet.getRange(2, c, count, 1);
    if (centang) rg.check();
    else rg.uncheck();
  });

  const header = sheet.getRange(1, 1, 1, p.nilaiCol).getValues()[0];
  ss.toast(
    `${kolom.map(c => header[c - 1]).join(", ")}: ${centang ? "semua mahasiswa dicentang" : "semua centang dikosongkan"}.`,
    judul
  );
}

function aturNilaiPengumpulan() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const judul = "Nilai Pengumpulan Tugas";
  const daftar = sheetsPengumpulan_(ss);
  if (!daftar.length) {
    ui.alert(judul, "Belum ada sheet tugas. Buat dulu lewat Komponen tugas → Buat sheet.", ui.ButtonSet.OK);
    return;
  }

  // Bisa dijalankan dari sheet mana pun; sheet tugas yang sedang dibuka menjadi pilihan awal
  const aktif = ss.getActiveSheet().getName();
  const tpl = HtmlService.createTemplateFromFile("DialogNilaiPengumpulan");
  tpl.data = {
    sheets: daftar.map(s => {
      const p = infoPengumpulan_(s);
      return { nama: s.getName(), ya: p.ya, tidak: p.tidak };
    }),
    awal: daftar.some(s => s.getName() === aktif) ? aktif : daftar[0].getName(),
  };
  ui.showModalDialog(tpl.evaluate().setWidth(380).setHeight(daftar.length > 1 ? 320 : 260), judul);
}

function sheetsPengumpulan_(ss) {
  return getExamSheets(ss)
    .map(e => ss.getSheetByName(e.sheetName))
    .filter(s => s && infoPengumpulan_(s));
}

// Dipanggil dari DialogNilaiPengumpulan. semua = terapkan ke semua sheet tugas.
function simpanNilaiPengumpulan(namaSheet, teksYa, teksTidak, semua) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(String(namaSheet || ""));
  if (!semua && (!sheet || !infoPengumpulan_(sheet))) return { ok: false, pesan: `Sheet "${namaSheet}" tidak ditemukan.` };
  const baca = s => {
    const n = parseNilai(String(s ?? "").trim());
    return n !== null && n >= 0 && n <= 100 ? n : null;
  };
  const ya = baca(teksYa);
  const tidak = baca(teksTidak);
  if (ya === null || tidak === null) return { ok: false, pesan: "Nilai harus angka antara 0 dan 100." };

  const target = semua ? sheetsPengumpulan_(ss) : [sheet];
  if (!target.length) return { ok: false, pesan: "Tidak ada sheet tugas." };
  const count = jumlahMahasiswa_(ss);
  target.forEach(s => {
    setNilaiPengumpulan_(s, { ya, tidak });
    rapikanSheetPengumpulan_(s, count, count + 2);
  });
  const lingkup = target.length > 1 ? `${target.length} sheet tugas` : `"${target[0].getName()}"`;
  ss.toast(`${lingkup}: dicentang = ${ya}, tidak dicentang = ${tidak}.`, "Nilai Pengumpulan Tugas");
  return { ok: true };
}

// ===================== Keaktifan (nilai tambahan) =====================
// Sheet berisi hitungan keaktifan tiap mahasiswa (1, 2, ...), bukan nilai 0–100:
// No. | NIM | Nama | Keaktifan | Bonus, dengan pengaturan "Poin per keaktifan" di G1:H1.
// Bonus = jumlah keaktifan × poin per keaktifan, lalu ditambahkan langsung ke Nilai Akhir
// di Rekap (tetap dibatasi 0–100). Sheet ini bukan komponen berbobot: dikenali lewat
// metadata, sehingga tidak ikut daftar komponen dan namanya boleh diganti.
const KEAKTIFAN_KEY = "nilai.keaktifan";
const KEAKTIFAN_NAMA = "Keaktifan";
const KEAKTIFAN_POIN_DEFAULT = 1;
const KEAKTIFAN_COL = 4;        // D: jumlah keaktifan
const KEAKTIFAN_BONUS_COL = 5;  // E: bonus
const KEAKTIFAN_POIN_CELL = "H1";
const JUDUL_BONUS_REKAP = "Bonus Keaktifan";

function isKeaktifan_(sheet) {
  return sheet.getDeveloperMetadata().some(m => m.getKey() === KEAKTIFAN_KEY);
}

function sheetKeaktifan_(ss) {
  return ss.getSheets().find(isKeaktifan_) || null;
}

// Rumus tanpa pemisah argumen, aman di lokal mana pun
function rumusBonusKeaktifan_(row) {
  return `=N(${columnToLetter(KEAKTIFAN_COL)}${row})*$H$1`; // $H$1 = KEAKTIFAN_POIN_CELL
}

// Memasang rumus, validasi, format, dan border untuk count mahasiswa.
// Sel keaktifan yang masih kosong mulai baris dariBaris diisi 0.
function rapikanKeaktifan_(sheet, count, dariBaris) {
  sheet.getRange(2, 1, count, 3).setFormulas(lokal_(getMahasiswaFormulas(count)));

  const jumlah = sheet.getRange(2, KEAKTIFAN_COL, count, 1);
  if (dariBaris <= count + 1) {
    const baru = sheet.getRange(dariBaris, KEAKTIFAN_COL, count + 2 - dariBaris, 1);
    baru.setValues(baru.getValues().map(([v]) => [v === "" ? 0 : v]));
  }
  jumlah
    .setDataValidation(SpreadsheetApp.newDataValidation()
      .requireNumberGreaterThanOrEqualTo(0)
      .setAllowInvalid(false)
      .setHelpText("Jumlah keaktifan: angka 0 atau lebih (1, 2, 3, ...)")
      .build())
    .setNumberFormat("0.##")
    .setHorizontalAlignment("center");

  const bonus = sheet.getRange(2, KEAKTIFAN_BONUS_COL, count, 1);
  bonus.setFormulas(lokal_(Array.from({ length: count }, (_, i) => [rumusBonusKeaktifan_(i + 2)])));
  applyDynamicNumberFormat(bonus);

  sheet.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThan(0)
      .setBackground("#D9EAD3")
      .setRanges([jumlah])
      .build(),
  ]);

  formatHeader(sheet.getRange(1, 1, 1, KEAKTIFAN_BONUS_COL));
  applyTableBorder(sheet, 1, 1, count + 1, KEAKTIFAN_BONUS_COL);
}

function bacaPoinKeaktifan_(sheet) {
  const v = sheet.getRange(KEAKTIFAN_POIN_CELL).getValue();
  return typeof v === "number" ? v : KEAKTIFAN_POIN_DEFAULT;
}

function aturKeaktifan() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const judul = "Keaktifan (Nilai Tambahan)";
  const count = jumlahMahasiswa_(ss);

  if (!ss.getSheetByName(CONFIG.MAHASISWA_SHEET)) {
    ui.alert(`Sheet "${CONFIG.MAHASISWA_SHEET}" tidak ditemukan. Buat daftar mahasiswa terlebih dahulu.`);
    return;
  }
  if (count <= 0) {
    ui.alert("Data mahasiswa kosong.");
    return;
  }

  const ada = sheetKeaktifan_(ss);
  const poinLama = ada ? bacaPoinKeaktifan_(ada) : KEAKTIFAN_POIN_DEFAULT;
  tampilkanForm_(judul, {
    intro: (ada
      ? `Sheet "${ada.getName()}" sudah ada. `
      : "Isi jumlah keaktifan tiap mahasiswa (1, 2, 3, ...) di sheet yang akan dibuat. ")
      + "Bonus = jumlah keaktifan × poin per keaktifan, ditambahkan langsung ke Nilai Akhir di Rekap (maks. 100).",
    tombol: ada ? "Simpan" : "Buat",
    aksi: "simpanKeaktifanDariDialog",
    fields: [{ id: "poin", label: "Poin per keaktifan:", type: "number", min: 0, max: 100, step: "any", value: poinLama }],
  }, 250);
}

function simpanKeaktifanDariDialog(nilai, timpa) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const judul = "Keaktifan (Nilai Tambahan)";
  const count = jumlahMahasiswa_(ss);
  if (count <= 0) return { ok: false, pesan: "Data mahasiswa kosong." };
  const poin = parseNilai(nilai.poin);
  if (poin === null || poin < 0 || poin > 100) return { ok: false, pesan: "Poin per keaktifan harus angka antara 0 dan 100." };

  let sheet = sheetKeaktifan_(ss);
  if (!sheet) {
    if (!timpa) {
      const k = konfirmasiTimpa_(ss, [KEAKTIFAN_NAMA]);
      if (k) return { ok: false, konfirmasi: k };
    }
    sheet = recreateSheet(ss, KEAKTIFAN_NAMA);
    sheet.addDeveloperMetadata(KEAKTIFAN_KEY, "1");
    sheet.getRange(1, 1, 1, KEAKTIFAN_BONUS_COL).setValues([["No.", "NIM", "Nama", "Keaktifan", "Bonus"]]);
    sheet.getRange("G1").setValue("Poin per keaktifan").setFontWeight("bold");
    rapikanKeaktifan_(sheet, count, 2);
    setColumnWidths(sheet, [
      CONFIG.COLUMN_WIDTHS.NO,
      CONFIG.COLUMN_WIDTHS.NIM,
      CONFIG.COLUMN_WIDTHS.NAMA,
      CONFIG.COLUMN_WIDTHS.SCORE,
      CONFIG.COLUMN_WIDTHS.SCORE,
    ]);
    sesuaikanLebarKolom_(sheet, 7, 120);
    sheet.setFrozenRows(1);
    removeDefaultSheet1(ss);
  }

  sheet.getRange(KEAKTIFAN_POIN_CELL)
    .setValue(poin)
    .setBackground("#FEF9E7")
    .setHorizontalAlignment("center")
    .setBorder(true, true, true, true, false, false)
    .setNote("Bisa diubah langsung: poin bonus untuk setiap 1 keaktifan.");
  sheet.activate();

  ss.toast(
    `Bonus = keaktifan × ${poin}. Jalankan "Perbarui rekap" agar bonus masuk ke Nilai Akhir.`,
    judul, 8
  );
  return { ok: true };
}

function buatTestSheet() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mahasiswaSheet = ss.getSheetByName(CONFIG.MAHASISWA_SHEET);

  if (!mahasiswaSheet) {
    ui.alert(`Sheet "${CONFIG.MAHASISWA_SHEET}" tidak ditemukan. Buat daftar mahasiswa terlebih dahulu.`);
    return;
  }

  const mahasiswaCount = mahasiswaSheet.getLastRow() - 1;

  if (mahasiswaCount <= 0) {
    ui.alert("Data mahasiswa kosong.");
    return;
  }

  tampilkanForm_("Buat Ujian Pilihan Ganda", {
    tombol: "Buat",
    aksi: "buatUjianPGDariDialog",
    fields: [
      { id: "nama", label: "Nama ujian:", type: "text", placeholder: "UTS" },
      { id: "soal", label: "Jumlah soal:", type: "number", min: 1, max: 200, step: 1 },
      { id: "kode", label: "Kode soal:", type: "text", value: "A", hint: "Dipisah koma, contoh: A, B, C" },
    ],
  }, 330);
}

function buatUjianPGDariDialog(nilai, timpa) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mahasiswaCount = jumlahMahasiswa_(ss);
  if (mahasiswaCount <= 0) return { ok: false, pesan: "Data mahasiswa kosong." };

  const namaUjian = String(nilai.nama || "").trim();
  if (!namaUjian) return { ok: false, pesan: "Nama ujian tidak boleh kosong." };
  if (CONFIG.EXCLUDED_SHEETS.includes(namaUjian)) {
    return { ok: false, pesan: `Nama ujian "${namaUjian}" dicadangkan untuk sistem dan tidak boleh dipakai.` };
  }
  if (namaUjian.length > 80) return { ok: false, pesan: "Nama ujian terlalu panjang." };

  const b = bacaBulat_(nilai.soal, 1, 200, "Jumlah soal");
  if (b.pesan) return { ok: false, pesan: b.pesan };
  const jumlahSoal = b.n;

  const kodeSoalList = String(nilai.kode || "")
    .split(",")
    .map(k => k.trim())
    .filter(k => k !== "");
  if (kodeSoalList.length === 0) return { ok: false, pesan: "Kode soal tidak boleh kosong." };
  if (new Set(kodeSoalList).size !== kodeSoalList.length) {
    return { ok: false, pesan: "Terdapat kode soal yang sama. Setiap kode soal harus unik." };
  }

  const kunciSheetName = namaUjian + CONFIG.KEY_SUFFIX;
  const jawabanSheetName = namaUjian + CONFIG.ANSWER_SUFFIX;
  if (!timpa) {
    const k = konfirmasiTimpa_(ss, [kunciSheetName, jawabanSheetName]);
    if (k) return { ok: false, konfirmasi: k };
  }

  const kunciSheet = recreateSheet(ss, kunciSheetName);
  const jawabanSheet = recreateSheet(ss, jawabanSheetName);

  buatKunciSheet(kunciSheet, jumlahSoal, kodeSoalList);
  buatJawabanSheet(jawabanSheet, kunciSheetName, mahasiswaCount, jumlahSoal, kodeSoalList);

  removeDefaultSheet1(ss);
  kunciSheet.activate();
  return { ok: true };
}

function buatKunciSheet(sheet, jumlahSoal, kodeSoalList) {
  const headers = ["Kode Soal", ...Array.from({ length: jumlahSoal }, (_, i) => String(i + 1))];
  const rows = kodeSoalList.map(kode => [kode, ...Array(jumlahSoal).fill("")]);

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  formatHeader(sheet.getRange(1, 1, 1, headers.length));
  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);

  const kodeValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(kodeSoalList, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, 1, rows.length, 1).setDataValidation(kodeValidation);

  applyTableBorder(sheet, 1, 1, rows.length + 1, headers.length);
  setColumnWidths(sheet, [
    CONFIG.COLUMN_WIDTHS.CODE,
    ...Array(jumlahSoal).fill(CONFIG.COLUMN_WIDTHS.QUESTION)
  ]);
  sheet.setFrozenRows(1);
}

function buatJawabanSheet(sheet, kunciSheetName, mahasiswaCount, jumlahSoal, kodeSoalList) {
  const codeCol = 4;
  const firstQuestionCol = 5;
  const lastQuestionCol = firstQuestionCol + jumlahSoal - 1;
  const scoreCol = lastQuestionCol + 1;

  const headers = [
    "No.",
    "NIM",
    "Nama",
    "Kode Soal",
    ...Array.from({ length: jumlahSoal }, (_, i) => String(i + 1)),
    "Nilai"
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  formatHeader(sheet.getRange(1, 1, 1, headers.length));

  sheet
    .getRange(2, 1, mahasiswaCount, 3)
    .setFormulas(lokal_(getMahasiswaFormulas(mahasiswaCount)));

  const codeValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(kodeSoalList, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, codeCol, mahasiswaCount, 1).setDataValidation(codeValidation);

  const codeLetter = columnToLetter(codeCol);
  const firstLetter = columnToLetter(firstQuestionCol);
  const lastLetter = columnToLetter(lastQuestionCol);
  const keyFirstLetter = columnToLetter(2);
  const keyLastLetter = columnToLetter(jumlahSoal + 1);

  const scoreFormulas = Array.from({ length: mahasiswaCount }, (_, i) => {
    const row = i + 2;
    const answerRange = `${firstLetter}${row}:${lastLetter}${row}`;
    const codeCell = `${codeLetter}${row}`;
    const keyTable = `${refSheet_(kunciSheetName)}!${keyFirstLetter}2:${keyLastLetter}1000`;
    const keyCodeColumn = `${refSheet_(kunciSheetName)}!A2:A1000`;
    const keyRow = `INDEX(${keyTable},MATCH(${codeCell},${keyCodeColumn},0),0)`;
    return [
      `=IF(${codeCell}="","",SUMPRODUCT(--(${answerRange}=${keyRow}))*(100/${jumlahSoal}))`
    ];
  });

  sheet
    .getRange(2, scoreCol, mahasiswaCount, 1)
    .setFormulas(lokal_(scoreFormulas));

  const pgScoreRange = sheet.getRange(2, scoreCol, mahasiswaCount, 1);
  pgScoreRange.setFontWeight("bold");
  applyDynamicNumberFormat(pgScoreRange);
  applyColorScale(sheet, pgScoreRange);

  applyTableBorder(sheet, 1, 1, mahasiswaCount + 1, headers.length);

  setColumnWidths(sheet, [
    CONFIG.COLUMN_WIDTHS.NO,
    CONFIG.COLUMN_WIDTHS.NIM,
    CONFIG.COLUMN_WIDTHS.NAMA,
    CONFIG.COLUMN_WIDTHS.CODE,
    ...Array(jumlahSoal).fill(CONFIG.COLUMN_WIDTHS.QUESTION),
    CONFIG.COLUMN_WIDTHS.SCORE
  ]);

  sheet.setFrozenRows(1);
}

function buatSummary() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mahasiswaSheet = ss.getSheetByName(CONFIG.MAHASISWA_SHEET);

  if (!mahasiswaSheet) {
    ui.alert(`Sheet "${CONFIG.MAHASISWA_SHEET}" tidak ditemukan.`);
    return;
  }

  const mahasiswaCount = mahasiswaSheet.getLastRow() - 1;

  if (mahasiswaCount <= 0) {
    ui.alert("Data mahasiswa kosong.");
    return;
  }

  if (getExamSheets(ss).length === 0) {
    ui.alert("Tidak ada sheet ujian. Tambahkan sheet nilai terlebih dahulu.");
    return;
  }

  const html = HtmlService.createHtmlOutputFromFile("DialogRekap")
    .setWidth(360)
    .setHeight(400);
  ui.showModalDialog(html, "Pilih Komponen Nilai untuk Rekap");
}

// Pilihan rekap (urutan komponen dan sheet yang tidak dicentang) disimpan sebagai
// developer metadata di spreadsheet, supaya "Perbarui rekap" memakai pilihan yang sama
// dan pilihan ikut terbawa saat spreadsheet disalin ke kelas baru.
const REKAP_CONFIG_KEY = "nilai.rekapConfig";

function getRekapConfig(ss) {
  const md = ss.getDeveloperMetadata().find(m => m.getKey() === REKAP_CONFIG_KEY);
  if (md) {
    try {
      const c = JSON.parse(md.getValue());
      return { order: c.order || [], excluded: c.excluded || [] };
    } catch (e) {
      // metadata rusak: anggap belum ada
    }
  }
  return { order: [], excluded: [] };
}

function setRekapConfig(ss, config) {
  ss.getDeveloperMetadata()
    .filter(m => m.getKey() === REKAP_CONFIG_KEY)
    .forEach(m => m.remove());
  ss.addDeveloperMetadata(REKAP_CONFIG_KEY, JSON.stringify(config));
}

// Urutkan sesuai daftar nama; yang tidak ada di daftar ditaruh di akhir, urutan tab dipertahankan
function urutkanSesuai(exams, order) {
  const pos = name => {
    const i = order.indexOf(name);
    return i === -1 ? Number.MAX_SAFE_INTEGER : i;
  };
  return exams
    .map((exam, i) => ({ exam, i }))
    .sort((a, b) => (pos(a.exam.sheetName) - pos(b.exam.sheetName)) || (a.i - b.i))
    .map(x => x.exam);
}

// Sheet berawalan "#" tidak ikut rekap kecuali user sendiri mencentangnya
function diabaikanDefault(name) {
  return name.startsWith("#");
}

// Sheet yang pernah tampil di dialog rekap ada di config.order: ikuti pilihan user.
// Sheet yang belum pernah tampil: ikut, kecuali namanya berawalan "#".
function ikutRekap(name, config) {
  if (config.order.includes(name)) return !config.excluded.includes(name);
  return !diabaikanDefault(name);
}

function getExamSheetsUntukRekap(ss) {
  const config = getRekapConfig(ss);
  return urutkanSesuai(
    getExamSheets(ss).filter(exam => ikutRekap(exam.sheetName, config)),
    config.order
  );
}

// Dipanggil dari DialogRekap. Urutan dan centang mengikuti rekap terakhir;
// sheet yang belum pernah direkap ditaruh di akhir dan tercentang, kecuali berawalan "#".
function getRekapCandidates() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const config = getRekapConfig(ss);
  return urutkanSesuai(getExamSheets(ss), config.order).map(exam => ({
    name: exam.sheetName,
    checked: ikutRekap(exam.sheetName, config)
  }));
}

// pilihan: { urutan: [semua nama sheet sesuai urutan di dialog], terpilih: [nama yang dicentang] }
function buatSummaryDariPilihan(pilihan) {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mahasiswaCount = ss.getSheetByName(CONFIG.MAHASISWA_SHEET).getLastRow() - 1;

  const semua = getExamSheets(ss);
  const examSheets = pilihan.urutan
    .filter(name => pilihan.terpilih.includes(name))
    .map(name => semua.find(exam => exam.sheetName === name))
    .filter(Boolean);

  if (examSheets.length === 0) {
    throw new Error("Pilih minimal satu sheet.");
  }

  if (!validasiSebelumRekap(ss, ui, examSheets, mahasiswaCount)) return;

  setRekapConfig(ss, {
    order: pilihan.urutan,
    excluded: semua
      .map(exam => exam.sheetName)
      .filter(name => !pilihan.terpilih.includes(name))
  });

  const kosong = cekNilaiKosong(ss, examSheets, mahasiswaCount);
  if (kosong.length > 0) {
    ui.alert(
      "Peringatan: Nilai Kosong",
      `Terdapat nilai yang belum diisi:\n\n${kosong.map(k => `• ${k.sheet}: baris ${k.rows.join(", ")}`).join("\n")}\n\nRekap tetap akan dibuat, nilai kosong dihitung sebagai 0.`,
      ui.ButtonSet.OK
    );
  }

  const batasLulus = bacaBatasLulus_(ss);
  const adjustLama = bacaAdjustRekap_(ss); const colorScaleLama = bacaColorScaleRekap_(ss);
  const bobotLama = bacaBobotLama_(ss);
  const weightsSheet = recreateSheet(ss, CONFIG.WEIGHTS_SHEET);
  const gradeSheet = recreateSheet(ss, CONFIG.GRADE_SHEET);
  const summarySheet = recreateSheet(ss, CONFIG.SUMMARY_SHEET);
  const distributionSheet = recreateSheet(ss, CONFIG.DISTRIBUTION_SHEET);

  buatWeightsSheet(weightsSheet, examSheets);
  kembalikanBobot_(weightsSheet, examSheets, bobotLama);
  buatGradeSheet(gradeSheet);
  buatSummarySheet(summarySheet, examSheets, mahasiswaCount);
  kembalikanAdjustRekap_(summarySheet, adjustLama); kembalikanColorScaleRekap_(summarySheet, colorScaleLama);
  buatDistributionSheet(distributionSheet, examSheets, mahasiswaCount, batasLulus);

  proteksiSheetSistem(ss);
  removeDefaultSheet1(ss);

  ui.alert(Object.keys(bobotLama).length
    ? `Bobot yang sudah diisi sebelumnya dipertahankan. Periksa sheet "${CONFIG.WEIGHTS_SHEET}" (total harus 100%), lalu jalankan "Perbarui rekap".`
    : `Sheet "${CONFIG.WEIGHTS_SHEET}" telah dibuat. Isi bobot hingga totalnya 100%, lalu jalankan "Perbarui rekap".`);
}

function perbaruiRekap() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mahasiswaSheet = ss.getSheetByName(CONFIG.MAHASISWA_SHEET);

  if (!mahasiswaSheet) {
    ui.alert(`Sheet "${CONFIG.MAHASISWA_SHEET}" tidak ditemukan.`);
    return;
  }

  const mahasiswaCount = mahasiswaSheet.getLastRow() - 1;

  if (mahasiswaCount <= 0) {
    ui.alert("Data mahasiswa kosong.");
    return;
  }

  const weightsSheet = ss.getSheetByName(CONFIG.WEIGHTS_SHEET);
  if (!weightsSheet) {
    ui.alert(`Sheet "${CONFIG.WEIGHTS_SHEET}" tidak ditemukan. Jalankan Rekap terlebih dahulu.`);
    return;
  }

  const examSheets = getExamSheetsUntukRekap(ss);

  if (!validasiSebelumRekap(ss, ui, examSheets, mahasiswaCount)) return;

  const bobotLama = bacaBobotLama_(ss);
  const weightsSheetBaru = recreateSheet(ss, CONFIG.WEIGHTS_SHEET);
  buatWeightsSheet(weightsSheetBaru, examSheets);
  kembalikanBobot_(weightsSheetBaru, examSheets, bobotLama);

  SpreadsheetApp.flush();

  const totalBobot = weightsSheetBaru.getRange(examSheets.length + 2, 3).getValue();
  if (Math.round(totalBobot * 100) / 100 !== 100) {
    ui.alert(
      "Total Bobot Belum 100%",
      `Total bobot saat ini ${totalBobot}%. Perbaiki bobot di sheet "${CONFIG.WEIGHTS_SHEET}" hingga totalnya 100%, lalu jalankan "Perbarui rekap" kembali.`,
      ui.ButtonSet.OK
    );
    return;
  }

  const batasLulus = bacaBatasLulus_(ss);
  const adjustLama = bacaAdjustRekap_(ss); const colorScaleLama = bacaColorScaleRekap_(ss);
  const summarySheet = recreateSheet(ss, CONFIG.SUMMARY_SHEET);
  const distributionSheet = recreateSheet(ss, CONFIG.DISTRIBUTION_SHEET);

  buatSummarySheet(summarySheet, examSheets, mahasiswaCount);
  kembalikanAdjustRekap_(summarySheet, adjustLama); kembalikanColorScaleRekap_(summarySheet, colorScaleLama);
  buatDistributionSheet(distributionSheet, examSheets, mahasiswaCount, batasLulus);

  proteksiSheetSistem(ss);
  removeDefaultSheet1(ss);
}

function cekNilaiKosong(ss, examSheets, mahasiswaCount) {
  const hasil = [];

  examSheets.forEach(exam => {
    if (exam.sheetName.endsWith(CONFIG.ANSWER_SUFFIX)) return;

    const sh = ss.getSheetByName(exam.sheetName);
    if (infoPengumpulan_(sh)) return; // kotak centang tidak pernah kosong
    const struktur = strukturSheetNilai_(sh);
    const kolom = struktur.sub.length
      ? struktur.sub.map(s => ({ col: s.col, label: exam.label + PEMISAH_SUB + s.nama }))
      : [{ col: 4, label: exam.label }];

    kolom.forEach(k => {
      const rowsKosong = sh.getRange(2, k.col, mahasiswaCount, 1).getValues()
        .map((row, i) => row[0] === "" || row[0] === null ? i + 2 : null)
        .filter(r => r !== null);

      if (rowsKosong.length > 0) {
        hasil.push({ sheet: k.label, rows: rowsKosong });
      }
    });
  });

  return hasil;
}

function proteksiSheetSistem(ss) {
  const sheetsToProtect = [
    CONFIG.GRADE_SHEET,
    CONFIG.DISTRIBUTION_SHEET
  ];

  sheetsToProtect.forEach(name => {
    const sheet = ss.getSheetByName(name);
    if (!sheet) return;

    sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET)
      .forEach(p => p.remove());

    const protection = sheet.protect();
    protection.setWarningOnly(true);
    protection.setDescription(`Sheet sistem — edit dengan hati-hati`);
  });
}

// Bobot yang sudah diisi di sheet Bobot, dipetakan per label komponen.
function bacaBobotLama_(ss) {
  const sheet = ss.getSheetByName(CONFIG.WEIGHTS_SHEET);
  const peta = {};
  if (!sheet || sheet.getLastRow() < 3) return peta;
  sheet.getRange(2, 2, sheet.getLastRow() - 2, 2).getValues()
    .forEach(([label, bobot]) => {
      label = String(label).trim();
      if (label && label !== "Total" && bobot !== "" && bobot !== null) peta[label] = bobot;
    });
  return peta;
}

function kembalikanBobot_(sheet, examSheets, bobotLama) {
  const nilai = examSheets.map(exam =>
    [bobotLama[exam.label] !== undefined ? bobotLama[exam.label] : ""]);
  if (nilai.some(([v]) => v !== "")) {
    sheet.getRange(2, 3, nilai.length, 1).setValues(nilai);
  }
}

function buatWeightsSheet(sheet, examSheets) {
  const data = [
    ["No.", "Nilai", "Bobot"],
    ...examSheets.map((exam, i) => [i + 1, exam.label, ""]),
    ["", "Total", lokal_(`=SUM(C2:C${examSheets.length + 1})`)]
  ];

  sheet.getRange(1, 1, data.length, 3).setValues(data);

  formatHeader(sheet.getRange("A1:C1"));

  const validation = SpreadsheetApp.newDataValidation()
    .requireNumberBetween(0, 100)
    .setAllowInvalid(false)
    .setHelpText("Bobot harus antara 0 dan 100")
    .build();

  sheet
    .getRange(2, 3, examSheets.length, 1)
    .setDataValidation(validation);

  const totalRow = examSheets.length + 2;
  sheet.getRange(2, 3, examSheets.length + 1, 1).setNumberFormat('0.##"%"');
  sheet.getRange(totalRow, 1, 1, 3).setFontWeight("bold");

  const totalCell = sheet.getRange(totalRow, 3);
  const cfRules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberEqualTo(100)
      .setBackground("#1E8C45")
      .setFontColor("#FFFFFF")
      .setRanges([totalCell])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberNotEqualTo(100)
      .setBackground("#CC0000")
      .setFontColor("#FFFFFF")
      .setRanges([totalCell])
      .build()
  ];
  sheet.setConditionalFormatRules(cfRules);

  applyTableBorder(sheet, 1, 1, data.length, 3);
  setColumnWidths(sheet, [60, 250, 120]);
  sheet.setFrozenRows(1);
}

function buatGradeSheet(sheet) {
  const data = [
    ["Min", "Max", "Nilai"],
    ...CONFIG.GRADE_DATA
  ];

  sheet.getRange(1, 1, data.length, 3).setValues(data);
  formatHeader(sheet.getRange("A1:C1"));
  applyTableBorder(sheet, 1, 1, data.length, 3);
  setColumnWidths(sheet, [100, 100, 100]);
  sheet.setFrozenRows(1);
}

// Tata letak sheet Distribusi (baris), dihitung dari jumlah nilai huruf
function tataDistribusi_() {
  const g = CONFIG.GRADE_DATA.length;
  const ringkasan = g + 4;
  return {
    ringkasan,
    batas: ringkasan + 7,
    sebaran: ringkasan + 12,
    komponen: ringkasan + 12 + 12,
  };
}

// Batas lulus yang pernah diubah di sheet Distribusi dipertahankan saat rekap dibuat ulang
function bacaBatasLulus_(ss) {
  const sheet = ss.getSheetByName(CONFIG.DISTRIBUTION_SHEET);
  const grades = CONFIG.GRADE_DATA.map(row => row[2]);
  if (sheet) {
    const v = String(sheet.getRange(tataDistribusi_().batas, 2).getValue()).trim();
    if (grades.includes(v)) return v;
  }
  return CONFIG.BATAS_LULUS_DEFAULT;
}

function buatDistributionSheet(sheet, examSheets, mahasiswaCount, batasLulus) {
  const grades = CONFIG.GRADE_DATA.map(row => row[2]).reverse();
  const G = grades.length;
  const totalRow = G + 2;
  const tata = tataDistribusi_();
  const n = examSheets.length;

  // Kolom di sheet Rekap: komponen mulai D, [Bonus Keaktifan], lalu Nilai Akhir dan Nilai Huruf
  const rekapKolom = col => {
    const L = columnToLetter(col);
    return `${CONFIG.SUMMARY_SHEET}!$${L}$2:$${L}$${mahasiswaCount + 1}`;
  };
  const finalCol = kolomAkhirRekap_(SpreadsheetApp.getActiveSpreadsheet(), n);
  const akhir = rekapKolom(finalCol);
  const huruf = rekapKolom(finalCol + 1);
  const batasCell = `$B$${tata.batas}`;
  const minLulus = `INDEX(${CONFIG.GRADE_SHEET}!$A:$A,MATCH(${batasCell},${CONFIG.GRADE_SHEET}!$C:$C,0))`;

  // 1. Distribusi nilai huruf
  sheet.getRange(1, 1, 1, 3).setValues([["Nilai", "Jumlah", "Persentase"]]);
  formatHeader(sheet.getRange(1, 1, 1, 3));
  sheet.getRange(2, 1, G, 1).setValues(grades.map(g => [g]));
  sheet.getRange(2, 2, G, 1).setFormulas(lokal_(grades.map(g => [`=COUNTIF(${huruf},"${g}")`])));
  sheet.getRange(2, 3, G, 1).setFormulas(lokal_(grades.map((_, i) => [`=B${i + 2}/${mahasiswaCount}`])));
  sheet.getRange(2, 3, G, 1).setNumberFormat("0.00%");

  sheet.getRange(totalRow, 1).setValue("Total");
  sheet.getRange(totalRow, 2).setFormula(lokal_(`=SUM(B2:B${G + 1})`));
  sheet.getRange(totalRow, 3).setFormula(lokal_(`=SUM(C2:C${G + 1})`));
  sheet.getRange(totalRow, 3).setNumberFormat("0.00%");
  sheet.getRange(totalRow, 1, 1, 3).setFontWeight("bold");
  applyTableBorder(sheet, 1, 1, totalRow, 3);

  // 2. Ringkasan Nilai Akhir
  const r0 = tata.ringkasan;
  const lulusRow = tata.batas + 1;
  const ringkasan = [
    ["Jumlah mahasiswa", `=COUNT(${akhir})`],
    ["Rata-rata", `=AVERAGE(${akhir})`],
    ["Median", `=MEDIAN(${akhir})`],
    ["Minimum", `=MIN(${akhir})`],
    ["Maksimum", `=MAX(${akhir})`],
    ["Simpangan baku", `=STDEV(${akhir})`],
    ["Batas lulus (minimal)", batasLulus],
    ["Lulus", `=COUNTIF(${akhir},">="&${minLulus})`],
    ["Tidak lulus", `=B${r0 + 1}-B${lulusRow}`],
    ["Persentase lulus", `=IF(B${r0 + 1}=0,0,B${lulusRow}/B${r0 + 1})`],
  ];
  sheet.getRange(r0, 1, 1, 2).setValues([["Ringkasan Nilai Akhir", ""]]).merge();
  formatHeader(sheet.getRange(r0, 1, 1, 2));
  sheet.getRange(r0 + 1, 1, ringkasan.length, 1).setValues(ringkasan.map(r => [r[0]]));
  ringkasan.forEach((r, i) => {
    const cell = sheet.getRange(r0 + 1 + i, 2);
    if (String(r[1]).startsWith("=")) cell.setFormula(lokal_(r[1]));
    else cell.setValue(r[1]);
  });
  applyDynamicNumberFormat(sheet.getRange(r0 + 1, 2, 6, 1));
  sheet.getRange(r0 + ringkasan.length, 2).setNumberFormat("0.00%");

  const batas = sheet.getRange(tata.batas, 2);
  batas
    .setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(CONFIG.GRADE_DATA.map(row => row[2]).reverse(), true)
      .setAllowInvalid(false)
      .setHelpText("Nilai huruf terendah yang dihitung lulus")
      .build())
    .setBackground("#FEF9E7")
    .setHorizontalAlignment("center")
    .setNote("Bisa diubah: nilai huruf terendah yang dihitung lulus. Pilihan ini tetap dipakai saat rekap diperbarui.");
  sheet.getRange(r0 + ringkasan.length, 1, 1, 2).setFontWeight("bold");
  applyTableBorder(sheet, r0, 1, ringkasan.length + 1, 2);

  // 3. Sebaran Nilai Akhir per rentang 10
  const s0 = tata.sebaran;
  const rentang = Array.from({ length: 10 }, (_, i) => {
    const lo = i * 10;
    return i < 9
      ? [`${lo}–<${lo + 10}`, `=COUNTIFS(${akhir},">=${lo}",${akhir},"<${lo + 10}")`]
      : [`${lo}–100`, `=COUNTIFS(${akhir},">=${lo}",${akhir},"<=100")`];
  });
  sheet.getRange(s0, 1, 1, 2).setValues([["Rentang Nilai Akhir", "Jumlah"]]);
  formatHeader(sheet.getRange(s0, 1, 1, 2));
  sheet.getRange(s0 + 1, 1, rentang.length, 1).setValues(rentang.map(r => [r[0]]));
  sheet.getRange(s0 + 1, 2, rentang.length, 1).setFormulas(lokal_(rentang.map(r => [r[1]])));
  applyTableBorder(sheet, s0, 1, rentang.length + 1, 2);

  // 4. Statistik dan distribusi huruf per komponen. Jumlah huruf dihitung dari batas di
  // sheet Nilai, supaya ikut berubah bila batas nilai huruf diubah.
  const k0 = tata.komponen;
  const headerK = ["Komponen", "Rata-rata", "Median", "Min", "Max", "Std. Dev", "% Lulus", ...grades];
  const baris = [
    ...examSheets.map((exam, i) => ({ label: exam.label, rg: rekapKolom(4 + i) })),
    { label: "Nilai Akhir", rg: akhir },
  ];
  const gradeRowNilai = k => G + 1 - k; // baris di sheet Nilai untuk grades[k] (sheet Nilai urut naik)
  const hitungHuruf = (rg, k) => {
    const r = gradeRowNilai(k);
    const atas = `COUNTIF(${rg},">="&${CONFIG.GRADE_SHEET}!$A$${r})`;
    return k === 0 ? `=${atas}` : `=${atas}-COUNTIF(${rg},">="&${CONFIG.GRADE_SHEET}!$A$${r + 1})`;
  };

  sheet.getRange(k0, 1, 1, headerK.length).setValues([headerK]);
  formatHeader(sheet.getRange(k0, 1, 1, headerK.length));
  sheet.getRange(k0 + 1, 1, baris.length, 1).setValues(baris.map(b => [b.label]));
  sheet.getRange(k0 + 1, 2, baris.length, headerK.length - 1).setFormulas(lokal_(baris.map(b => [
    `=AVERAGE(${b.rg})`,
    `=MEDIAN(${b.rg})`,
    `=MIN(${b.rg})`,
    `=MAX(${b.rg})`,
    `=STDEV(${b.rg})`,
    `=IF(COUNT(${b.rg})=0,0,COUNTIF(${b.rg},">="&${minLulus})/COUNT(${b.rg}))`,
    ...grades.map((_, k) => hitungHuruf(b.rg, k)),
  ])));
  applyDynamicNumberFormat(sheet.getRange(k0 + 1, 2, baris.length, 5));
  sheet.getRange(k0 + 1, 7, baris.length, 1).setNumberFormat("0.00%");
  sheet.getRange(k0 + baris.length, 1, 1, headerK.length).setFontWeight("bold");
  applyTableBorder(sheet, k0, 1, baris.length + 1, headerK.length);

  sheet.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule()
      .setGradientMinpointWithValue("#F4CCCC", SpreadsheetApp.InterpolationType.NUMBER, "0")
      .setGradientMidpointWithValue("#FFF2CC", SpreadsheetApp.InterpolationType.NUMBER, "50")
      .setGradientMaxpointWithValue("#D9EAD3", SpreadsheetApp.InterpolationType.NUMBER, "100")
      .setRanges([sheet.getRange(k0 + 1, 2, baris.length, 1)])
      .build(),
  ]);

  setColumnWidths(sheet, [170, 100, 100, ...Array(headerK.length - 3).fill(80)]);
  sheet.setFrozenRows(1);

  // Grafik berjajar di kanan tabel 1–3
  const grafik = (judul, range, kolom, tipe) => sheet.insertChart(sheet.newChart()
    .setChartType(tipe || Charts.ChartType.COLUMN)
    .addRange(range)
    .setPosition(1, kolom, 0, 0)
    .setOption("title", judul)
    .setOption("legend", { position: "none" })
    .setOption("width", 450)
    .setOption("height", 300)
    .build());

  grafik("Distribusi Nilai Huruf", sheet.getRange(1, 1, G + 1, 2), 5);
  grafik("Sebaran Nilai Akhir", sheet.getRange(s0, 1, rentang.length + 1, 2), 11);
  grafik("Rata-rata per Komponen", sheet.getRange(k0, 1, baris.length + 1, 2), 17, Charts.ChartType.BAR);
}

// Kolom Nilai Akhir di Rekap: sesudah kolom komponen, dan sesudah kolom Bonus Keaktifan bila ada
function kolomAkhirRekap_(ss, jumlahKomponen) {
  return 4 + jumlahKomponen + (sheetKeaktifan_(ss) ? 1 : 0);
}

// Nilai baris Adjust di Rekap lama, per judul kolom (komponen dan Nilai Akhir)
function bacaAdjustRekap_(ss) {
  const rekap = ss.getSheetByName(CONFIG.SUMMARY_SHEET);
  if (!rekap || rekap.getLastRow() < 2 || rekap.getLastColumn() < 4) return {};
  const data = rekap.getDataRange().getValues();
  const baris = data.findIndex(r => String(r[2]).trim() === "Adjust");
  if (baris < 1) return {};
  const hasil = {};
  data[0].forEach((judul, c) => {
    const v = data[baris][c];
    if (c >= 3 && judul !== "" && typeof v === "number" && v !== 0) hasil[String(judul)] = v;
  });
  return hasil;
}

function kembalikanAdjustRekap_(sheet, adjustLama) {
  if (!Object.keys(adjustLama).length) return;
  const data = sheet.getDataRange().getValues();
  const baris = data.findIndex(r => String(r[2]).trim() === "Adjust");
  if (baris < 1) return;
  data[0].forEach((judul, c) => {
    if (c >= 3 && adjustLama[String(judul)] !== undefined) {
      sheet.getRange(baris + 1, c + 1).setValue(adjustLama[String(judul)]);
    }
  });
}

// Rata-rata yang mengabaikan nilai 0 (mis. tidak ikut ujian); kosong bila semuanya 0.
function rataTanpaNol_(rg) {
  return `=IFERROR(AVERAGEIF(${rg},"<>0"),"")`;
}

const JUDUL_COLOR_SCALE = "Color scale";

// Skala warna merah–kuning–hijau (0–50–100) yang bisa dimatikan lewat kotak centang.
// Aturan gradien bawaan tidak bisa bersyarat, jadi dibuat 20 pita warna dengan rumus
// yang ikut memeriksa centangnya. Rumus tanpa koma agar berlaku di semua locale.
function aturanSkalaWarna_(selCentang, selAcuan, ranges) {
  const hex = h => [1, 3, 5].map(i => parseInt(h.substr(i, 2), 16));
  const campur = (a, b, t) => "#" + hex(a).map((x, i) =>
    Math.round(x + (hex(b)[i] - x) * t).toString(16).padStart(2, "0")).join("");
  const warna = v => v <= 50 ? campur("#F4CCCC", "#FFF2CC", v / 50) : campur("#FFF2CC", "#D9EAD3", (v - 50) / 50);
  const LEBAR = 5;
  return Array.from({ length: 100 / LEBAR }, (_, i) => {
    const lo = i * LEBAR, hi = lo + LEBAR;
    const syarat = [`(${selCentang}=TRUE)`, `ISNUMBER(${selAcuan})`];
    if (i > 0) syarat.push(`(${selAcuan}>=${lo})`);
    if (hi < 100) syarat.push(`(${selAcuan}<${hi})`);
    return SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(`=(${syarat.join("*")})>0`)
      .setBackground(warna(lo + LEBAR / 2))
      .setRanges(ranges)
      .build();
  });
}

// Status kotak centang Color scale di Rekap lama (null bila tidak ada)
function bacaColorScaleRekap_(ss) {
  const rekap = ss.getSheetByName(CONFIG.SUMMARY_SHEET);
  if (!rekap || rekap.getLastRow() < 2) return null;
  const header = rekap.getRange(1, 1, 1, rekap.getLastColumn()).getValues()[0];
  const c = header.indexOf(JUDUL_COLOR_SCALE);
  return c < 0 ? null : rekap.getRange(2, c + 1).getValue() === true;
}

function kembalikanColorScaleRekap_(sheet, lama) {
  if (lama !== false) return;
  const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const c = header.indexOf(JUDUL_COLOR_SCALE);
  if (c >= 0) sheet.getRange(2, c + 1).uncheck();
}

function buatSummarySheet(sheet, examSheets, mahasiswaCount) {
  const keaktifan = sheetKeaktifan_(SpreadsheetApp.getActiveSpreadsheet());
  const headers = [
    "No.",
    "NIM",
    "Nama",
    ...examSheets.map(exam => exam.label),
    ...(keaktifan ? [JUDUL_BONUS_REKAP] : []),
    "Nilai Akhir",
    "Nilai Huruf"
  ];

  const firstExamCol = 4;
  const lastExamCol = firstExamCol + examSheets.length - 1;
  const bonusCol = keaktifan ? lastExamCol + 1 : null;
  const finalCol = (bonusCol || lastExamCol) + 1;
  const gradeCol = finalCol + 1;
  const minRow = mahasiswaCount + 2;
  const avgRow = mahasiswaCount + 3;
  const avgNolRow = mahasiswaCount + 4;
  const medianRow = mahasiswaCount + 5;
  const maxRow = mahasiswaCount + 6;
  const stdRow = mahasiswaCount + 7;
  const adjustRow = mahasiswaCount + 8;
  const jumlahStat = adjustRow - minRow;

  sheet
    .getRange(1, 1, 1, headers.length)
    .setValues([headers]);

  formatHeader(sheet.getRange(1, 1, 1, headers.length));

  const mahasiswaData = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName(CONFIG.MAHASISWA_SHEET)
    .getRange(2, 1, mahasiswaCount, 3)
    .getValues();

  sheet
    .getRange(2, 1, mahasiswaCount, 3)
    .setValues(mahasiswaData);

  sheet.getRange(minRow, 3).setValue("Min");
  sheet.getRange(avgRow, 3).setValue("Average");
  sheet.getRange(avgNolRow, 3).setValue("Average (tanpa 0)");
  sheet.getRange(medianRow, 3).setValue("Median");
  sheet.getRange(maxRow, 3).setValue("Max");
  sheet.getRange(stdRow, 3).setValue("Std. Dev");
  sheet.getRange(adjustRow, 3).setValue("Adjust");

  sheet.getRange(minRow, 3, jumlahStat + 1, 1)
    .setFontWeight("bold")
    .setHorizontalAlignment("right");

  examSheets.forEach((exam, index) => {
    const col = firstExamCol + index;
    const colLetter = columnToLetter(col);
    const adjustCell = `${colLetter}${adjustRow}`;
    // Nilai komponen = kolom terakhir sheetnya (Nilai, atau Nilai Akhir bila ada remedial).
    // N() membuat sel kosong atau "" dihitung 0.
    const sourceCell = (row) =>
      `N(OFFSET(${refSheet_(exam.sheetName)}!$A$${row},0,COUNTA(${refSheet_(exam.sheetName)}!$1:$1)-1))`;

    const formulas = Array.from(
      { length: mahasiswaCount },
      (_, i) => [
        // nilai 0 = tidak ikut ujian, tidak mendapat adjust
        `=IF(${sourceCell(i + 2)}=0,0,MIN(100,MAX(0,${sourceCell(i + 2)}+${adjustCell})))`
      ]
    );

    sheet
      .getRange(2, col, mahasiswaCount, 1)
      .setFormulas(lokal_(formulas));

    sheet
      .getRange(stdRow, col)
      .setFormula(lokal_(`=STDEV(${colLetter}2:${colLetter}${mahasiswaCount + 1})`));

    sheet
      .getRange(minRow, col)
      .setFormula(lokal_(`=MIN(${colLetter}2:${colLetter}${mahasiswaCount + 1})`));

    sheet
      .getRange(avgRow, col)
      .setFormula(lokal_(`=AVERAGE(${colLetter}2:${colLetter}${mahasiswaCount + 1})`));

    sheet
      .getRange(avgNolRow, col)
      .setFormula(lokal_(rataTanpaNol_(`${colLetter}2:${colLetter}${mahasiswaCount + 1}`)));

    sheet
      .getRange(medianRow, col)
      .setFormula(lokal_(`=MEDIAN(${colLetter}2:${colLetter}${mahasiswaCount + 1})`));

    sheet
      .getRange(maxRow, col)
      .setFormula(lokal_(`=MAX(${colLetter}2:${colLetter}${mahasiswaCount + 1})`));

    sheet
      .getRange(adjustRow, col)
      .setValue(0);
  });

  // Bonus keaktifan: diambil dari kolom Bonus sheet Keaktifan (baris sejajar dengan Mahasiswa)
  if (bonusCol) {
    const bonusLetter = columnToLetter(bonusCol);
    const ref = refSheet_(keaktifan.getName());
    const bonusLetterSumber = columnToLetter(KEAKTIFAN_BONUS_COL);
    sheet.getRange(2, bonusCol, mahasiswaCount, 1).setFormulas(lokal_(
      Array.from({ length: mahasiswaCount }, (_, i) => [`=N(${ref}!${bonusLetterSumber}${i + 2})`])
    ));
    const rg = `${bonusLetter}2:${bonusLetter}${mahasiswaCount + 1}`;
    [[minRow, "MIN"], [avgRow, "AVERAGE"], [medianRow, "MEDIAN"], [maxRow, "MAX"], [stdRow, "STDEV"]]
      .forEach(([row, fn]) => sheet.getRange(row, bonusCol).setFormula(lokal_(`=${fn}(${rg})`)));
    sheet.getRange(avgNolRow, bonusCol).setFormula(lokal_(rataTanpaNol_(rg)));
    sheet.getRange(2, bonusCol, mahasiswaCount, 1).setFontColor("#000000");
  }

  const finalLetter = columnToLetter(finalCol);
  const finalAdjustCell = `${finalLetter}${adjustRow}`;
  const finalFormulas = [];
  const gradeFormulas = [];

  for (let row = 2; row <= mahasiswaCount + 1; row++) {
    const scoreRange =
      `${columnToLetter(firstExamCol)}${row}:` +
      `${columnToLetter(lastExamCol)}${row}`;
    const bonus = bonusCol ? ` + ${columnToLetter(bonusCol)}${row}` : "";

    const dasar = `SUMPRODUCT(${scoreRange},TRANSPOSE(Bobot!C2:C${examSheets.length + 1}))/100${bonus}`;
    finalFormulas.push([
      `=IF(${dasar}=0,0,MIN(100,MAX(0,${dasar} + ${finalAdjustCell})))`
    ]);

    gradeFormulas.push([
      `=INDEX(Nilai!C:C,MATCH(${finalLetter}${row},Nilai!A:A,1))`
    ]);
  }

  sheet
    .getRange(2, finalCol, mahasiswaCount, 1)
    .setFormulas(lokal_(finalFormulas));

  sheet
    .getRange(2, gradeCol, mahasiswaCount, 1)
    .setFormulas(lokal_(gradeFormulas));

  sheet.getRange(2, finalCol, mahasiswaCount, 2).setFontWeight("bold");

  sheet
    .getRange(stdRow, finalCol)
    .setFormula(lokal_(`=STDEV(${finalLetter}2:${finalLetter}${mahasiswaCount + 1})`));

  sheet
    .getRange(minRow, finalCol)
    .setFormula(lokal_(`=MIN(${finalLetter}2:${finalLetter}${mahasiswaCount + 1})`));

  sheet
    .getRange(avgRow, finalCol)
    .setFormula(lokal_(`=AVERAGE(${finalLetter}2:${finalLetter}${mahasiswaCount + 1})`));

  sheet
    .getRange(avgNolRow, finalCol)
    .setFormula(lokal_(rataTanpaNol_(`${finalLetter}2:${finalLetter}${mahasiswaCount + 1}`)));

  sheet
    .getRange(medianRow, finalCol)
    .setFormula(lokal_(`=MEDIAN(${finalLetter}2:${finalLetter}${mahasiswaCount + 1})`));

  sheet
    .getRange(maxRow, finalCol)
    .setFormula(lokal_(`=MAX(${finalLetter}2:${finalLetter}${mahasiswaCount + 1})`));

  sheet.getRange(adjustRow, finalCol).setValue(0);

  sheet.getRange(minRow, firstExamCol, jumlahStat, finalCol - firstExamCol + 1).setFontWeight("bold");

  const gradeColors = {
    "A":  "#D9EAD3",
    "B+": "#E2F0D9",
    "B":  "#EBF5E1",
    "C+": "#FFF2CC",
    "C":  "#FCE5CD",
    "D+": "#F9D0C4",
    "D":  "#F9D0C4",
    "E":  "#F4CCCC"
  };

  // Kotak centang Color scale, di kanan tabel dengan satu kolom jeda
  const csCol = gradeCol + 2;
  sheet.getRange(1, csCol).setValue(JUDUL_COLOR_SCALE);
  formatHeader(sheet.getRange(1, csCol));
  sheet.getRange(1, csCol).setWrap(true).setVerticalAlignment("middle");
  sheet.getRange(2, csCol).insertCheckboxes().check().setHorizontalAlignment("center");
  applyTableBorder(sheet, 1, csCol, 2, 1);
  sheet.setColumnWidth(gradeCol + 1, 20);
  sheet.setColumnWidth(csCol, LEBAR_REKAP.NILAI);

  // Nilai komponen, Nilai Akhir, dan baris Average diwarnai bila dicentang;
  // bonus (bukan skala 0–100) tidak. Kolom pertama rentang harus D2 (acuan rumus relatif).
  const avgColorRules = aturanSkalaWarna_(`$${columnToLetter(csCol)}$2`, columnToLetter(firstExamCol) + "2", [
    sheet.getRange(2, firstExamCol, mahasiswaCount, examSheets.length),
    sheet.getRange(2, finalCol, mahasiswaCount, 1),
    sheet.getRange(avgRow, firstExamCol, 2, examSheets.length),
    sheet.getRange(avgRow, finalCol, 2, 1),
  ]);

  const gradeRange = sheet.getRange(2, gradeCol, mahasiswaCount, 1);
  const gradeCfRules = Object.entries(gradeColors).map(([grade, color]) =>
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(grade)
      .setBackground(color)
      .setRanges([gradeRange])
      .build()
  );
  sheet.setConditionalFormatRules([...avgColorRules, ...gradeCfRules]);

  applyDynamicNumberFormat(
    sheet.getRange(2, firstExamCol, adjustRow - 1, finalCol - firstExamCol + 1)
  );

  applyTableBorder(sheet, 1, 1, adjustRow, headers.length);

  // Lebar kompak: judul kolom dibungkus (wrap), kolom nilai sempit,
  // NIM & Nama menyesuaikan isi terpanjang.
  sheet.getRange(1, 1, 1, headers.length)
    .setWrap(true)
    .setVerticalAlignment("middle")
    .setHorizontalAlignment("center");
  sheet.setColumnWidth(1, LEBAR_REKAP.NO);
  sesuaikanLebarKolom_(sheet, 2, LEBAR_REKAP.NIM_MIN);
  sesuaikanLebarKolom_(sheet, 3, LEBAR_REKAP.NAMA_MIN);
  sheet.setColumnWidths(firstExamCol, headers.length - 3, LEBAR_REKAP.NILAI);

  sheet.setFrozenRows(1);
}

function getExamSheetNames() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheets()
    .map(s => s.getName())
    .filter(name => !CONFIG.EXCLUDED_SHEETS.includes(name))
    .filter(name => !name.endsWith(CONFIG.KEY_SUFFIX));
}

function showHapusSheetUjian() {
  const ui = SpreadsheetApp.getUi();
  const sheets = getExamSheetNames();

  if (sheets.length === 0) {
    ui.alert("Tidak ada sheet ujian.");
    return;
  }

  const html = HtmlService.createHtmlOutputFromFile("DialogHapus")
    .setWidth(360)
    .setHeight(200);
  ui.showModalDialog(html, "Hapus Sheet Ujian");
}

function hapusSheetUjian(namaSheet) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(namaSheet);
  if (sheet) ss.deleteSheet(sheet);

  // Jika sheet Jawaban PG, hapus juga pasangan Kunci-nya
  if (namaSheet.endsWith(CONFIG.ANSWER_SUFFIX)) {
    const namaUjian = namaSheet.slice(0, -CONFIG.ANSWER_SUFFIX.length);
    const kunciSheet = ss.getSheetByName(namaUjian + CONFIG.KEY_SUFFIX);
    if (kunciSheet) ss.deleteSheet(kunciSheet);
  }
}

function showRenameSheetUjian() {
  const ui = SpreadsheetApp.getUi();
  const sheets = getExamSheetNames();

  if (sheets.length === 0) {
    ui.alert("Tidak ada sheet ujian.");
    return;
  }

  const html = HtmlService.createHtmlOutputFromFile("DialogRename")
    .setWidth(360)
    .setHeight(240);
  ui.showModalDialog(html, "Rename Sheet Ujian");
}

function renameSheetUjian(namaLama, namaBaru) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  namaBaru = namaBaru.trim();

  if (!namaBaru) return { ok: false, pesan: "Nama baru tidak boleh kosong." };
  if (namaBaru.length > 100) return { ok: false, pesan: "Nama terlalu panjang." };
  if (CONFIG.EXCLUDED_SHEETS.includes(namaBaru)) return { ok: false, pesan: `Nama "${namaBaru}" dicadangkan untuk sistem.` };
  if (ss.getSheetByName(namaBaru)) return { ok: false, pesan: `Sheet "${namaBaru}" sudah ada.` };

  const sheet = ss.getSheetByName(namaLama);
  if (!sheet) return { ok: false, pesan: `Sheet "${namaLama}" tidak ditemukan.` };
  sheet.setName(namaBaru);

  // Jika sheet Jawaban PG, rename juga pasangan Kunci-nya
  if (namaLama.endsWith(CONFIG.ANSWER_SUFFIX)) {
    const namaUjianLama = namaLama.slice(0, -CONFIG.ANSWER_SUFFIX.length);
    const namaUjianBaru = namaBaru.slice(0, -CONFIG.ANSWER_SUFFIX.length);
    const kunciSheet = ss.getSheetByName(namaUjianLama + CONFIG.KEY_SUFFIX);
    if (kunciSheet) kunciSheet.setName(namaUjianBaru + CONFIG.KEY_SUFFIX);
  }

  // Pertahankan posisi dan status centang sheet ini di pilihan rekap.
  // Kalau awalan "#" ditambah/dibuang, status centangnya kembali ke default (posisi tetap).
  const config = getRekapConfig(ss);
  if (config.order.includes(namaLama) || config.excluded.includes(namaLama)) {
    const ganti = n => n === namaLama ? namaBaru : n;
    const resetCentang = diabaikanDefault(namaLama) !== diabaikanDefault(namaBaru);
    const excluded = config.excluded.filter(n => n !== namaLama);
    const dulunyaDikecualikan = excluded.length !== config.excluded.length;
    if (resetCentang ? diabaikanDefault(namaBaru) : dulunyaDikecualikan) {
      excluded.push(namaBaru);
    }
    setRekapConfig(ss, {
      order: config.order.map(ganti),
      excluded
    });
  }

  return { ok: true };
}

function resetRekap() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const sheetsToDelete = [
    CONFIG.WEIGHTS_SHEET,
    CONFIG.GRADE_SHEET,
    CONFIG.SUMMARY_SHEET,
    CONFIG.DISTRIBUTION_SHEET
  ];

  const existing = sheetsToDelete.filter(name => ss.getSheetByName(name));

  if (existing.length === 0) {
    ui.alert("Tidak ada sheet rekap untuk dihapus.");
    return;
  }

  const confirm = ui.alert(
    "Reset Rekap",
    `Sheet ${existing.map(n => `"${n}"`).join(", ")} akan DIHAPUS PERMANEN. Lanjutkan?`,
    ui.ButtonSet.YES_NO
  );

  if (confirm !== ui.Button.YES) return;

  existing.forEach(name => {
    ss.deleteSheet(ss.getSheetByName(name));
  });
}

function resetSemua() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const confirm1 = ui.alert(
    "Reset Spreadsheet",
    "Semua sheet (Mahasiswa, Bobot, Nilai, Rekap, dan semua sheet nilai ujian) akan DIHAPUS PERMANEN. Aksi ini tidak bisa dibatalkan. Lanjutkan?",
    ui.ButtonSet.YES_NO
  );

  if (confirm1 !== ui.Button.YES) return;

  const response = ui.prompt(
    "Konfirmasi Akhir",
    'Ketik "HAPUS" (tanpa tanda kutip) untuk melanjutkan:',
    ui.ButtonSet.OK_CANCEL
  );

  if (response.getSelectedButton() !== ui.Button.OK) return;
  if (response.getResponseText().trim().toUpperCase() !== "HAPUS") {
    ui.alert("Reset dibatalkan. Teks konfirmasi tidak sesuai.");
    return;
  }

  const placeholder = ss.insertSheet("Sheet1_temp_" + new Date().getTime());

  ss.getSheets().forEach(sheet => {
    if (sheet.getSheetId() !== placeholder.getSheetId()) {
      ss.deleteSheet(sheet);
    }
  });

  placeholder.setName("Sheet1");
}

function recreateSheet(ss, sheetName) {
  const existingSheet = ss.getSheetByName(sheetName);

  if (existingSheet) {
    ss.deleteSheet(existingSheet);
  }

  const sheet = ss.insertSheet(sheetName);

  ss.setActiveSheet(sheet);
  ss.moveActiveSheet(ss.getNumSheets());
  siadoDiKanan_(ss);

  return sheet;
}

// Sheet SIADO selalu di paling kanan; sheet aktif dikembalikan seperti semula
function siadoDiKanan_(ss) {
  const siado = ss.getSheetByName(CONFIG.SIAKAD_SHEET);
  const n = ss.getNumSheets();
  if (!siado || siado.getIndex() === n) return;
  const aktif = ss.getActiveSheet();
  ss.setActiveSheet(siado);
  ss.moveActiveSheet(n);
  if (aktif && aktif.getSheetId() !== siado.getSheetId()) ss.setActiveSheet(aktif);
}

function confirmOverwriteIfExists(ui, ss, sheetName) {
  const existing = ss.getSheetByName(sheetName);

  if (existing && existing.getLastRow() > 1) {
    const confirm = ui.alert(
      "Konfirmasi",
      `Sheet "${sheetName}" sudah ada dan berisi data. Sheet ini akan dihapus dan dibuat ulang. Lanjutkan?`,
      ui.ButtonSet.YES_NO
    );
    return confirm === ui.Button.YES;
  }

  return true;
}

function removeDefaultSheet1(ss) {
  const sheet1 = ss.getSheetByName("Sheet1");
  if (sheet1 && ss.getNumSheets() > 1) {
    ss.deleteSheet(sheet1);
  }
}

function formatHeader(range) {
  range
    .setFontWeight("bold")
    .setHorizontalAlignment("center");
}

function applyTableBorder(sheet, row, col, numRows, numCols) {
  sheet
    .getRange(row, col, numRows, numCols)
    .setBorder(true, true, true, true, true, true);
}

// Lebar "auto" = menyesuaikan isi sel terpanjang di kolom itu
function setColumnWidths(sheet, widths) {
  widths.forEach((width, index) => {
    if (width === "auto") sesuaikanLebarKolom_(sheet, index + 1);
    else sheet.setColumnWidth(index + 1, width);
  });
}

const LEBAR_AUTO_MIN = 150;
const LEBAR_REKAP = { NO: 40, NIM_MIN: 80, NAMA_MIN: 100, NILAI: 70 };

function sesuaikanLebarKolom_(sheet, col, min = LEBAR_AUTO_MIN) {
  SpreadsheetApp.flush(); // rumus nama (dari sheet Mahasiswa) harus sudah terhitung
  sheet.autoResizeColumn(col);
  sheet.setColumnWidth(col, Math.max(min, sheet.getColumnWidth(col) + 12));
}

function applyColorScale(sheet, range) {
  const rule = SpreadsheetApp.newConditionalFormatRule()
    .setGradientMinpointWithValue("#F4CCCC", SpreadsheetApp.InterpolationType.NUMBER, "0")
    .setGradientMidpointWithValue("#FFF2CC", SpreadsheetApp.InterpolationType.NUMBER, "50")
    .setGradientMaxpointWithValue("#D9EAD3", SpreadsheetApp.InterpolationType.NUMBER, "100")
    .setRanges([range])
    .build();
  const rules = sheet.getConditionalFormatRules();
  rules.push(rule);
  sheet.setConditionalFormatRules(rules);
}

// Sel nilai yang terisi tapi bukan angka atau di luar 0–100 diberi warna merah tegas.
// Ditaruh paling depan supaya mengalahkan skala warna nilai. Aturan lama untuk rentang yang
// berawal di kolom yang sama diganti; aturan kolom lain (mis. kolom Remedial) dibiarkan.
function applyInvalidScoreRule(sheet, range) {
  const cell = columnToLetter(range.getColumn()) + range.getRow();
  const rule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(rumusNilaiTidakValid_(cell))
    .setBackground("#CC0000")
    .setFontColor("#FFFFFF")
    .setRanges([range])
    .build();

  const lainnya = sheet.getConditionalFormatRules().filter(r => {
    const bc = r.getBooleanCondition();
    return !(bc
      && bc.getCriteriaType() === SpreadsheetApp.BooleanCriteria.CUSTOM_FORMULA
      && String(bc.getCriteriaValues()[0]).includes("NOT(ISNUMBER(")
      && r.getRanges().some(rg => rg.getColumn() === range.getColumn()));
  });

  sheet.setConditionalFormatRules([rule, ...lainnya]);
}

function applyDynamicNumberFormat(range) {
  range.setNumberFormat('0.##');
}

function columnToLetter(column) {
  let temp;
  let letter = "";

  while (column > 0) {
    temp = (column - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    column = (column - temp - 1) / 26;
  }

  return letter;
}

function exportPDF() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const rekapSheet = ss.getSheetByName(CONFIG.SUMMARY_SHEET);
  const distribusiSheet = ss.getSheetByName(CONFIG.DISTRIBUTION_SHEET);

  if (!rekapSheet) {
    ui.alert(`Sheet "${CONFIG.SUMMARY_SHEET}" tidak ditemukan. Jalankan Rekap terlebih dahulu.`);
    return;
  }

  const ssId = ss.getId();
  const fileName = ss.getName();
  const token = ScriptApp.getOAuthToken();
  const parentFolder = DriveApp.getFileById(ssId).getParents().next();

  const now = new Date();
  const timestamp = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd HH.mm");

  const sheetsToExport = [
    { sheet: rekapSheet, suffix: "" },
    ...(distribusiSheet ? [{ sheet: distribusiSheet, suffix: " - Distribusi" }] : [])
  ];

  const links = [];

  sheetsToExport.forEach(({ sheet, suffix }) => {
    // Kotak centang Color scale (dan kolom jeda di kirinya) tidak ikut dicetak
    const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const csCol = header.indexOf(JUDUL_COLOR_SCALE) + 1;
    if (csCol > 1) sheet.hideColumns(csCol - 1, 2);
    const numCols = csCol > 1 ? csCol - 2 : sheet.getLastColumn();

    sheet.insertRowBefore(1);
    const judul = sheet.getRange(1, 1, 1, numCols);
    judul.merge();
    judul.setValue(sheet.getName());
    judul.setFontSize(14);
    judul.setFontWeight("bold");
    judul.setHorizontalAlignment("center");
    judul.setVerticalAlignment("middle");
    sheet.setRowHeight(1, 40);

    SpreadsheetApp.flush();

    const url =
      `https://docs.google.com/spreadsheets/d/${ssId}/export` +
      `?format=pdf` +
      `&size=A4` +
      `&portrait=false` +
      `&fitw=true` +
      `&sheetnames=false` +
      `&printtitle=false` +
      `&pagenumbers=false` +
      `&gridlines=false` +
      `&fzr=false` +
      `&gid=${sheet.getSheetId()}`;

    const response = UrlFetchApp.fetch(url, {
      headers: { Authorization: `Bearer ${token}` }
    });

    sheet.deleteRow(1);
    if (csCol > 1) sheet.showColumns(csCol - 1, 2);

    const namaFile = `${fileName}${suffix} - ${timestamp}.pdf`;
    const file = parentFolder.createFile(response.getBlob().setName(namaFile));
    links.push({ nama: namaFile, url: file.getUrl() });
  });

  const pesanLinks = links.map(l => `• ${l.nama}\n  ${l.url}`).join("\n\n");
  ui.alert("PDF berhasil disimpan", `File tersimpan di Google Drive:\n\n${pesanLinks}`, ui.ButtonSet.OK);
}

// ===================== Impor nilai dari Excel =====================

function showImporNilai() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mahasiswaSheet = ss.getSheetByName(CONFIG.MAHASISWA_SHEET);

  if (!mahasiswaSheet || mahasiswaSheet.getLastRow() - 1 <= 0) {
    ui.alert(`Sheet "${CONFIG.MAHASISWA_SHEET}" belum ada atau masih kosong. Isi daftar mahasiswa terlebih dahulu.`);
    return;
  }

  let sheet = ss.getSheetByName(CONFIG.IMPORT_SHEET);

  if (!sheet || sheet.getLastRow() === 0) {
    if (!sheet) {
      sheet = ss.insertSheet(CONFIG.IMPORT_SHEET);
      sheet.setTabColor("#F9AB00");
      // Format teks: angka seperti "85.5" / "8,5" dan NIM panjang tidak diubah oleh spreadsheet
      sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).setNumberFormat("@");
      siadoDiKanan_(ss);
    }
    ss.setActiveSheet(sheet);
    ui.alert(
      "Sheet Impor Siap",
      `Tempel data dari Excel ke sheet "${CONFIG.IMPORT_SHEET}" mulai sel A1, sebaiknya dengan Ctrl+Shift+V (tempel nilai saja). ` +
      `Baris pertama boleh berisi judul kolom.\n\nSetelah itu jalankan lagi menu "Impor nilai dari Excel".`,
      ui.ButtonSet.OK
    );
    return;
  }

  const html = HtmlService.createHtmlOutputFromFile("DialogImpor")
    .setWidth(560)
    .setHeight(640);
  ui.showModalDialog(html, "Impor Nilai");
}

function normalisasiNIM(v) {
  if (v === null || v === undefined) return "";
  if (typeof v === "number") return Number.isInteger(v) ? v.toFixed(0) : String(v);
  return String(v).trim().replace(/^'/, "").replace(/\s+/g, "").toUpperCase();
}

// Titik dan koma sama-sama dianggap pemisah desimal (nilai tidak pernah butuh pemisah ribuan)
function parseNilai(v) {
  if (typeof v === "number") return isFinite(v) ? v : null;
  if (v === null || v === undefined) return null;
  const s = String(v).trim().replace(/\s+/g, "");
  if (!/^[-+]?(\d+([.,]\d*)?|[.,]\d+)$/.test(s)) return null;
  return parseFloat(s.replace(",", "."));
}

function getDaftarMahasiswa(ss) {
  const sheet = ss.getSheetByName(CONFIG.MAHASISWA_SHEET);
  const count = sheet.getLastRow() - 1;
  if (count <= 0) return [];
  return sheet.getRange(2, 2, count, 2).getValues()
    .map(([nim, nama]) => ({ nim: normalisasiNIM(nim), nama: String(nama) }));
}

function getScoreSheetNames(ss) {
  return getExamSheets(ss)
    .map(exam => exam.sheetName)
    .filter(name => !name.endsWith(CONFIG.ANSWER_SUFFIX));
}

// Kolom yang bisa menjadi tujuan impor. Sheet bersubkomponen diwakili tiap subkomponennya
// ("Tugas › Tugas 1"), karena kolom Nilainya berisi rumus.
// Kolom Remedial juga bisa menjadi tujuan ("UTS › Remedial"), termasuk untuk ujian pilihan
// ganda dan sheet pengumpulan yang kolom nilainya sendiri tidak bisa diimpor.
function getImporTargets_(ss) {
  const hasil = [];
  getExamSheets(ss).forEach(({ sheetName: nama }) => {
    const sheet = ss.getSheetByName(nama);
    if (!nama.endsWith(CONFIG.ANSWER_SUFFIX) && !infoPengumpulan_(sheet)) {
      const s = strukturSheetNilai_(sheet);
      if (s.sub.length) s.sub.forEach(x => hasil.push({ label: nama + PEMISAH_SUB + x.nama, sheet: nama, col: x.col }));
      else hasil.push({ label: nama, sheet: nama, col: s.nilaiCol });
    }
    const rem = infoRemedial_(sheet);
    if (rem) hasil.push({ label: nama + PEMISAH_SUB + JUDUL_REMEDIAL, sheet: nama, col: rem.remCol });
  });
  return hasil;
}

function cariImporTarget_(ss, label) {
  return getImporTargets_(ss).find(t => t.label === label) || null;
}

// Dipanggil dari DialogImpor saat dibuka
function getImporInfo() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.IMPORT_SHEET);
  if (!sheet || sheet.getLastRow() === 0) throw new Error(`Sheet "${CONFIG.IMPORT_SHEET}" kosong.`);

  const values = sheet.getDataRange().getValues();
  const numCols = values[0].length;
  const nimSet = new Set(getDaftarMahasiswa(ss).map(m => m.nim).filter(Boolean));

  // Baris pertama dianggap judul kolom jika tidak berisi NIM terdaftar dan ada sel teks non-angka
  const baris1 = values[0];
  const adaHeader = !baris1.some(c => nimSet.has(normalisasiNIM(c)))
    && baris1.some(c => c !== "" && parseNilai(c) === null);

  const dataRows = adaHeader ? values.slice(1) : values;

  const kolom = Array.from({ length: numCols }, (_, c) => {
    const isi = dataRows.map(r => r[c]).filter(v => v !== "");
    const cocokNIM = isi.filter(v => nimSet.has(normalisasiNIM(v))).length;
    const angka = isi.map(parseNilai).filter(n => n !== null);
    return {
      index: c,
      huruf: columnToLetter(c + 1),
      judul: String(baris1[c]),
      contoh: isi.slice(0, 3).map(String),
      cocokNIM,
      rasioAngka: isi.length ? angka.length / isi.length : 0,
      dalamRentang: angka.length > 0 && angka.every(n => n >= 0 && n <= 100)
    };
  });

  const tebakNim = kolom.reduce((best, k) => k.cocokNIM > best.cocokNIM ? k : best, kolom[0]).index;

  // Default kolom nilai: kolom paling kanan yang berisi data (selain kolom NIM)
  const terisi = kolom.filter(k => k.index !== tebakNim && k.contoh.length > 0);
  const tebakNilai = terisi.length
    ? terisi[terisi.length - 1].index
    : (tebakNim === numCols - 1 && numCols > 1 ? numCols - 2 : numCols - 1);

  return {
    kolom,
    adaHeader,
    tebakNim,
    tebakNilai,
    jumlahBaris: values.length,
    targets: getImporTargets_(ss).map(t => t.label)
  };
}

// opts: { kolomNim, kolomNilai, adaHeader, skala: "auto"|"100"|"10", target, targetBaru, timpa }
function analisaImpor(ss, opts) {
  const sheet = ss.getSheetByName(CONFIG.IMPORT_SHEET);
  if (!sheet) throw new Error(`Sheet "${CONFIG.IMPORT_SHEET}" tidak ditemukan.`);

  const values = sheet.getDataRange().getValues();
  const rows = opts.adaHeader ? values.slice(1) : values;
  const barisAwal = opts.adaHeader ? 2 : 1;

  const mahasiswa = getDaftarMahasiswa(ss);
  const indexNIM = new Map();
  mahasiswa.forEach((m, i) => { if (m.nim) indexNIM.set(m.nim, i); });

  // Tahap 1: cocokkan NIM dan baca angka mentah
  const mentah = [];
  const tidakTerdaftar = [];
  const ganda = [];
  const tidakValid = [];
  const sudahAda = new Set();

  rows.forEach((r, i) => {
    const baris = barisAwal + i;
    const nimAsli = r[opts.kolomNim];
    const nilaiAsli = r[opts.kolomNilai];
    const nim = normalisasiNIM(nimAsli);
    const nilaiKosong = nilaiAsli === "" || nilaiAsli === null;

    if (!nim && nilaiKosong) return;
    if (!nim) { tidakValid.push({ baris, nim: "", nilai: String(nilaiAsli), alasan: "NIM kosong" }); return; }
    if (!indexNIM.has(nim)) { tidakTerdaftar.push({ baris, nim: String(nimAsli) }); return; }
    if (sudahAda.has(nim)) { ganda.push({ baris, nim: String(nimAsli) }); return; }
    sudahAda.add(nim);
    if (nilaiKosong) return;

    const n = parseNilai(nilaiAsli);
    if (n === null) { tidakValid.push({ baris, nim: String(nimAsli), nilai: String(nilaiAsli), alasan: "bukan angka" }); return; }
    mentah.push({ baris, idx: indexNIM.get(nim), asli: String(nilaiAsli), n });
  });

  // Tahap 2: tentukan skala
  const maks = mentah.reduce((m, x) => Math.max(m, x.n), -Infinity);
  const skala = opts.skala === "auto"
    ? (mentah.length > 0 && maks <= 10 ? "10" : "100")
    : opts.skala;
  const faktor = skala === "10" ? 10 : 1;

  const nilai = new Array(mahasiswa.length);
  const contoh = [];
  mentah.forEach(x => {
    const hasil = Math.round(x.n * faktor * 100) / 100;
    if (hasil < 0 || hasil > 100) {
      tidakValid.push({ baris: x.baris, nim: mahasiswa[x.idx].nim, nilai: x.asli, alasan: `di luar rentang 0–${skala}` });
      return;
    }
    nilai[x.idx] = hasil;
    if (contoh.length < 5) contoh.push({ nim: mahasiswa[x.idx].nim, asli: x.asli, hasil });
  });

  // Tahap 3: bandingkan dengan isi sheet tujuan
  let akanDitimpa = 0;
  if (!opts.targetBaru && opts.target) {
    const t = cariImporTarget_(ss, opts.target);
    const target = t && ss.getSheetByName(t.sheet);
    if (target && target.getLastRow() >= 2) {
      const lama = target.getRange(2, t.col, mahasiswa.length, 1).getValues();
      nilai.forEach((v, i) => {
        if (v !== undefined && lama[i][0] !== "" && lama[i][0] !== v) akanDitimpa++;
      });
    }
  }

  const tanpaNilai = mahasiswa
    .map((m, i) => ({ ...m, ada: nilai[i] !== undefined }))
    .filter(m => !m.ada && m.nim)
    .map(m => ({ nim: m.nim, nama: m.nama }));

  return {
    nilai,
    skala,
    cocok: nilai.filter(v => v !== undefined).length,
    contoh,
    tidakTerdaftar,
    ganda,
    tidakValid,
    tanpaNilai,
    akanDitimpa
  };
}

function previewImpor(opts) {
  const hasil = analisaImpor(SpreadsheetApp.getActiveSpreadsheet(), opts);
  delete hasil.nilai;
  return hasil;
}

function validasiNamaSheetBaru(ss, nama) {
  if (!nama) return "Nama sheet baru tidak boleh kosong.";
  if (nama.length > 100) return "Nama sheet terlalu panjang.";
  if (CONFIG.EXCLUDED_SHEETS.includes(nama)) return `Nama "${nama}" dicadangkan untuk sistem.`;
  if (nama.endsWith(CONFIG.KEY_SUFFIX) || nama.endsWith(CONFIG.ANSWER_SUFFIX)) return `Nama sheet tidak boleh diakhiri "${CONFIG.KEY_SUFFIX}" atau "${CONFIG.ANSWER_SUFFIX}".`;
  if (ss.getSheetByName(nama)) return `Sheet "${nama}" sudah ada. Pilih sheet itu sebagai tujuan, atau pakai nama lain.`;
  return null;
}

// opts: seperti analisaImpor, ditambah { namaBaru, hapusSheet }
function jalankanImpor(opts) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const a = analisaImpor(ss, opts);

  if (a.cocok === 0) throw new Error("Tidak ada nilai yang bisa diimpor.");

  const mahasiswaCount = ss.getSheetByName(CONFIG.MAHASISWA_SHEET).getLastRow() - 1;
  let sheet;
  let col;

  if (opts.targetBaru) {
    const nama = String(opts.namaBaru || "").trim();
    const err = validasiNamaSheetBaru(ss, nama);
    if (err) throw new Error(err);
    sheet = buatScoreSheetBaru(ss, nama, mahasiswaCount);
    col = sheet.getLastColumn();
  } else {
    const t = cariImporTarget_(ss, opts.target);
    if (!t) throw new Error("Pilih sheet nilai tujuan.");
    sheet = ss.getSheetByName(t.sheet);
    col = t.col;
    if (sheet.getLastRow() - 1 < mahasiswaCount) {
      throw new Error(`Sheet "${t.sheet}" memiliki baris lebih sedikit dari jumlah mahasiswa.`);
    }
  }

  const range = sheet.getRange(2, col, mahasiswaCount, 1);
  const lama = range.getValues();
  const adaRumus = range.getFormulas().some(r => r[0] !== "");

  let ditulis = 0;
  let dilewati = 0;
  const baru = lama.map((r, i) => {
    const v = a.nilai[i];
    if (v === undefined) return [r[0]];
    if (r[0] !== "" && !opts.timpa) { dilewati++; return [r[0]]; }
    ditulis++;
    return [v];
  });

  if (adaRumus) {
    // Jangan timpa sel berumus yang tidak ikut diimpor: tulis per sel
    baru.forEach((r, i) => {
      if (r[0] !== lama[i][0]) sheet.getRange(i + 2, col).setValue(r[0]);
    });
  } else {
    range.setValues(baru);
  }

  if (opts.hapusSheet) {
    const imporSheet = ss.getSheetByName(CONFIG.IMPORT_SHEET);
    if (imporSheet) ss.deleteSheet(imporSheet);
  }

  ss.setActiveSheet(sheet);

  return {
    sheet: sheet.getName(),
    ditulis,
    dilewati,
    tidakTerdaftar: a.tidakTerdaftar.length,
    tidakValid: a.tidakValid.length,
    ganda: a.ganda.length,
    tanpaNilai: a.tanpaNilai.length,
    sheetDihapus: !!opts.hapusSheet
  };
}

function hapusSheetImpor() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.IMPORT_SHEET);
  if (sheet) ss.deleteSheet(sheet);
}

// ===================== Isi nilai ke format SIADO =====================
// Isi file xlsx dari SIADO ditempel ke sheet SIADO, lalu kolom yang dipilih diisi dari Rekap
// dengan mencocokkan NIM. Hasilnya disalin kembali ke file xlsx untuk diunggah ke SIADO.
// Baris judul dan baris lain di luar tabel mahasiswa tidak diubah.

const LABEL_NILAI_AKHIR = "Nilai Akhir";
const LABEL_NILAI_HURUF = "Nilai Huruf";

function showIsiSiakad() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (!ss.getSheetByName(CONFIG.SUMMARY_SHEET)) {
    ui.alert(`Sheet "${CONFIG.SUMMARY_SHEET}" tidak ditemukan. Jalankan Buat rekap terlebih dahulu.`);
    return;
  }

  let sheet = ss.getSheetByName(CONFIG.SIAKAD_SHEET);
  siadoDiKanan_(ss);
  if (!sheet || sheet.getLastRow() === 0) {
    if (!sheet) {
      sheet = ss.insertSheet(CONFIG.SIAKAD_SHEET, ss.getNumSheets());
      sheet.setTabColor("#1A73E8");
      // Format teks: NIM panjang dan kode tidak diubah oleh spreadsheet saat ditempel
      sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).setNumberFormat("@");
    }
    ss.setActiveSheet(sheet);
    ui.alert(
      "Sheet SIADO Siap",
      "Buka file xlsx dari SIADO, pilih semua isinya (Ctrl+A) lalu salin (Ctrl+C). "
        + `Tempel ke sheet "${CONFIG.SIAKAD_SHEET}" mulai sel A1 dengan Ctrl+Shift+V (tempel nilai saja).\n\n`
        + 'Setelah itu jalankan lagi menu "Isi nilai ke format SIADO".',
      ui.ButtonSet.OK
    );
    return;
  }

  const html = HtmlService.createHtmlOutputFromFile("DialogSiakad")
    .setWidth(600)
    .setHeight(640);
  ui.showModalDialog(html, "Isi Nilai ke Format SIADO");
}

// NIM di file SIADO yang tidak terdaftar tetap dikenali sebagai baris mahasiswa bila bentuknya
// seperti NIM (huruf/angka tanpa spasi, minimal 6 karakter, ada angkanya)
function miripNIM_(nim) {
  return /^[0-9A-Z]{6,}$/.test(nim) && /\d{4,}/.test(nim);
}

function analisaSiakad_(ss) {
  const sheet = ss.getSheetByName(CONFIG.SIAKAD_SHEET);
  if (!sheet || sheet.getLastRow() === 0) throw new Error(`Sheet "${CONFIG.SIAKAD_SHEET}" kosong.`);

  const data = sheet.getDataRange();
  const values = data.getValues();
  const tampil = data.getDisplayValues();
  const numCols = values[0].length;

  const mahasiswa = getDaftarMahasiswa(ss);
  const indexNIM = new Map();
  mahasiswa.forEach((m, i) => { if (m.nim) indexNIM.set(m.nim, i); });

  // Kolom NIM: kolom yang paling banyak berisi NIM terdaftar
  let nimCol = -1;
  let terbanyak = 0;
  for (let c = 0; c < numCols; c++) {
    const n = values.filter(r => indexNIM.has(normalisasiNIM(r[c]))).length;
    if (n > terbanyak) {
      terbanyak = n;
      nimCol = c;
    }
  }
  if (nimCol < 0) {
    throw new Error(`Tidak ada NIM di sheet "${CONFIG.SIAKAD_SHEET}" yang terdaftar di sheet ${CONFIG.MAHASISWA_SHEET}.`);
  }

  const baris = [];
  const tidakTerdaftar = [];
  values.forEach((r, i) => {
    const nim = normalisasiNIM(r[nimCol]);
    if (indexNIM.has(nim)) baris.push({ row: i, idx: indexNIM.get(nim) });
    else if (miripNIM_(nim)) tidakTerdaftar.push({ baris: i + 1, nim: tampil[i][nimCol] });
  });

  // Baris judul: baris terisi terdekat di atas baris mahasiswa pertama
  const pertama = Math.min(...baris.map(b => b.row), ...tidakTerdaftar.map(t => t.baris - 1));
  let headerRow = -1;
  for (let i = pertama - 1; i >= 0; i--) {
    if (tampil[i].filter(v => String(v).trim() !== "").length >= 2) {
      headerRow = i;
      break;
    }
  }

  const barisData = [...baris.map(b => b.row), ...tidakTerdaftar.map(t => t.baris - 1)];
  const kolom = Array.from({ length: numCols }, (_, c) => {
    const isi = barisData.map(r => tampil[r][c]).filter(v => String(v).trim() !== "");
    return {
      index: c,
      huruf: columnToLetter(c + 1),
      judul: headerRow >= 0 ? String(tampil[headerRow][c]).trim() : "",
      contoh: isi.slice(0, 3),
      terisi: isi.length,
    };
  });

  const adaDiSiakad = new Set(baris.map(b => b.idx));
  const tidakAdaDiSiakad = mahasiswa
    .map((m, i) => ({ nim: m.nim, nama: m.nama, i }))
    .filter(m => m.nim && !adaDiSiakad.has(m.i))
    .map(m => ({ nim: m.nim, nama: m.nama }));

  const nimGanda = baris.length - adaDiSiakad.size;

  return { sheet, nimCol, headerRow, baris, tidakTerdaftar, tidakAdaDiSiakad, nimGanda, kolom };
}

// Kolom Rekap yang bisa dipakai: komponen, Nilai Akhir, Nilai Huruf (id = indeks kolom Rekap)
function sumberRekap_(ss) {
  const rekap = ss.getSheetByName(CONFIG.SUMMARY_SHEET);
  if (!rekap) throw new Error(`Sheet "${CONFIG.SUMMARY_SHEET}" tidak ditemukan. Jalankan Buat rekap terlebih dahulu.`);
  const header = rekap.getRange(1, 1, 1, rekap.getLastColumn()).getValues()[0].map(h => String(h));
  const semua = header.map((label, id) => ({ id, label })).slice(3).filter(s => s.label !== "" && s.label !== JUDUL_COLOR_SCALE);
  const utama = semua.filter(s => s.label === LABEL_NILAI_AKHIR || s.label === LABEL_NILAI_HURUF);
  return [...utama, ...semua.filter(s => !utama.includes(s))];
}

// Rekap menyalin NIM saat dibuat; bila daftar mahasiswa berubah sesudahnya, baris Rekap
// tidak lagi sejajar dengan sheet Mahasiswa dan harus diperbarui dulu.
function rekapSesuai_(ss) {
  const rekap = ss.getSheetByName(CONFIG.SUMMARY_SHEET);
  const mahasiswa = getDaftarMahasiswa(ss);
  if (!mahasiswa.length || rekap.getLastRow() < mahasiswa.length + 1) return false;
  const nimRekap = rekap.getRange(2, 2, mahasiswa.length, 1).getValues().map(r => normalisasiNIM(r[0]));
  return mahasiswa.every((m, i) => m.nim === nimRekap[i]);
}

function normalisasiJudul_(s) {
  return String(s).toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
}

// Judul kolom yang jelas bukan tempat nilai
const JUDUL_BUKAN_NILAI_ = /^(no|nomor|nim|nama|nama mahasiswa|kelas|prodi|program studi|angkatan|jurusan|keterangan|ket|status|email|jenis kelamin|jk|l p)$/;

const ALIAS_NILAI_AKHIR_ = ["na", "n a", "nilai angka", "angka", "nilai akhir", "akhir", "nilai total", "total",
  "total nilai", "nilai", "nilai final", "final", "score", "skor", "skor akhir", "nilai numerik", "nilai mutu angka", "nma"];
const ALIAS_NILAI_HURUF_ = ["nh", "n h", "nilai huruf", "huruf", "grade", "huruf mutu", "nilai mutu", "mutu", "hm",
  "nilai mutu huruf", "nmh", "indeks", "index", "indeks nilai", "nilai indeks"];

// Skor kecocokan judul kolom SIADO dengan satu kolom Rekap (0 = tidak cocok)
function skorKecocokan_(judul, label) {
  const j = normalisasiJudul_(judul);
  const l = normalisasiJudul_(label);
  if (!j || !l || JUDUL_BUKAN_NILAI_.test(j)) return 0;
  if (j === l) return 100;
  const alias = label === LABEL_NILAI_AKHIR ? ALIAS_NILAI_AKHIR_ : label === LABEL_NILAI_HURUF ? ALIAS_NILAI_HURUF_ : [];
  if (alias.includes(j)) return 90;
  const kata = ` ${j} `;
  if (label === LABEL_NILAI_HURUF && /\b(huruf|grade|mutu)\b/.test(j)) return 70;
  if (label === LABEL_NILAI_AKHIR && /\b(akhir|angka|total|final)\b/.test(j) && !/\b(huruf|grade|mutu)\b/.test(j)) return 65;
  // Judul memuat nama komponen sebagai kata utuh, mis. "Nilai UTS" ↔ "UTS"
  if (kata.includes(` ${l} `)) return 50 + Math.min(l.length, 20);
  return 0;
}

// Pasangkan kolom SIADO dengan kolom Rekap; tiap kolom Rekap dipakai sekali, kecocokan tertinggi didahulukan
function tebakPemetaanSiakad_(kolom, nimCol, sumber) {
  const calon = [];
  kolom.forEach(k => {
    if (k.index === nimCol) return;
    sumber.forEach(s => {
      const skor = skorKecocokan_(k.judul, s.label);
      if (skor > 0) calon.push({ kolom: k.index, sumber: s.id, skor });
    });
  });
  calon.sort((a, b) => b.skor - a.skor || a.kolom - b.kolom);
  const tebakan = {};
  const terpakai = new Set();
  calon.forEach(c => {
    if (tebakan[c.kolom] !== undefined || terpakai.has(c.sumber)) return;
    tebakan[c.kolom] = c.sumber;
    terpakai.add(c.sumber);
  });
  return tebakan;
}

// Dipanggil DialogSiakad saat dibuka
function getSiakadInfo() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sumber = sumberRekap_(ss);
  const a = analisaSiakad_(ss);

  const tebakan = tebakPemetaanSiakad_(a.kolom, a.nimCol, sumber);

  const peringatan = [];
  const rekapSesuai = rekapSesuai_(ss);
  if (!rekapSesuai) {
    peringatan.push(`Daftar mahasiswa sudah berubah sejak Rekap dibuat. Jalankan Rekap → Perbarui rekap dulu.`);
  }
  const weights = ss.getSheetByName(CONFIG.WEIGHTS_SHEET);
  if (weights && weights.getLastRow() >= 2) {
    const total = weights.getRange(weights.getLastRow(), 3).getValue();
    if (typeof total === "number" && Math.round(total * 100) / 100 !== 100) {
      peringatan.push(`Total bobot di sheet ${CONFIG.WEIGHTS_SHEET} ${total}%, belum 100%.`);
    }
  }

  return {
    nimCol: a.nimCol,
    nimHuruf: columnToLetter(a.nimCol + 1),
    barisJudul: a.headerRow + 1,
    cocok: a.baris.length,
    nimGanda: a.nimGanda,
    kolom: a.kolom,
    sumber,
    tebakan,
    tidakTerdaftar: a.tidakTerdaftar,
    tidakAdaDiSiakad: a.tidakAdaDiSiakad,
    rekapSesuai,
    peringatan,
    adaBonus: sumber.some(s => s.label === JUDUL_BONUS_REKAP),
    komponenBerbobot: (() => {
      const { komponen } = komponenRekap_(ss, sumber);
      return Object.keys(komponen).filter(id => komponen[id] > 0).map(Number);
    })(),
  };
}

function formatDesimal_(desimal) {
  if (desimal < 0) return "0.##";
  if (desimal === 0) return "0";
  return "0." + "0".repeat(desimal);
}

// opts: { peta: [{ kolom, sumber }], desimal: -1 (apa adanya) | 0 | 1 | 2, timpa }
function isiSiakad(opts) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sumber = sumberRekap_(ss);
  const a = analisaSiakad_(ss);

  if (!rekapSesuai_(ss)) {
    throw new Error("Daftar mahasiswa sudah berubah sejak Rekap dibuat. Jalankan Rekap → Perbarui rekap dulu.");
  }

  const peta = (opts.peta || [])
    .map(p => ({ kolom: Number(p.kolom), sumber: sumber.find(s => s.id === Number(p.sumber)) }))
    .filter(p => p.sumber && p.kolom !== a.nimCol && p.kolom >= 0 && p.kolom < a.kolom.length);
  if (!peta.length) throw new Error("Pilih minimal satu kolom yang diisi.");

  const desimal = [-1, 0, 1, 2].includes(Number(opts.desimal)) ? Number(opts.desimal) : -1;
  const bulat = v => {
    if (typeof v !== "number" || desimal < 0) return v;
    const f = Math.pow(10, desimal);
    return Math.round(v * f) / f;
  };

  const count = getDaftarMahasiswa(ss).length;
  const rekap = ss.getSheetByName(CONFIG.SUMMARY_SHEET);
  const nilaiRekap = rekap.getRange(2, 1, count, rekap.getLastColumn()).getValues();

  const bonus = opts.bonusKeKomponen ? sebarBonusKeKomponen_(ss, sumber, peta, nilaiRekap, a.baris) : null;
  const nilaiDari = (idx, id) => (bonus && bonus.nilai[idx] && bonus.nilai[idx][id] !== undefined)
    ? bonus.nilai[idx][id] : nilaiRekap[idx][id];

  const awal = Math.min(...a.baris.map(b => b.row));
  const akhir = Math.max(...a.baris.map(b => b.row));
  const tinggi = akhir - awal + 1;

  const hasil = peta.map(p => {
    const range = a.sheet.getRange(awal + 1, p.kolom + 1, tinggi, 1);
    const lama = range.getValues();
    const baru = lama.map(r => [r[0]]);
    let ditulis = 0;
    let dilewati = 0;

    a.baris.forEach(b => {
      const i = b.row - awal;
      if (!opts.timpa && lama[i][0] !== "") {
        dilewati++;
        return;
      }
      baru[i][0] = bulat(nilaiDari(b.idx, p.sumber.id));
      ditulis++;
    });

    range.setNumberFormat(p.sumber.label === LABEL_NILAI_HURUF ? "@" : formatDesimal_(desimal));
    range.setValues(baru);
    return { kolom: columnToLetter(p.kolom + 1), judul: a.kolom[p.kolom].judul, sumber: p.sumber.label, ditulis, dilewati };
  });

  ss.setActiveSheet(a.sheet);
  a.sheet.setActiveRange(a.sheet.getRange(awal + 1, peta[0].kolom + 1, tinggi, 1));

  return {
    hasil,
    barisAwal: awal + 1,
    barisAkhir: akhir + 1,
    tidakTerdaftar: a.tidakTerdaftar.length,
    tidakAdaDiSiakad: a.tidakAdaDiSiakad.length,
    bonus: bonus ? { komponen: bonus.komponen, mahasiswa: bonus.mahasiswa, tersisa: bonus.tersisa } : null,
  };
}

// Kolom Rekap yang merupakan komponen penilaian (id = indeks kolom Rekap) beserta bobotnya
function komponenRekap_(ss, sumber) {
  const idBonus = (sumber.find(s => s.label === JUDUL_BONUS_REKAP) || {}).id;
  const idAkhir = sumber.find(s => s.label === LABEL_NILAI_AKHIR).id;
  const akhirKomponen = idBonus !== undefined ? idBonus : idAkhir;
  const weights = ss.getSheetByName(CONFIG.WEIGHTS_SHEET);
  const n = akhirKomponen - 3;
  const bobot = weights && n > 0 ? weights.getRange(2, 3, n, 1).getValues().map(r => Number(r[0]) || 0) : [];
  const komponen = {};
  sumber.forEach(s => {
    if (s.id >= 3 && s.id < akhirKomponen) komponen[s.id] = bobot[s.id - 3] || 0;
  });
  return { idBonus, komponen };
}

// SIADO menghitung nilai akhirnya sendiri dari komponen (tanpa keaktifan). Agar bonus tetap terhitung,
// bonus tiap mahasiswa disebar ke komponen yang diisi: tiap komponen dinaikkan sama rata d poin sehingga
// Σ bobot × d = bonus. Komponen yang mentok di 100 dikunci dan sisanya dibagi ke komponen lain.
function sebarBonusKeKomponen_(ss, sumber, peta, nilaiRekap, baris) {
  const { idBonus, komponen } = komponenRekap_(ss, sumber);
  if (idBonus === undefined) return null;
  const ids = [...new Set(peta.map(p => p.sumber.id))].filter(id => komponen[id] > 0);
  if (!ids.length) return null;

  const nilai = {};
  let mahasiswa = 0;
  let tersisa = 0;
  baris.forEach(b => {
    const r = nilaiRekap[b.idx];
    let sisa = Number(r[idBonus]) || 0;
    if (sisa <= 0) return;
    const v = {};
    ids.forEach(id => { v[id] = Number(r[id]) || 0; });
    // nilai 0 = tidak ikut ujian, tidak menerima bonus
    let terbuka = ids.filter(id => v[id] > 0 && v[id] < 100);
    while (sisa > 1e-9 && terbuka.length) {
      const totalBobot = terbuka.reduce((t, id) => t + komponen[id], 0);
      const d = sisa * 100 / totalBobot;
      const mentok = terbuka.filter(id => v[id] + d >= 100);
      if (!mentok.length) {
        terbuka.forEach(id => { v[id] += d; });
        sisa = 0;
        break;
      }
      mentok.forEach(id => {
        sisa -= (100 - v[id]) * komponen[id] / 100;
        v[id] = 100;
      });
      terbuka = terbuka.filter(id => v[id] < 100);
    }
    nilai[b.idx] = v;
    mahasiswa++;
    if (sisa > 1e-6) tersisa++;
  });

  return { nilai, mahasiswa, tersisa, komponen: ids.map(id => sumber.find(s => s.id === id).label) };
}

function hapusSheetSiakad() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SIAKAD_SHEET);
  if (sheet) ss.deleteSheet(sheet);
}

// ===================== Periksa data =====================

function ringkasBaris(rows, maks) {
  const batas = maks || 10;
  return rows.length <= batas
    ? rows.join(", ")
    : `${rows.slice(0, batas).join(", ")} (dan ${rows.length - batas} lainnya)`;
}

function periksaData() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mahasiswaSheet = ss.getSheetByName(CONFIG.MAHASISWA_SHEET);

  if (!mahasiswaSheet || mahasiswaSheet.getLastRow() - 1 <= 0) {
    ui.alert(`Sheet "${CONFIG.MAHASISWA_SHEET}" belum ada atau masih kosong.`);
    return;
  }

  const count = mahasiswaSheet.getLastRow() - 1;
  const masalah = [];

  // Mahasiswa
  const mhs = mahasiswaSheet.getRange(2, 2, count, 2).getValues();
  const nimKosong = [];
  const namaKosong = [];
  const posisiNIM = new Map();
  mhs.forEach(([nim, nama], i) => {
    const baris = i + 2;
    const n = normalisasiNIM(nim);
    if (!n) nimKosong.push(baris);
    else {
      if (!posisiNIM.has(n)) posisiNIM.set(n, []);
      posisiNIM.get(n).push(baris);
    }
    if (n && String(nama).trim() === "") namaKosong.push(baris);
  });
  const nimGanda = [...posisiNIM.entries()].filter(([, b]) => b.length > 1);

  if (nimKosong.length) masalah.push(`Mahasiswa: NIM kosong di baris ${ringkasBaris(nimKosong)}`);
  if (namaKosong.length) masalah.push(`Mahasiswa: nama kosong di baris ${ringkasBaris(namaKosong)}`);
  nimGanda.forEach(([nim, b]) => masalah.push(`Mahasiswa: NIM ${nim} ganda di baris ${b.join(", ")}`));

  // Komponen nilai
  getExamSheets(ss).forEach(exam => {
    const sheet = ss.getSheetByName(exam.sheetName);
    const rem = infoRemedial_(sheet);
    const lastCol = rem ? rem.asalCol : sheet.getLastColumn();

    if (sheet.getLastRow() - 1 < count) {
      masalah.push(`${exam.sheetName}: jumlah baris lebih sedikit dari jumlah mahasiswa (${count})`);
      return;
    }

    if (rem) {
      applyInvalidScoreRule(sheet, sheet.getRange(2, rem.remCol, count, 1));
      const salah = [];
      sheet.getRange(2, rem.remCol, count, 1).getValues().forEach(([v], i) => {
        if (v !== "" && (typeof v !== "number" || v < 0 || v > 100)) salah.push(i + 2);
      });
      if (salah.length) masalah.push(`${exam.sheetName}${PEMISAH_SUB}${JUDUL_REMEDIAL}: nilai tidak valid di baris ${ringkasBaris(salah)}`);
    }

    if (infoPengumpulan_(sheet)) return;

    if (exam.sheetName.endsWith(CONFIG.ANSWER_SUFFIX)) {
      // Kolom D = kode soal, E..(lastCol-1) = jawaban
      const data = sheet.getRange(2, 4, count, lastCol - 4).getValues();
      const tanpaKode = [];
      const belumDijawab = [];
      data.forEach((r, i) => {
        const kode = r[0];
        const adaJawaban = r.slice(1).some(v => v !== "");
        if (kode === "" && adaJawaban) tanpaKode.push(i + 2);
        if (kode !== "" && !adaJawaban) belumDijawab.push(i + 2);
      });
      if (tanpaKode.length) masalah.push(`${exam.sheetName}: ada jawaban tapi kode soal kosong di baris ${ringkasBaris(tanpaKode)}`);
      if (belumDijawab.length) masalah.push(`${exam.sheetName}: kode soal terisi tapi jawaban kosong di baris ${ringkasBaris(belumDijawab)}`);

      const kunciName = exam.label + CONFIG.KEY_SUFFIX;
      const kunci = ss.getSheetByName(kunciName);
      if (!kunci) {
        masalah.push(`${exam.sheetName}: sheet "${kunciName}" tidak ditemukan`);
      } else if (kunci.getLastRow() >= 2 && kunci.getLastColumn() >= 2) {
        kunci.getRange(2, 1, kunci.getLastRow() - 1, kunci.getLastColumn()).getValues()
          .forEach(r => {
            const kosong = r.slice(1).filter(v => v === "").length;
            if (r[0] !== "" && kosong > 0) masalah.push(`${kunciName}: kode ${r[0]} punya ${kosong} kunci jawaban kosong`);
          });
      }
    } else {
      // Sheet bersubkomponen: yang diperiksa isian tiap subkomponen, bukan kolom Nilai (rumus)
      const struktur = strukturSheetNilai_(sheet);
      const kolom = struktur.sub.length
        ? struktur.sub.map(s => ({ col: s.col, judul: exam.sheetName + PEMISAH_SUB + s.nama }))
        : [{ col: lastCol, judul: exam.sheetName }];

      applyInvalidScoreRule(sheet, struktur.sub.length
        ? sheet.getRange(2, KOLOM_SUB_PERTAMA, count, struktur.sub.length + 1)
        : sheet.getRange(2, lastCol, count, 1));

      kolom.forEach(k => {
        const bukanAngka = [];
        const luarRentang = [];
        const kosong = [];
        sheet.getRange(2, k.col, count, 1).getValues().forEach(([v], i) => {
          if (v === "") kosong.push(i + 2);
          else if (typeof v !== "number") bukanAngka.push(i + 2);
          else if (v < 0 || v > 100) luarRentang.push(i + 2);
        });
        if (bukanAngka.length) masalah.push(`${k.judul}: nilai bukan angka di baris ${ringkasBaris(bukanAngka)}`);
        if (luarRentang.length) masalah.push(`${k.judul}: nilai di luar 0–100 di baris ${ringkasBaris(luarRentang)}`);
        if (kosong.length) masalah.push(`${k.judul}: ${kosong.length} nilai belum diisi (baris ${ringkasBaris(kosong, 5)})`);
      });
    }
  });

  const keaktifan = sheetKeaktifan_(ss);
  if (keaktifan) {
    const nama = keaktifan.getName();
    if (keaktifan.getLastRow() - 1 < count) {
      masalah.push(`${nama}: jumlah baris lebih sedikit dari jumlah mahasiswa (${count})`);
    } else {
      const salah = [];
      keaktifan.getRange(2, KEAKTIFAN_COL, count, 1).getValues().forEach(([v], i) => {
        if (v !== "" && (typeof v !== "number" || v < 0)) salah.push(i + 2);
      });
      if (salah.length) masalah.push(`${nama}: jumlah keaktifan bukan angka ≥ 0 di baris ${ringkasBaris(salah)}`);
    }
  }

  if (masalah.length === 0) {
    ui.alert("Periksa Data", "Tidak ditemukan masalah.", ui.ButtonSet.OK);
    return;
  }

  const MAKS = 40;
  const teks = masalah.slice(0, MAKS).map(m => `• ${m}`).join("\n")
    + (masalah.length > MAKS ? `\n\n…dan ${masalah.length - MAKS} temuan lainnya.` : "");
  ui.alert(`Periksa Data: ${masalah.length} temuan`, teks, ui.ButtonSet.OK);
}

// ===================== Salin struktur ke kelas baru =====================

function showSalinKelas() {
  const html = HtmlService.createHtmlOutputFromFile("DialogSalin")
    .setWidth(420)
    .setHeight(430);
  SpreadsheetApp.getUi().showModalDialog(html, "Salin Struktur ke Kelas Baru");
}

function getSalinInfo() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mahasiswaSheet = ss.getSheetByName(CONFIG.MAHASISWA_SHEET);
  return {
    namaDefault: `${ss.getName()} (salinan)`,
    jumlahMahasiswa: mahasiswaSheet ? Math.max(0, mahasiswaSheet.getLastRow() - 1) : 0,
    adaKunci: ss.getSheets().some(s => s.getName().endsWith(CONFIG.KEY_SUFFIX)),
    adaBobot: !!ss.getSheetByName(CONFIG.WEIGHTS_SHEET)
  };
}

// opts: { nama, jumlahMahasiswa, pertahankanMahasiswa, pertahankanKunci }
function salinKeKelasBaru(opts) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const nama = String(opts.nama || "").trim();
  if (!nama) throw new Error("Nama spreadsheet baru tidak boleh kosong.");

  const jumlahBaru = Number(opts.jumlahMahasiswa);
  if (!opts.pertahankanMahasiswa && (!Number.isInteger(jumlahBaru) || jumlahBaru < 1 || jumlahBaru > 1000)) {
    throw new Error("Jumlah mahasiswa harus angka bulat 1–1000.");
  }

  const file = DriveApp.getFileById(ss.getId());
  const parents = file.getParents();
  const folder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const salinan = file.makeCopy(nama, folder);
  const baru = SpreadsheetApp.openById(salinan.getId());
  lepasKunci_(baru);

  // Rekap & Distribusi berisi data kelas lama; dibuat ulang lewat "Perbarui rekap".
  // Bobot dan Nilai (batas nilai huruf) dipertahankan.
  [CONFIG.SUMMARY_SHEET, CONFIG.DISTRIBUTION_SHEET, CONFIG.IMPORT_SHEET, CONFIG.SIAKAD_SHEET].forEach(n => {
    const s = baru.getSheetByName(n);
    if (s && baru.getNumSheets() > 1) baru.deleteSheet(s);
  });

  // Kosongkan isian nilai
  getExamSheets(baru).forEach(exam => {
    const sheet = baru.getSheetByName(exam.sheetName);
    const lastRow = sheet.getLastRow();
    const rem = infoRemedial_(sheet);
    const lastCol = rem ? rem.asalCol : sheet.getLastColumn();
    if (lastRow < 2) return;
    if (rem) sheet.getRange(2, rem.remCol, lastRow - 1, 1).clearContent();
    const kumpul = infoPengumpulan_(sheet);
    if (kumpul) {
      if (kumpul.tugasCols.length) sheet.getRange(2, KOLOM_SUB_PERTAMA, lastRow - 1, kumpul.tugasCols.length).uncheck();
    } else if (exam.sheetName.endsWith(CONFIG.ANSWER_SUFFIX)) {
      if (lastCol > 4) sheet.getRange(2, 4, lastRow - 1, lastCol - 4).clearContent();
    } else {
      // Sheet bersubkomponen: kosongkan isian subkomponen, rumus Nilai dipertahankan
      const sub = strukturSheetNilai_(sheet).sub.length;
      if (sub) sheet.getRange(2, KOLOM_SUB_PERTAMA, lastRow - 1, sub).clearContent();
      else sheet.getRange(2, lastCol, lastRow - 1, 1).clearContent();
    }
  });

  const keaktifan = sheetKeaktifan_(baru);
  if (keaktifan && keaktifan.getLastRow() >= 2) {
    keaktifan.getRange(2, KEAKTIFAN_COL, keaktifan.getLastRow() - 1, 1).setValue(0);
  }

  if (!opts.pertahankanKunci) {
    baru.getSheets()
      .filter(s => s.getName().endsWith(CONFIG.KEY_SUFFIX))
      .forEach(s => {
        if (s.getLastRow() >= 2 && s.getLastColumn() >= 2) {
          s.getRange(2, 2, s.getLastRow() - 1, s.getLastColumn() - 1).clearContent();
        }
      });
  }

  const mahasiswaSheet = baru.getSheetByName(CONFIG.MAHASISWA_SHEET);
  if (mahasiswaSheet && !opts.pertahankanMahasiswa) {
    const jumlahLama = mahasiswaSheet.getLastRow() - 1;
    if (jumlahLama > 0) mahasiswaSheet.getRange(2, 2, jumlahLama, 2).clearContent();

    if (jumlahBaru > jumlahLama) tambahBarisMahasiswa(baru, jumlahBaru - jumlahLama);
    else if (jumlahBaru < jumlahLama) kurangiBarisMahasiswa(baru, jumlahLama - jumlahBaru);
  }

  return { nama, url: baru.getUrl() };
}

// ===================== Kunci nilai =====================
// Setelah nilai final, semua sheet diproteksi agar tidak berubah tanpa sengaja. Proteksi
// buatan fitur ini dikenali dari deskripsinya; proteksi buatan sendiri tidak disentuh.
// Mode biasa: siapa pun (termasuk pemilik) mendapat peringatan saat mengedit. Mode ketat:
// editor lain tidak bisa mengedit sama sekali (pemilik dan Anda tetap bisa, tanpa peringatan).
// Selama terkunci, menu yang mengubah data ditolak sampai kunci dibuka.

const DESKRIPSI_KUNCI = "Nilai dikunci (menu Nilai › Kunci nilai)";
const SHEET_BEBAS_KUNCI = [CONFIG.IMPORT_SHEET, CONFIG.SIAKAD_SHEET];
const MENU_SAAT_TERKUNCI = [
  "showPanduan", "infoVersi", "exportPDF", "periksaData", "showIsiSiakad", "showSalinKelas",
  "kunciNilai", "bukaKunciNilai",
];

// Satu sheet hanya bisa punya satu proteksi sheet, dan sheet.protect() mengembalikan proteksi
// yang sudah ada (mis. "Sheet sistem" yang mode peringatan). Deskripsi semulanya disimpan di
// belakang deskripsi kunci agar bisa dipulihkan saat kunci dibuka.
const PENANDA_SEMULA = " [semula: ";

function deskripsiSemula_(desc) {
  if (desc === DESKRIPSI_KUNCI) return null;
  const awal = DESKRIPSI_KUNCI + PENANDA_SEMULA;
  return desc.startsWith(awal) && desc.endsWith("]") ? desc.slice(awal.length, -1) : undefined;
}

function proteksiKunci_(ss) {
  const hasil = [];
  ss.getSheets().forEach(sheet => {
    sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET)
      .filter(p => deskripsiSemula_(p.getDescription() || "") !== undefined)
      .forEach(p => hasil.push(p));
  });
  return hasil;
}

function nilaiTerkunci_(ss) {
  return proteksiKunci_(ss).length > 0;
}

function lepasKunci_(ss) {
  let dilepas = 0;
  let gagal = 0;
  proteksiKunci_(ss).forEach(p => {
    if (!p.canEdit()) { gagal++; return; }
    const semula = deskripsiSemula_(p.getDescription() || "");
    if (semula === null) p.remove();
    else p.setDescription(semula).setWarningOnly(true);
    dilepas++;
  });
  return { dilepas, gagal };
}

function tolakSaatTerkunci_(nama) {
  if (MENU_SAAT_TERKUNCI.includes(nama)) return false;
  if (!nilaiTerkunci_(SpreadsheetApp.getActiveSpreadsheet())) return false;
  const ui = SpreadsheetApp.getUi();
  ui.alert(
    "Nilai Terkunci",
    "Nilai sedang dikunci, jadi menu ini tidak bisa dipakai.\n\n"
      + "Buka kunci dulu lewat menu Nilai › Buka kunci nilai, lalu kunci lagi setelah selesai.",
    ui.ButtonSet.OK
  );
  return true;
}

function kunciNilai() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (nilaiTerkunci_(ss)) {
    ui.alert("Kunci Nilai", "Nilai sudah dikunci. Pakai \"Buka kunci nilai\" untuk membukanya.", ui.ButtonSet.OK);
    return;
  }

  // Email pengguna butuh izin userinfo.email yang tidak diminta skrip penghubung, jadi bisa
  // kosong. Pemilik dan pengguna saat ini memang tidak bisa dihapus dari editor proteksi.
  let saya = "";
  try { saya = Session.getEffectiveUser().getEmail(); } catch (e) { /* tanpa izin email */ }
  const adaEditorLain = ss.getEditors().length > 1;

  const umum = "Semua sheet akan dikunci (kecuali sheet Impor dan SIADO). Selama terkunci, "
    + "menu yang mengubah data tidak bisa dipakai. Export PDF, Periksa data, dan Isi nilai ke "
    + "format SIADO tetap bisa.";

  let ketat = false;
  if (adaEditorLain) {
    const r = ui.alert(
      "Kunci Nilai",
      `${umum}\n\nSpreadsheet ini bisa diedit orang lain. Cegah editor lain mengubah nilai sama sekali?\n\n`
        + "• Ya: editor lain tidak bisa mengedit. Anda tetap bisa mengedit tanpa peringatan.\n"
        + "• Tidak: semua orang, termasuk Anda, hanya mendapat peringatan saat mengedit.",
      ui.ButtonSet.YES_NO_CANCEL
    );
    if (r === ui.Button.CANCEL || r === ui.Button.CLOSE) return;
    ketat = r === ui.Button.YES;
  } else {
    const r = ui.alert(
      "Kunci Nilai",
      `${umum}\n\nSetiap kali ada yang mencoba mengedit sheet, Google Sheets akan menampilkan peringatan dulu.\n\nKunci sekarang?`,
      ui.ButtonSet.OK_CANCEL
    );
    if (r !== ui.Button.OK) return;
  }

  let jumlah = 0;
  ss.getSheets()
    .filter(s => !SHEET_BEBAS_KUNCI.includes(s.getName()))
    .forEach(sheet => {
      const lama = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0];
      // Proteksi ketat buatan sendiri dibiarkan apa adanya: sheet itu memang sudah terlindungi.
      if (lama && !lama.isWarningOnly()) return;
      const p = lama || sheet.protect();
      p.setDescription(lama ? DESKRIPSI_KUNCI + PENANDA_SEMULA + (lama.getDescription() || "") + "]" : DESKRIPSI_KUNCI);
      if (ketat) {
        p.setWarningOnly(false);
        if (saya) p.addEditor(saya);
        p.removeEditors(p.getEditors());
        if (p.canDomainEdit()) p.setDomainEdit(false);
      } else {
        p.setWarningOnly(true);
      }
      jumlah++;
    });

  ss.toast(
    ketat ? "Editor lain tidak bisa mengubah nilai." : "Mengedit sheet akan memunculkan peringatan.",
    `${jumlah} sheet dikunci`,
    6
  );
}

function bukaKunciNilai() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (!nilaiTerkunci_(ss)) {
    ui.alert("Buka Kunci Nilai", "Nilai tidak sedang dikunci.", ui.ButtonSet.OK);
    return;
  }

  const r = ui.alert("Buka Kunci Nilai", "Buka kunci semua sheet sehingga nilai bisa diubah lagi?", ui.ButtonSet.OK_CANCEL);
  if (r !== ui.Button.OK) return;

  const { dilepas, gagal } = lepasKunci_(ss);
  if (gagal) {
    ui.alert(
      "Buka Kunci Nilai",
      `${dilepas} sheet dibuka, tetapi ${gagal} sheet tidak bisa dibuka karena Anda tidak punya izin `
        + "mengubah proteksinya. Minta pemilik spreadsheet untuk membukanya.",
      ui.ButtonSet.OK
    );
    return;
  }
  ss.toast("Nilai bisa diubah lagi.", `${dilepas} sheet dibuka`, 5);
}

// ===================== Versi & tabel dispatch =====================

// Tanggal perubahan terakhir, format v<yy>.<mm>.<dd>.
const VERSION = "v26.12.23";

function infoVersi() {
  const ui = SpreadsheetApp.getUi();
  ui.alert(
    "Versi",
    `Versi skrip: ${VERSION}\n\nSkrip dijalankan dari library, jadi selalu memakai versi terbaru. `
      + "Muat ulang halaman (F5) bila menu belum berubah.",
    ui.ButtonSet.OK
  );
}

// Diisi di sini (bukan di atas) agar semua fungsi sudah terdefinisi saat objek dibuat.
const MENU_FN_ = {
  buatSheetMahasiswa, tambahMahasiswa, buatScoreSheet, buatTestSheet, showImporNilai,
  showHapusSheetUjian, showRenameSheetUjian, buatSummary, perbaruiRekap, exportPDF,
  resetRekap, resetSemua, periksaData, showSalinKelas, showPanduan, infoVersi,
  tambahSubkomponen, showRemedial, showIsiSiakad, buatSheetPengumpulan, centangSemua,
  kosongkanCentang, aturNilaiPengumpulan, tambahTugasPengumpulan, kunciNilai, bukaKunciNilai,
  aturKeaktifan,
};

const RPC_FN_ = {
  getStatus, getExamSheetNames, hapusSheetUjian, renameSheetUjian,
  getRekapCandidates, buatSummaryDariPilihan,
  getImporInfo, previewImpor, jalankanImpor, hapusSheetImpor,
  getSalinInfo, salinKeKelasBaru,
  getRemedialInfo, simpanRemedial, hapusRemedial,
  getSiakadInfo, isiSiakad, hapusSheetSiakad,
  buatPengumpulanDariDialog, simpanNilaiPengumpulan,
  buatMahasiswaDariDialog, tambahMahasiswaDariDialog, simpanKeaktifanDariDialog, buatUjianPGDariDialog,
};
