function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const menu = ui.createMenu("Nilai");

  menu.addSubMenu(
    ui.createMenu("Mahasiswa")
      .addItem("Buat daftar mahasiswa", "buatSheetMahasiswa")
      .addItem("Tambah mahasiswa", "tambahMahasiswa")
  );

  menu.addSubMenu(
    ui.createMenu("Komponen nilai")
      .addItem("Buat sheet nilai", "buatScoreSheet")
      .addItem("Buat ujian pilihan ganda", "buatTestSheet")
      .addItem("Impor nilai dari Excel", "showImporNilai")
      .addSeparator()
      .addItem("Hapus komponen nilai", "showHapusSheetUjian")
      .addItem("Ganti nama komponen nilai", "showRenameSheetUjian")
  );

  menu.addSubMenu(
    ui.createMenu("Rekap")
      .addItem("Buat rekap", "buatSummary")
      .addItem("Perbarui rekap", "perbaruiRekap")
      .addItem("Export PDF", "exportPDF")
  );

  menu.addSubMenu(
    ui.createMenu("Reset")
      .addItem("Hapus rekap", "resetRekap")
      .addItem("Hapus semua sheet", "resetSemua")
  );

  menu.addSeparator();
  menu.addItem("Periksa data", "periksaData");
  menu.addItem("Salin struktur ke kelas baru", "showSalinKelas");

  menu.addSeparator();
  menu.addItem("Panduan", "showPanduan");
  menu.addItem("Perbarui skrip dari GitHub", "perbaruiDariGithub");

  menu.addSeparator();
  menu.addItem(VERSION, "infoVersi");

  menu.addToUi();

  showPanduan();
}

function showPanduan() {
  const html = HtmlService.createHtmlOutputFromFile("Panduan")
    .setTitle("Panduan Penggunaan")
    .setWidth(300);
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
  EXCLUDED_SHEETS: ["Home", "Mahasiswa", "Bobot", "Nilai", "Rekap", "Distribusi", "Impor"],
  KEY_SUFFIX: ": Kunci",
  ANSWER_SUFFIX: ": Jawaban",

  COLUMN_WIDTHS: {
    NO: 60,
    NIM: 120,
    NAMA: 450,
    SCORE: 120,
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
  ]
};

function getExamSheets(ss) {
  return ss.getSheets()
    .map(sheet => sheet.getName())
    .filter(name => !CONFIG.EXCLUDED_SHEETS.includes(name))
    .filter(name => !name.endsWith(CONFIG.KEY_SUFFIX))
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


function buatSheetMahasiswa() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const response = ui.prompt(
    "Input Jumlah Mahasiswa",
    "Masukkan jumlah mahasiswa:",
    ui.ButtonSet.OK_CANCEL
  );

  if (response.getSelectedButton() !== ui.Button.OK) return;

  const jumlah = Number(response.getResponseText().trim());

  if (!Number.isInteger(jumlah) || jumlah <= 0) {
    ui.alert("Jumlah mahasiswa harus berupa angka bulat positif.");
    return;
  }

  if (jumlah > 1000) {
    ui.alert("Jumlah mahasiswa terlalu besar (maks 1000).");
    return;
  }

  if (!confirmOverwriteIfExists(ui, ss, CONFIG.MAHASISWA_SHEET)) return;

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

  const response = ui.prompt(
    "Tambah Mahasiswa",
    "Masukkan jumlah mahasiswa yang ingin ditambahkan:",
    ui.ButtonSet.OK_CANCEL
  );

  if (response.getSelectedButton() !== ui.Button.OK) return;

  const jumlahTambah = Number(response.getResponseText().trim());

  if (!Number.isInteger(jumlahTambah) || jumlahTambah <= 0) {
    ui.alert("Jumlah mahasiswa harus berupa angka bulat positif.");
    return;
  }

  if (jumlahLama + jumlahTambah > 1000) {
    ui.alert("Total jumlah mahasiswa terlalu besar (maks 1000).");
    return;
  }

  tambahBarisMahasiswa(ss, jumlahTambah);

  ui.alert(`${jumlahTambah} mahasiswa berhasil ditambahkan. Jalankan "Perbarui rekap" untuk memperbarui rekap.`);
}

function pasangValidasiNIM(sheet, jumlah) {
  sheet.getRange(2, 2, jumlah, 1).setNumberFormat("@");

  const nimRange = sheet.getRange(2, 2, jumlah, 1);

  const nimValidation = SpreadsheetApp.newDataValidation()
    .requireFormulaSatisfied(`=COUNTIF($B$2:$B$${jumlah + 1},B2)=1`)
    .setAllowInvalid(false)
    .setHelpText("NIM sudah digunakan oleh mahasiswa lain.")
    .build();
  nimRange.setDataValidation(nimValidation);

  const nimDuplicateRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(`=COUNTIF($B$2:$B$${jumlah + 1},B2)>1`)
    .setBackground("#F4CCCC")
    .setRanges([nimRange])
    .build();
  sheet.setConditionalFormatRules([nimDuplicateRule]);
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

  [mahasiswaSheet, ...getExamSheets(ss).map(exam => ss.getSheetByName(exam.sheetName))]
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
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const isJawaban = exam.sheetName.endsWith(CONFIG.ANSWER_SUFFIX);

    sheet.getRange(startRow, 1, jumlahTambah, 3).setFormulas(mahasiswaFormulas);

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
        const keyTable = `'${kunciSheetName}'!${keyFirstLetter}2:${keyLastLetter}1000`;
        const keyCodeColumn = `'${kunciSheetName}'!A2:A1000`;
        const keyRow = `INDEX(${keyTable},MATCH(${codeCell},${keyCodeColumn},0),0)`;
        return [
          `=IF(${codeCell}="","",SUMPRODUCT(--(${answerRange}=${keyRow}))*(100/${jumlahSoal}))`
        ];
      });

      const pgScoreRange = sheet.getRange(startRow, scoreCol, jumlahTambah, 1);
      pgScoreRange.setFormulas(scoreFormulas);
      pgScoreRange.setFontWeight("bold");
      applyDynamicNumberFormat(pgScoreRange);
      applyColorScale(sheet, pgScoreRange);
    } else {
      const scoreCol = lastCol;
      const scoreRange = sheet.getRange(startRow, scoreCol, jumlahTambah, 1);

      const scoreValidation = SpreadsheetApp.newDataValidation()
        .requireNumberBetween(0, 100)
        .setAllowInvalid(false)
        .setHelpText("Nilai harus antara 0 dan 100")
        .build();
      scoreRange.setDataValidation(scoreValidation);
      applyDynamicNumberFormat(scoreRange);
      applyColorScale(sheet, scoreRange);
      applyInvalidScoreRule(sheet, sheet.getRange(2, scoreCol, jumlahBaru, 1));
    }

    applyTableBorder(sheet, 1, 1, jumlahBaru + 1, lastCol);
  });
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

  if (!confirmOverwriteIfExists(ui, ss, namaSheet)) return;

  buatScoreSheetBaru(ss, namaSheet, mahasiswaCount);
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
    .setFormulas(getMahasiswaFormulas(mahasiswaCount));

  const scoreValidation = SpreadsheetApp.newDataValidation()
    .requireNumberBetween(0, 100)
    .setAllowInvalid(false)
    .setHelpText("Nilai harus antara 0 dan 100")
    .build();

  sheet
    .getRange(2, 4, mahasiswaCount, 1)
    .setDataValidation(scoreValidation);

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

  const namaResponse = ui.prompt(
    "Nama Ujian",
    "Masukkan nama ujian:",
    ui.ButtonSet.OK_CANCEL
  );

  if (namaResponse.getSelectedButton() !== ui.Button.OK) return;

  const namaUjian = namaResponse.getResponseText().trim();

  if (!namaUjian) {
    ui.alert("Nama ujian tidak boleh kosong.");
    return;
  }

  if (CONFIG.EXCLUDED_SHEETS.includes(namaUjian)) {
    ui.alert(`Nama ujian "${namaUjian}" dicadangkan untuk sistem dan tidak boleh dipakai.`);
    return;
  }

  if (namaUjian.length > 80) {
    ui.alert("Nama ujian terlalu panjang.");
    return;
  }

  const soalResponse = ui.prompt(
    "Jumlah Soal",
    "Masukkan jumlah soal pilihan ganda:",
    ui.ButtonSet.OK_CANCEL
  );

  if (soalResponse.getSelectedButton() !== ui.Button.OK) return;

  const jumlahSoal = Number(soalResponse.getResponseText().trim());

  if (!Number.isInteger(jumlahSoal) || jumlahSoal <= 0) {
    ui.alert("Jumlah soal harus berupa angka bulat positif.");
    return;
  }

  if (jumlahSoal > 200) {
    ui.alert("Jumlah soal terlalu banyak (maks 200).");
    return;
  }

  const kodeResponse = ui.prompt(
    "Kode Soal",
    "Masukkan daftar kode soal, dipisah koma (contoh: A,B,C):",
    ui.ButtonSet.OK_CANCEL
  );

  if (kodeResponse.getSelectedButton() !== ui.Button.OK) return;

  const kodeSoalList = kodeResponse.getResponseText()
    .split(",")
    .map(k => k.trim())
    .filter(k => k !== "");

  if (kodeSoalList.length === 0) {
    ui.alert("Kode soal tidak boleh kosong.");
    return;
  }

  const kodeSoalUnik = new Set(kodeSoalList);
  if (kodeSoalUnik.size !== kodeSoalList.length) {
    ui.alert("Terdapat kode soal yang sama. Setiap kode soal harus unik.");
    return;
  }

  const kunciSheetName = namaUjian + CONFIG.KEY_SUFFIX;
  const jawabanSheetName = namaUjian + CONFIG.ANSWER_SUFFIX;

  if (!confirmOverwriteIfExists(ui, ss, kunciSheetName)) return;
  if (!confirmOverwriteIfExists(ui, ss, jawabanSheetName)) return;

  const kunciSheet = recreateSheet(ss, kunciSheetName);
  const jawabanSheet = recreateSheet(ss, jawabanSheetName);

  buatKunciSheet(kunciSheet, jumlahSoal, kodeSoalList);
  buatJawabanSheet(jawabanSheet, kunciSheetName, mahasiswaCount, jumlahSoal, kodeSoalList);

  removeDefaultSheet1(ss);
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
    .setFormulas(getMahasiswaFormulas(mahasiswaCount));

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
    const keyTable = `'${kunciSheetName}'!${keyFirstLetter}2:${keyLastLetter}1000`;
    const keyCodeColumn = `'${kunciSheetName}'!A2:A1000`;
    const keyRow = `INDEX(${keyTable},MATCH(${codeCell},${keyCodeColumn},0),0)`;
    return [
      `=IF(${codeCell}="","",SUMPRODUCT(--(${answerRange}=${keyRow}))*(100/${jumlahSoal}))`
    ];
  });

  sheet
    .getRange(2, scoreCol, mahasiswaCount, 1)
    .setFormulas(scoreFormulas);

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

  const weightsSheet = recreateSheet(ss, CONFIG.WEIGHTS_SHEET);
  const gradeSheet = recreateSheet(ss, CONFIG.GRADE_SHEET);
  const summarySheet = recreateSheet(ss, CONFIG.SUMMARY_SHEET);
  const distributionSheet = recreateSheet(ss, CONFIG.DISTRIBUTION_SHEET);

  buatWeightsSheet(weightsSheet, examSheets);
  buatGradeSheet(gradeSheet);
  buatSummarySheet(summarySheet, examSheets, mahasiswaCount);
  buatDistributionSheet(distributionSheet, examSheets, mahasiswaCount);

  proteksiSheetSistem(ss);
  removeDefaultSheet1(ss);

  ui.alert(`Sheet "${CONFIG.WEIGHTS_SHEET}" telah dibuat. Isi bobot hingga totalnya 100%, lalu jalankan "Perbarui rekap".`);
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

  // Simpan bobot yang sudah diisi sebelumnya
  const bobotLama = weightsSheet
    .getRange(2, 2, weightsSheet.getLastRow() - 2, 2)
    .getValues();

  const bobotMap = {};
  bobotLama.forEach(([label, bobot]) => {
    if (label !== "") bobotMap[label] = bobot;
  });

  const weightsSheetBaru = recreateSheet(ss, CONFIG.WEIGHTS_SHEET);
  buatWeightsSheet(weightsSheetBaru, examSheets);

  // Kembalikan bobot lama berdasarkan label
  examSheets.forEach((exam, i) => {
    if (bobotMap[exam.label] !== undefined) {
      weightsSheetBaru.getRange(i + 2, 3).setValue(bobotMap[exam.label]);
    }
  });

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

  const summarySheet = recreateSheet(ss, CONFIG.SUMMARY_SHEET);
  const distributionSheet = recreateSheet(ss, CONFIG.DISTRIBUTION_SHEET);

  buatSummarySheet(summarySheet, examSheets, mahasiswaCount);
  buatDistributionSheet(distributionSheet, examSheets, mahasiswaCount);

  proteksiSheetSistem(ss);
  removeDefaultSheet1(ss);
}

function cekNilaiKosong(ss, examSheets, mahasiswaCount) {
  const hasil = [];

  examSheets.forEach(exam => {
    if (exam.sheetName.endsWith(CONFIG.ANSWER_SUFFIX)) return;

    const sh = ss.getSheetByName(exam.sheetName);
    const values = sh.getRange(2, 4, mahasiswaCount, 1).getValues();
    const rowsKosong = values
      .map((row, i) => row[0] === "" || row[0] === null ? i + 2 : null)
      .filter(r => r !== null);

    if (rowsKosong.length > 0) {
      hasil.push({ sheet: exam.label, rows: rowsKosong });
    }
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

function buatWeightsSheet(sheet, examSheets) {
  const data = [
    ["No.", "Nilai", "Bobot"],
    ...examSheets.map((exam, i) => [i + 1, exam.label, ""]),
    ["", "Total", `=SUM(C2:C${examSheets.length + 1})`]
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

function buatDistributionSheet(sheet, examSheets, mahasiswaCount) {
  const grades = CONFIG.GRADE_DATA.map(row => row[2]).reverse();
  const totalRow = grades.length + 2;

  sheet.getRange(1, 1, 1, 3).setValues([["Nilai", "Jumlah", "Persentase"]]);
  formatHeader(sheet.getRange(1, 1, 1, 3));

  sheet.getRange(2, 1, grades.length, 1).setValues(grades.map(g => [g]));

  const lastColFormula =
    `OFFSET(Rekap!$A$2:$A$${mahasiswaCount + 1},0,COUNTA(Rekap!$1:$1)-1)`;

  sheet.getRange(2, 2, grades.length, 1).setFormulas(
    grades.map(g => [`=COUNTIF(${lastColFormula},"${g}")`])
  );

  for (let i = 0; i < grades.length; i++) {
    const row = i + 2;
    sheet.getRange(row, 3).setFormula(`=B${row}/${mahasiswaCount}`);
  }
  sheet.getRange(2, 3, grades.length, 1).setNumberFormat("0.00%");

  sheet.getRange(totalRow, 1).setValue("Total");
  sheet.getRange(totalRow, 2).setFormula(`=SUM(B2:B${grades.length + 1})`);
  sheet.getRange(totalRow, 3).setFormula(`=SUM(C2:C${grades.length + 1})`);
  sheet.getRange(totalRow, 3).setNumberFormat("0.00%");
  sheet.getRange(totalRow, 1, 1, 3).setFontWeight("bold");

  applyTableBorder(sheet, 1, 1, totalRow, 3);
  setColumnWidths(sheet, [80, 100, 110]);
  sheet.setFrozenRows(1);

  const chartRange = sheet.getRange(1, 1, grades.length + 1, 2);
  const chart = sheet.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(chartRange)
    .setPosition(2, 5, 0, 0)
    .setOption("title", "Distribusi Nilai Huruf")
    .setOption("width", 450)
    .setOption("height", 300)
    .build();

  sheet.insertChart(chart);
}

function buatSummarySheet(sheet, examSheets, mahasiswaCount) {
  const headers = [
    "No.",
    "NIM",
    "Nama",
    ...examSheets.map(exam => exam.label),
    "Nilai Akhir",
    "Nilai Huruf"
  ];

  const firstExamCol = 4;
  const lastExamCol = firstExamCol + examSheets.length - 1;
  const finalCol = lastExamCol + 1;
  const gradeCol = lastExamCol + 2;
  const minRow = mahasiswaCount + 2;
  const avgRow = mahasiswaCount + 3;
  const maxRow = mahasiswaCount + 4;
  const stdRow = mahasiswaCount + 5;
  const adjustRow = mahasiswaCount + 6;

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
  sheet.getRange(maxRow, 3).setValue("Max");
  sheet.getRange(stdRow, 3).setValue("Std. Dev");
  sheet.getRange(adjustRow, 3).setValue("Adjust");

  sheet.getRange(minRow, 3, 5, 1)
    .setFontWeight("bold")
    .setHorizontalAlignment("right");

  examSheets.forEach((exam, index) => {
    const col = firstExamCol + index;
    const colLetter = columnToLetter(col);
    const adjustCell = `${colLetter}${adjustRow}`;
    const sourceCell = (row) =>
      `OFFSET('${exam.sheetName}'!$A$${row},0,COUNTA('${exam.sheetName}'!$1:$1)-1)`;

    const formulas = Array.from(
      { length: mahasiswaCount },
      (_, i) => [
        `=MIN(100,MAX(0,${sourceCell(i + 2)}+${adjustCell}))`
      ]
    );

    sheet
      .getRange(2, col, mahasiswaCount, 1)
      .setFormulas(formulas);

    sheet
      .getRange(stdRow, col)
      .setFormula(`=STDEV(${colLetter}2:${colLetter}${mahasiswaCount + 1})`);

    sheet
      .getRange(minRow, col)
      .setFormula(`=MIN(${colLetter}2:${colLetter}${mahasiswaCount + 1})`);

    sheet
      .getRange(avgRow, col)
      .setFormula(`=AVERAGE(${colLetter}2:${colLetter}${mahasiswaCount + 1})`);

    sheet
      .getRange(maxRow, col)
      .setFormula(`=MAX(${colLetter}2:${colLetter}${mahasiswaCount + 1})`);

    sheet
      .getRange(adjustRow, col)
      .setValue(0);
  });

  const finalLetter = columnToLetter(finalCol);
  const finalAdjustCell = `${finalLetter}${adjustRow}`;
  const finalFormulas = [];
  const gradeFormulas = [];

  for (let row = 2; row <= mahasiswaCount + 1; row++) {
    const scoreRange =
      `${columnToLetter(firstExamCol)}${row}:` +
      `${columnToLetter(lastExamCol)}${row}`;

    finalFormulas.push([
      `=MIN(100,MAX(0,SUMPRODUCT(${scoreRange},TRANSPOSE(Bobot!C2:C${examSheets.length + 1}))/100 + ${finalAdjustCell}))`
    ]);

    gradeFormulas.push([
      `=INDEX(Nilai!C:C,MATCH(${finalLetter}${row},Nilai!A:A,1))`
    ]);
  }

  sheet
    .getRange(2, finalCol, mahasiswaCount, 1)
    .setFormulas(finalFormulas);

  sheet
    .getRange(2, gradeCol, mahasiswaCount, 1)
    .setFormulas(gradeFormulas);

  sheet.getRange(2, finalCol, mahasiswaCount, 2).setFontWeight("bold");

  sheet
    .getRange(stdRow, finalCol)
    .setFormula(`=STDEV(${finalLetter}2:${finalLetter}${mahasiswaCount + 1})`);

  sheet
    .getRange(minRow, finalCol)
    .setFormula(`=MIN(${finalLetter}2:${finalLetter}${mahasiswaCount + 1})`);

  sheet
    .getRange(avgRow, finalCol)
    .setFormula(`=AVERAGE(${finalLetter}2:${finalLetter}${mahasiswaCount + 1})`);

  sheet
    .getRange(maxRow, finalCol)
    .setFormula(`=MAX(${finalLetter}2:${finalLetter}${mahasiswaCount + 1})`);

  sheet.getRange(adjustRow, finalCol).setValue(0);

  sheet.getRange(minRow, firstExamCol, 4, finalCol - firstExamCol + 1).setFontWeight("bold");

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

  const avgColorRange = sheet.getRange(avgRow, firstExamCol, 1, finalCol - firstExamCol + 1);
  const avgColorRule = SpreadsheetApp.newConditionalFormatRule()
    .setGradientMinpointWithValue("#F4CCCC", SpreadsheetApp.InterpolationType.NUMBER, "0")
    .setGradientMidpointWithValue("#FFF2CC", SpreadsheetApp.InterpolationType.NUMBER, "50")
    .setGradientMaxpointWithValue("#D9EAD3", SpreadsheetApp.InterpolationType.NUMBER, "100")
    .setRanges([avgColorRange])
    .build();

  const gradeRange = sheet.getRange(2, gradeCol, mahasiswaCount, 1);
  const gradeCfRules = Object.entries(gradeColors).map(([grade, color]) =>
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(grade)
      .setBackground(color)
      .setRanges([gradeRange])
      .build()
  );
  sheet.setConditionalFormatRules([avgColorRule, ...gradeCfRules]);

  applyDynamicNumberFormat(
    sheet.getRange(2, firstExamCol, adjustRow - 1, finalCol - firstExamCol + 1)
  );

  applyTableBorder(sheet, 1, 1, adjustRow, headers.length);

  setColumnWidths(sheet, [
    CONFIG.COLUMN_WIDTHS.NO,
    CONFIG.COLUMN_WIDTHS.NIM,
    CONFIG.COLUMN_WIDTHS.NAMA,
    ...Array(headers.length - 3).fill(CONFIG.COLUMN_WIDTHS.SCORE)
  ]);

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

  return sheet;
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

function setColumnWidths(sheet, widths) {
  widths.forEach((width, index) => {
    sheet.setColumnWidth(index + 1, width);
  });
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
// Ditaruh paling depan supaya mengalahkan skala warna nilai.
function applyInvalidScoreRule(sheet, range) {
  const cell = columnToLetter(range.getColumn()) + range.getRow();
  const rule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(`=AND(${cell}<>"",OR(NOT(ISNUMBER(${cell})),${cell}<0,${cell}>100))`)
    .setBackground("#CC0000")
    .setFontColor("#FFFFFF")
    .setRanges([range])
    .build();

  const lainnya = sheet.getConditionalFormatRules().filter(r => {
    const bc = r.getBooleanCondition();
    return !(bc
      && bc.getCriteriaType() === SpreadsheetApp.BooleanCriteria.CUSTOM_FORMULA
      && String(bc.getCriteriaValues()[0]).includes("NOT(ISNUMBER("));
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
    const numCols = sheet.getLastColumn();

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

  const kandidatNilai = kolom.filter(k => k.index !== tebakNim && k.rasioAngka >= 0.8 && k.dalamRentang);
  const denganJudul = kandidatNilai.find(k => /nilai|score|skor|total|akhir|grade/i.test(k.judul));
  const tebakNilai = denganJudul
    ? denganJudul.index
    : (kandidatNilai.length ? kandidatNilai[kandidatNilai.length - 1].index : (tebakNim === 0 && numCols > 1 ? 1 : 0));

  return {
    kolom,
    adaHeader,
    tebakNim,
    tebakNilai,
    jumlahBaris: values.length,
    targets: getScoreSheetNames(ss)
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
    const target = ss.getSheetByName(opts.target);
    if (target && target.getLastRow() >= 2) {
      const lama = target.getRange(2, target.getLastColumn(), mahasiswa.length, 1).getValues();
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

  if (opts.targetBaru) {
    const nama = String(opts.namaBaru || "").trim();
    const err = validasiNamaSheetBaru(ss, nama);
    if (err) throw new Error(err);
    sheet = buatScoreSheetBaru(ss, nama, mahasiswaCount);
  } else {
    if (!getScoreSheetNames(ss).includes(opts.target)) throw new Error("Pilih sheet nilai tujuan.");
    sheet = ss.getSheetByName(opts.target);
    if (sheet.getLastRow() - 1 < mahasiswaCount) {
      throw new Error(`Sheet "${opts.target}" memiliki baris lebih sedikit dari jumlah mahasiswa.`);
    }
  }

  const col = sheet.getLastColumn();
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
    const lastCol = sheet.getLastColumn();

    if (sheet.getLastRow() - 1 < count) {
      masalah.push(`${exam.sheetName}: jumlah baris lebih sedikit dari jumlah mahasiswa (${count})`);
      return;
    }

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
      const range = sheet.getRange(2, lastCol, count, 1);
      applyInvalidScoreRule(sheet, range);

      const bukanAngka = [];
      const luarRentang = [];
      const kosong = [];
      range.getValues().forEach(([v], i) => {
        if (v === "") kosong.push(i + 2);
        else if (typeof v !== "number") bukanAngka.push(i + 2);
        else if (v < 0 || v > 100) luarRentang.push(i + 2);
      });
      if (bukanAngka.length) masalah.push(`${exam.sheetName}: nilai bukan angka di baris ${ringkasBaris(bukanAngka)}`);
      if (luarRentang.length) masalah.push(`${exam.sheetName}: nilai di luar 0–100 di baris ${ringkasBaris(luarRentang)}`);
      if (kosong.length) masalah.push(`${exam.sheetName}: ${kosong.length} nilai belum diisi (baris ${ringkasBaris(kosong, 5)})`);
    }
  });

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

  // Rekap & Distribusi berisi data kelas lama; dibuat ulang lewat "Perbarui rekap".
  // Bobot dan Nilai (batas nilai huruf) dipertahankan.
  [CONFIG.SUMMARY_SHEET, CONFIG.DISTRIBUTION_SHEET, CONFIG.IMPORT_SHEET].forEach(n => {
    const s = baru.getSheetByName(n);
    if (s && baru.getNumSheets() > 1) baru.deleteSheet(s);
  });

  // Kosongkan isian nilai
  getExamSheets(baru).forEach(exam => {
    const sheet = baru.getSheetByName(exam.sheetName);
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 2) return;
    if (exam.sheetName.endsWith(CONFIG.ANSWER_SUFFIX)) {
      if (lastCol > 4) sheet.getRange(2, 4, lastRow - 1, lastCol - 4).clearContent();
    } else {
      sheet.getRange(2, lastCol, lastRow - 1, 1).clearContent();
    }
  });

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

// ===================== Perbarui skrip dari GitHub =====================

// Diisi otomatis saat commit (tanggal commit, format v<yy>.<mm>.<dd>).
const VERSION = "v26.12.10";

function infoVersi() {
  const ui = SpreadsheetApp.getUi();
  ui.alert("Versi", `Versi skrip: ${VERSION}\n\nGunakan "Perbarui skrip dari GitHub" untuk memeriksa versi terbaru.`, ui.ButtonSet.OK);
}

const UPDATE_REPO ={ owner: "rendicahya", repo: "nilai-spreadsheet", branch: "main" };

function ambilJson_(url, headers) {
  const res = UrlFetchApp.fetch(url, { headers: headers || {}, muteHttpExceptions: true });
  const code = res.getResponseCode();
  if (code !== 200) {
    const err = new Error(`HTTP ${code} dari ${url}\n${res.getContentText().slice(0, 500)}`);
    err.httpCode = code;
    err.body = res.getContentText();
    throw err;
  }
  return JSON.parse(res.getContentText());
}

function jenisFileApps_(path) {
  if (path === "appsscript.json") return { name: "appsscript", type: "JSON" };
  if (path.endsWith(".gs")) return { name: path.slice(0, -3), type: "SERVER_JS" };
  if (path.endsWith(".html")) return { name: path.slice(0, -5), type: "HTML" };
  return null;
}

function ambilFileDariGithub_() {
  const { owner, repo, branch } = UPDATE_REPO;
  // Unduh ZIP repo dari codeload.github.com. api.github.com tidak dipakai karena batas
  // 60 permintaan/jam per IP cepat habis (IP UrlFetch dipakai bersama skrip lain).
  const url = `https://codeload.github.com/${owner}/${repo}/zip/refs/heads/${branch}?t=${Date.now()}`;
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
  if (res.getResponseCode() !== 200) {
    throw new Error(`HTTP ${res.getResponseCode()} dari ${url}\n${res.getContentText().slice(0, 300)}`);
  }

  const blob = res.getBlob().setContentType("application/zip");
  const files = Utilities.unzip(blob)
    .map(b => ({ path: b.getName(), blob: b }))
    // Hanya file di akar repo: "<repo>-<branch>/Code.gs"
    .map(e => ({ bagian: e.path.split("/").filter(Boolean), blob: e.blob }))
    .filter(e => e.bagian.length >= 1 && e.bagian.length <= 2)
    .map(e => ({ nama: e.bagian[e.bagian.length - 1], blob: e.blob }))
    .filter(e => jenisFileApps_(e.nama))
    .map(e => Object.assign({ source: e.blob.getDataAsString("UTF-8") }, jenisFileApps_(e.nama)))
    .sort((a, b) => a.name.localeCompare(b.name));

  if (!files.some(f => f.type === "SERVER_JS")) throw new Error("Tidak ada file .gs di repo.");

  const code = files.find(f => f.type === "SERVER_JS" && /const VERSION = "/.test(f.source));
  const versi = code ? code.source.match(/const VERSION = "([^"]*)"/)[1] : "(tanpa versi)";

  return { versi, files };
}

function scriptApiUrl_() {
  return `https://script.googleapis.com/v1/projects/${ScriptApp.getScriptId()}/content`;
}

function pesanErrorScriptApi_(e) {
  const body = String(e.body || e.message || "");
  const proyek = body.match(/has not been used in project (\d+)/);
  if (proyek) {
    return `Apps Script API belum aktif di proyek Google Cloud skrip ini (${proyek[1]}).\n\n`
      + `Buka https://console.developers.google.com/apis/api/script.googleapis.com/overview?project=${proyek[1]}, `
      + "klik Enable, tunggu beberapa menit, lalu coba lagi. Lihat README bagian \"Memperbarui ke versi terbaru\" "
      + "bila halaman itu tidak bisa dibuka.";
  }
  if (body.includes("has not enabled the Apps Script API") || body.includes("usersettings")) {
    return "Apps Script API belum diaktifkan untuk akun Anda.\n\n"
      + "Buka https://script.google.com/home/usersettings, aktifkan \"Google Apps Script API\", "
      + "tunggu beberapa menit, lalu coba lagi.";
  }
  if (e.httpCode === 403 && body.includes("insufficient")) {
    return "Izin akses belum lengkap. Pastikan file appsscript.json berisi scope "
      + "https://www.googleapis.com/auth/script.projects (lihat README), lalu jalankan lagi dan setujui izinnya.";
  }
  return e.message;
}

function perbaruiDariGithub() {
  const ui = SpreadsheetApp.getUi();

  let rilis;
  try {
    rilis = ambilFileDariGithub_();
  } catch (e) {
    ui.alert("Perbarui Skrip", `Gagal mengambil data dari GitHub:\n\n${e.message}`, ui.ButtonSet.OK);
    return;
  }

  const token = ScriptApp.getOAuthToken();
  const auth = { Authorization: `Bearer ${token}` };

  let sekarang;
  try {
    sekarang = ambilJson_(scriptApiUrl_(), auth);
  } catch (e) {
    ui.alert("Perbarui Skrip", pesanErrorScriptApi_(e), ui.ButtonSet.OK);
    return;
  }

  // Bandingkan isi file (selain manifest) dengan yang terpasang.
  const norm = s => String(s || "").replace(/\r\n/g, "\n").trim();
  const lamaPerNama = {};
  (sekarang.files || []).forEach(f => { lamaPerNama[f.name] = f; });
  const kodeBaru = rilis.files.filter(f => f.name !== "appsscript");
  const sama = kodeBaru.length === (sekarang.files || []).filter(f => f.name !== "appsscript").length
    && kodeBaru.every(f => lamaPerNama[f.name] && norm(lamaPerNama[f.name].source) === norm(f.source));
  if (sama) {
    const lagi = ui.alert(
      "Perbarui Skrip",
      `Skrip sudah versi terbaru (${rilis.versi}).\n\nPasang ulang tetap?`,
      ui.ButtonSet.YES_NO
    );
    if (lagi !== ui.Button.YES) return;
  }

  const namaBaru = new Set(rilis.files.map(f => f.name));
  const dihapus = (sekarang.files || [])
    .filter(f => f.name !== "appsscript" && !namaBaru.has(f.name))
    .map(f => f.name);

  // Manifest: pakai dari repo bila ada, tapi pertahankan zona waktu proyek ini.
  const manifestLama = (sekarang.files || []).find(f => f.name === "appsscript");
  let manifest = rilis.files.find(f => f.name === "appsscript");
  if (manifest && manifestLama) {
    try {
      const m = JSON.parse(manifest.source);
      const lama = JSON.parse(manifestLama.source);
      if (lama.timeZone) m.timeZone = lama.timeZone;
      manifest = { name: "appsscript", type: "JSON", source: JSON.stringify(m, null, 2) };
    } catch (_) { /* pakai apa adanya */ }
  }
  manifest = manifest || manifestLama;
  if (!manifest) {
    ui.alert("Perbarui Skrip", "Manifest appsscript.json tidak ditemukan.", ui.ButtonSet.OK);
    return;
  }

  const daftar = rilis.files.filter(f => f.name !== "appsscript").map(f => f.name).join(", ");
  let teks = `Versi terbaru di GitHub: ${rilis.versi}\n\n`
    + `File yang akan ditimpa: ${daftar}.`;
  if (dihapus.length) {
    teks += `\n\nFile berikut tidak ada di repo dan akan DIHAPUS dari proyek: ${dihapus.join(", ")}.`;
  }
  teks += "\n\nData di spreadsheet tidak berubah. Lanjutkan?";
  if (ui.alert("Perbarui Skrip", teks, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

  const payload = {
    files: rilis.files
      .filter(f => f.name !== "appsscript")
      .concat([manifest])
      .map(f => ({ name: f.name, type: f.type, source: f.source }))
  };

  const res = UrlFetchApp.fetch(scriptApiUrl_(), {
    method: "put",
    contentType: "application/json",
    headers: auth,
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) {
    const err = new Error(`HTTP ${res.getResponseCode()}\n${res.getContentText().slice(0, 500)}`);
    err.httpCode = res.getResponseCode();
    err.body = res.getContentText();
    ui.alert("Perbarui Skrip", `Gagal memperbarui:\n\n${pesanErrorScriptApi_(err)}`, ui.ButtonSet.OK);
    return;
  }

  ui.alert(
    "Perbarui Skrip",
    `Berhasil diperbarui ke ${rilis.versi}.\n\nMuat ulang halaman spreadsheet (F5) agar menu dan fitur baru aktif.`,
    ui.ButtonSet.OK
  );
}
