// Skrip penghubung spreadsheet nilai.
// Semua fitur ada di library NilaiLib (https://github.com/rendicahya/nilai-spreadsheet),
// jadi file ini cukup dipasang sekali dan tidak perlu diubah saat ada pembaruan.
//
// onOpen berjalan sebagai simple trigger dengan izin terbatas sehingga tidak selalu bisa
// memanggil library. Karena itu susunan menu dan isi panduan disimpan di Document
// Properties setiap kali library berhasil dipanggil, lalu dipakai saat spreadsheet dibuka.

function onOpen(e) {
  try {
    NilaiLib.onOpen(e);
    simpanPembuka_();
    return;
  } catch (err) {
    console.warn("NilaiLib.onOpen gagal, memakai menu tersimpan: " + err);
  }

  const ui = SpreadsheetApp.getUi();
  const data = bacaPembuka_();
  if (!data) {
    ui.createMenu("Nilai").addItem("Muat menu", "muatMenu").addToUi();
    return;
  }
  pasangMenu_(ui, ui.createMenu("Nilai"), data.menu).addToUi();
  try {
    ui.showSidebar(
      HtmlService.createHtmlOutput(data.panduan).setTitle(data.panduanJudul).setWidth(data.panduanLebar)
    );
  } catch (err) {
    console.warn("Panduan tidak bisa ditampilkan: " + err);
  }
}

function muatMenu() {
  NilaiLib.onOpen();
  simpanPembuka_();
}

function pasangMenu_(ui, menu, spec) {
  spec.forEach(function (e) {
    if (e === "-") menu.addSeparator();
    else if (Array.isArray(e[1])) menu.addSubMenu(pasangMenu_(ui, ui.createMenu(e[0]), e[1]));
    else menu.addItem(e[0], e[1]);
  });
  return menu;
}

const PEMBUKA_KUNCI = "nilaiPembuka";
const PEMBUKA_POTONGAN = 2500; // karakter per nilai; batas Properties 9 KB per nilai

function simpanPembuka_() {
  try {
    const teks = JSON.stringify(NilaiLib.dataPembuka());
    const props = PropertiesService.getDocumentProperties();
    const lama = Number(props.getProperty(PEMBUKA_KUNCI + "_n") || 0);
    const baru = {};
    let n = 0;
    for (let i = 0; i < teks.length; i += PEMBUKA_POTONGAN) {
      baru[PEMBUKA_KUNCI + "_" + n++] = teks.slice(i, i + PEMBUKA_POTONGAN);
    }
    baru[PEMBUKA_KUNCI + "_n"] = String(n);
    props.setProperties(baru);
    for (let i = n; i < lama; i++) props.deleteProperty(PEMBUKA_KUNCI + "_" + i);
  } catch (err) {
    console.warn("Gagal menyimpan menu: " + err);
  }
}

function bacaPembuka_() {
  try {
    const props = PropertiesService.getDocumentProperties();
    const n = Number(props.getProperty(PEMBUKA_KUNCI + "_n") || 0);
    if (!n) return null;
    let teks = "";
    for (let i = 0; i < n; i++) teks += props.getProperty(PEMBUKA_KUNCI + "_" + i) || "";
    return JSON.parse(teks);
  } catch (err) {
    console.warn("Menu tersimpan tidak terbaca: " + err);
    return null;
  }
}

// Dipanggil dari dialog: google.script.run.rpc(nama, [argumen]).
function rpc(nama, args) {
  return NilaiLib.rpc(nama, args);
}

// Slot menu: dipetakan ke fitur oleh library. Setiap klik juga memperbarui menu tersimpan.
function jalankan_(slot) {
  simpanPembuka_();
  return NilaiLib.menu(slot);
}

function m1() { return jalankan_(1); }
function m2() { return jalankan_(2); }
function m3() { return jalankan_(3); }
function m4() { return jalankan_(4); }
function m5() { return jalankan_(5); }
function m6() { return jalankan_(6); }
function m7() { return jalankan_(7); }
function m8() { return jalankan_(8); }
function m9() { return jalankan_(9); }
function m10() { return jalankan_(10); }
function m11() { return jalankan_(11); }
function m12() { return jalankan_(12); }
function m13() { return jalankan_(13); }
function m14() { return jalankan_(14); }
function m15() { return jalankan_(15); }
function m16() { return jalankan_(16); }
function m17() { return jalankan_(17); }
function m18() { return jalankan_(18); }
function m19() { return jalankan_(19); }
function m20() { return jalankan_(20); }
function m21() { return jalankan_(21); }
function m22() { return jalankan_(22); }
function m23() { return jalankan_(23); }
function m24() { return jalankan_(24); }
function m25() { return jalankan_(25); }
function m26() { return jalankan_(26); }
function m27() { return jalankan_(27); }
function m28() { return jalankan_(28); }
function m29() { return jalankan_(29); }
function m30() { return jalankan_(30); }
function m31() { return jalankan_(31); }
function m32() { return jalankan_(32); }
function m33() { return jalankan_(33); }
function m34() { return jalankan_(34); }
function m35() { return jalankan_(35); }
function m36() { return jalankan_(36); }
function m37() { return jalankan_(37); }
function m38() { return jalankan_(38); }
function m39() { return jalankan_(39); }
function m40() { return jalankan_(40); }
