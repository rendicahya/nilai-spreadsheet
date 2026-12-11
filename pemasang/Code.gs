// Skrip penghubung spreadsheet nilai.
// Semua fitur ada di library NilaiLib (https://github.com/rendicahya/nilai-spreadsheet),
// jadi file ini cukup dipasang sekali dan tidak perlu diubah saat ada pembaruan.

function onOpen(e) {
  try {
    NilaiLib.onOpen(e);
  } catch (err) {
    // Mis. izin belum diberikan: tampilkan menu darurat untuk memuat ulang.
    SpreadsheetApp.getUi()
      .createMenu("Nilai")
      .addItem("Muat menu", "muatMenu")
      .addToUi();
  }
}

function muatMenu() {
  NilaiLib.onOpen();
}

// Dipanggil dari dialog: google.script.run.rpc(nama, [argumen]).
function rpc(nama, args) {
  return NilaiLib.rpc(nama, args);
}

// Slot menu: dipetakan ke fitur oleh library.
function m1() { return NilaiLib.menu(1); }
function m2() { return NilaiLib.menu(2); }
function m3() { return NilaiLib.menu(3); }
function m4() { return NilaiLib.menu(4); }
function m5() { return NilaiLib.menu(5); }
function m6() { return NilaiLib.menu(6); }
function m7() { return NilaiLib.menu(7); }
function m8() { return NilaiLib.menu(8); }
function m9() { return NilaiLib.menu(9); }
function m10() { return NilaiLib.menu(10); }
function m11() { return NilaiLib.menu(11); }
function m12() { return NilaiLib.menu(12); }
function m13() { return NilaiLib.menu(13); }
function m14() { return NilaiLib.menu(14); }
function m15() { return NilaiLib.menu(15); }
function m16() { return NilaiLib.menu(16); }
function m17() { return NilaiLib.menu(17); }
function m18() { return NilaiLib.menu(18); }
function m19() { return NilaiLib.menu(19); }
function m20() { return NilaiLib.menu(20); }
function m21() { return NilaiLib.menu(21); }
function m22() { return NilaiLib.menu(22); }
function m23() { return NilaiLib.menu(23); }
function m24() { return NilaiLib.menu(24); }
function m25() { return NilaiLib.menu(25); }
function m26() { return NilaiLib.menu(26); }
function m27() { return NilaiLib.menu(27); }
function m28() { return NilaiLib.menu(28); }
function m29() { return NilaiLib.menu(29); }
function m30() { return NilaiLib.menu(30); }
function m31() { return NilaiLib.menu(31); }
function m32() { return NilaiLib.menu(32); }
function m33() { return NilaiLib.menu(33); }
function m34() { return NilaiLib.menu(34); }
function m35() { return NilaiLib.menu(35); }
function m36() { return NilaiLib.menu(36); }
function m37() { return NilaiLib.menu(37); }
function m38() { return NilaiLib.menu(38); }
function m39() { return NilaiLib.menu(39); }
function m40() { return NilaiLib.menu(40); }
