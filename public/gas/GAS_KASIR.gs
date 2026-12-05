/**
 * ============================================================================
 * TEMAN ANTENG - GOOGLE APPS SCRIPT DATABASE KASIR & LOST AND FOUND
 * ============================================================================
 * ID FOLDER PARENT: 1KbBfIfthyR4BzIK00ncigm_yAtg5LNxq
 * ID SHEET ADMINISTRASI: 12J4ofv-nYpPYCYcL-cwrhsHafqSBanw01aAdWZAA1RY
 * 
 * FITUR:
 * 1. Mendefinisikan jsonOut_ di baris teratas (Mencegah ReferenceError: jsonOut_ is not defined).
 * 2. Otomatis membentuk Folder Tahun (misal: "2026") di dalam Folder Utama.
 * 3. Otomatis membentuk File Spreadsheet bulanan (misal: "DB_KASIR_202611") di dalam Folder Tahun.
 * 4. Otomatis membuat Tab "DATA_KASIR" (29 kolom) dan "DATA_LOST_FOUND".
 * 5. Mendukung pengecekan duplikasi via GET (?action=cek_id_perjalanan&id_perjalanan=...).
 * 6. Menyimpan setoran tunai, nontunai, QRIS, serta barang tertinggal (Lost & Found).
 * ============================================================================
 */

var ID_FOLDER_PARENT = "1KbBfIfthyR4BzIK00ncigm_yAtg5LNxq";
var ID_SHEET_ADMINISTRASI = "12J4ofv-nYpPYCYcL-cwrhsHafqSBanw01aAdWZAA1RY";

/**
 * HELPER RESMI JSON OUTPUT (Penyelesaian Masalah ReferenceError: jsonOut_ is not defined)
 */
function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * GET Handler
 */
function doGet(e) {
  try {
    var p = e && e.parameter ? e.parameter : {};
    var action = p.action || "";

    // Pengecekan Duplikat ID_PERJALANAN dari Aplikasi Kasir
    if (action === "cek_id_perjalanan" && p.id_perjalanan) {
      var idTarget = String(p.id_perjalanan).trim();
      var sudahAda = cekIdPerjalananSudahAdaDiKasir_(idTarget);
      return jsonOut_({
        ok: true,
        sudahAda: sudahAda,
        status: sudahAda ? "DUPLIKAT" : "BELUM_ADA",
        id_perjalanan: idTarget
      });
    }

    return jsonOut_({
      ok: true,
      status: "Kasir GAS aktif",
      folderParent: ID_FOLDER_PARENT,
      sheetAdministrasi: ID_SHEET_ADMINISTRASI
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: err.toString() });
  }
}

/**
 * POST Handler
 */
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (err) {
    return jsonOut_({ ok: false, error: "Server Kasir sibuk. Silakan coba lagi." });
  }

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonOut_({ ok: false, error: "Payload kosong." });
    }

    var body = JSON.parse(e.postData.contents);
    var tanggal = body.tanggal || normalisasiTanggalHariIni_();
    var tahun = tanggal.split("-")[0] || "2026";
    var bulanAngka = tanggal.split("-")[1] || "01";
    var namaBulan = tahun + ("0" + bulanAngka).slice(-2); // misal "202611"

    // 1. Dapatkan atau buat Spreadsheet DB_KASIR_YYYYMM di dalam Folder Tahun
    var ss = getOrCreateSpreadsheetBulanan_("DB_KASIR_" + namaBulan, tahun);
    var sheetKasir = getOrCreateSheetKasir_(ss);

    var kasirData = body.kasirData || body.data || {};
    var idPerjalanan = String(kasirData.ID_PERJALANAN || body.idPerjalanan || "").trim();

    if (!idPerjalanan) {
      return jsonOut_({ ok: false, error: "ID_PERJALANAN wajib diisi." });
    }

    // 2. Cek Duplikat ID_PERJALANAN di Sheet DATA_KASIR
    var data = sheetKasir.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      var exId = String(data[i][1] || "").trim(); // Kolom B = ID_PERJALANAN
      if (exId === idPerjalanan) {
        return jsonOut_({
          ok: false,
          duplicate: true,
          error: "ID_PERJALANAN " + idPerjalanan + " SUDAH ADA di database Kasir."
        });
      }
    }

    // 3. Susun 29 Kolom DATA_KASIR
    var rowKasir = [
      kasirData.ID_KASIR_TRANSAKSI || ("KSR_" + Date.now()), // 1. ID_KASIR_TRANSAKSI
      idPerjalanan,                                            // 2. ID_PERJALANAN
      kasirData.ID_LOKASI || body.koridor || "KOR01",          // 3. ID_LOKASI
      parseInt(kasirData.TUNAI_UMUM, 10) || 0,                 // 4. TUNAI_UMUM
      parseInt(kasirData.TUNAI_PELAJAR, 10) || 0,              // 5. TUNAI_PELAJAR
      parseInt(kasirData.TUNAI_BURUH, 10) || 0,                // 6. TUNAI_BURUH
      parseInt(kasirData.TUNAI_LANSIA, 10) || 0,               // 7. TUNAI_LANSIA
      parseInt(kasirData.TUNAI_VETERAN, 10) || 0,              // 8. TUNAI_VETERAN
      parseInt(kasirData.TUNAI_DISABILITAS, 10) || 0,          // 9. TUNAI_DISABILITAS
      parseInt(kasirData.NONTUNAI_UMUM, 10) || 0,              // 10. NONTUNAI_UMUM
      parseInt(kasirData.NONTUNAI_PELAJAR, 10) || 0,           // 11. NONTUNAI_PELAJAR
      parseInt(kasirData.NONTUNAI_BURUH, 10) || 0,             // 12. NONTUNAI_BURUH
      parseInt(kasirData.NONTUNAI__LANSIA || kasirData.NONTUNAI_LANSIA, 10) || 0, // 13. NONTUNAI__LANSIA
      parseInt(kasirData.NONTUNAI__VETERAN || kasirData.NONTUNAI_VETERAN, 10) || 0, // 14. NONTUNAI__VETERAN
      parseInt(kasirData.NONTUNAI__DISABILITAS || kasirData.NONTUNAI_DISABILITAS, 10) || 0, // 15. NONTUNAI__DISABILITAS
      parseInt(kasirData.MANUAL_UMUM, 10) || 0,                // 16. MANUAL_UMUM
      parseInt(kasirData.MANUAL_PELAJAR, 10) || 0,             // 17. MANUAL_PELAJAR
      parseInt(kasirData.MANUAL_BURUH, 10) || 0,               // 18. MANUAL_BURUH
      parseInt(kasirData.MANUAL_LANSIA, 10) || 0,              // 19. MANUAL_LANSIA
      parseInt(kasirData.MANUAL_VETERAN, 10) || 0,             // 20. MANUAL_VETERAN
      parseInt(kasirData.MANUAL_DISABILITAS, 10) || 0,         // 21. MANUAL_DISABILITAS
      parseInt(kasirData.TOTAL_PENUMPANG, 10) || 0,            // 22. TOTAL_PENUMPANG
      parseInt(kasirData.TOTAL_PENDAPATAN, 10) || 0,           // 23. TOTAL_PENDAPATAN
      kasirData.STATUS_VALIDASI || "TERVALIDASI",              // 24. STATUS_VALIDASI
      kasirData.KETERANGAN || "-",                             // 25. KETERANGAN
      kasirData.CREATED_AT || new Date().toLocaleString("id-ID"), // 26. CREATED_AT
      kasirData.CREATED_BY || body.petugasKasir || "-",        // 27. CREATED_BY
      kasirData.UPDATED_AT || new Date().toLocaleString("id-ID"), // 28. UPDATED_AT
      kasirData.UPDATED_BY || body.petugasKasir || "-"         // 29. UPDATED_BY
    ];

    sheetKasir.appendRow(rowKasir);

    // 4. Simpan ke DATA_LOST_FOUND jika ada laporan barang tertinggal
    var lfSaved = false;
    if (body.lostFoundData && body.lostFoundData.ID_BARANG) {
      lfSaved = simpanDataLostFound_(ss, body.lostFoundData, tanggal, idPerjalanan);
    }

    return jsonOut_({
      ok: true,
      status: "TERSIMPAN",
      idPerjalanan: idPerjalanan,
      lostFoundSaved: lfSaved
    });

  } catch (err) {
    return jsonOut_({ ok: false, error: "Gagal menyimpan Kasir: " + err.toString() });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Simpan Data Lost & Found
 */
function simpanDataLostFound_(ss, lf, tanggal, idPerjalanan) {
  try {
    var sheetLf = ss.getSheetByName("DATA_LOST_FOUND");
    if (!sheetLf) {
      sheetLf = ss.insertSheet("DATA_LOST_FOUND");
      var lfHeaders = [
        "ID_BARANG", "TANGGAL", "JAM", "ID_PERJALANAN", "ID_ARMADA", "RIT", "KORIDOR",
        "LOKASI_DITEMUKAN", "NMA_BARANG", "KATEGORI", "WARNA", "MEREK", "DESKRIPSI",
        "FOTO_1", "FOTO_2", "DITEMUKAN_OLEH", "PENERIMA_KASIR", "STATUS",
        "NAMA_PEMILIK", "NO_IDENTITAS", "NO_HP", "TANGGAL_DIAMBIL", "JAM_DIAMBIL", "PENERIMA_PENYERAHAN", "CATATAN"
      ];
      sheetLf.appendRow(lfHeaders);
      sheetLf.getRange(1, 1, 1, lfHeaders.length).setFontWeight("bold").setBackground("#e2e8f0");
      sheetLf.setFrozenRows(1);
    }

    sheetLf.appendRow([
      lf.ID_BARANG || ("LF_" + Date.now()),
      tanggal,
      lf.JAM || "",
      idPerjalanan,
      lf.ID_ARMADA || "",
      lf.RIT || "",
      lf.KORIDOR || "KOR01",
      lf.LOKASI_DITEMUKAN || "",
      lf.NMA_BARANG || "",
      lf.KATEGORI || "",
      lf.WARNA || "",
      lf.MEREK || "",
      lf.DESKRIPSI || "",
      lf.FOTO_1 || lf.foto1 || "-",
      lf.FOTO_2 || lf.foto2 || "-",
      lf.DITEMUKAN_OLEH || "",
      lf.PENERIMA_KASIR || "",
      lf.STATUS || "DI_KANTOR",
      lf.NAMA_PEMILIK || "-",
      lf.NO_IDENTITAS || "-",
      lf.NO_HP || "-",
      lf.TANGGAL_DIAMBIL || "-",
      lf.JAM_DIAMBIL || "-",
      lf.PENERIMA_PENYERAHAN || "-",
      lf.CATATAN || "-"
    ]);
    return true;
  } catch (e) {
    return false;
  }
}

/**
 * Pengecekan ID_PERJALANAN di database Kasir
 */
function cekIdPerjalananSudahAdaDiKasir_(idTarget) {
  try {
    var thn = new Date().getFullYear().toString();
    var bln = ("0" + (new Date().getMonth() + 1)).slice(-2);
    var namaBulan = thn + bln;
    var ss = getOrCreateSpreadsheetBulanan_("DB_KASIR_" + namaBulan, thn);
    var sheet = ss.getSheetByName("DATA_KASIR");
    if (!sheet) return false;
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][1] || "").trim() === idTarget) {
        return true;
      }
    }
  } catch (e) {}
  return false;
}

/**
 * Dapatkan atau buat Folder Tahun di dalam ID_FOLDER_PARENT,
 * lalu dapatkan atau buat File Spreadsheet Bulanan di dalamnya.
 */
function getOrCreateSpreadsheetBulanan_(namaFile, tahunStr) {
  var parentFolder = DriveApp.getFolderById(ID_FOLDER_PARENT);
  
  // 1. Cari atau buat Folder Tahun
  var yearFolders = parentFolder.getFoldersByName(tahunStr);
  var targetYearFolder = null;
  if (yearFolders.hasNext()) {
    targetYearFolder = yearFolders.next();
  } else {
    targetYearFolder = parentFolder.createFolder(tahunStr);
  }

  // 2. Cari atau buat File Spreadsheet Bulanan di Folder Tahun
  var files = targetYearFolder.getFilesByName(namaFile);
  if (files.hasNext()) {
    return SpreadsheetApp.open(files.next());
  }

  // Buat baru jika belum ada
  var newSs = SpreadsheetApp.create(namaFile);
  var fileInDrive = DriveApp.getFileById(newSs.getId());
  targetYearFolder.addFile(fileInDrive);
  DriveApp.getRootFolder().removeFile(fileInDrive);
  return newSs;
}

/**
 * Pastikan Sheet DATA_KASIR dan Header 29 Kolom Ada
 */
function getOrCreateSheetKasir_(ss) {
  var sheet = ss.getSheetByName("DATA_KASIR");
  if (!sheet) {
    sheet = ss.getSheets()[0];
    sheet.setName("DATA_KASIR");
  }

  if (sheet.getLastRow() === 0) {
    var headers = [
      "ID_KASIR_TRANSAKSI", "ID_PERJALANAN", "ID_LOKASI",
      "TUNAI_UMUM", "TUNAI_PELAJAR", "TUNAI_BURUH", "TUNAI_LANSIA", "TUNAI_VETERAN", "TUNAI_DISABILITAS",
      "NONTUNAI_UMUM", "NONTUNAI_PELAJAR", "NONTUNAI_BURUH", "NONTUNAI__LANSIA", "NONTUNAI__VETERAN", "NONTUNAI__DISABILITAS",
      "MANUAL_UMUM", "MANUAL_PELAJAR", "MANUAL_BURUH", "MANUAL_LANSIA", "MANUAL_VETERAN", "MANUAL_DISABILITAS",
      "TOTAL_PENUMPANG", "TOTAL_PENDAPATAN", "STATUS_VALIDASI", "KETERANGAN",
      "CREATED_AT", "CREATED_BY", "UPDATED_AT", "UPDATED_BY"
    ];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#e2e8f0");
    sheet.setFrozenRows(1);
  }

  return sheet;
}

function normalisasiTanggalHariIni_() {
  var d = new Date();
  var y = d.getFullYear();
  var m = ("0" + (d.getMonth() + 1)).slice(-2);
  var dt = ("0" + d.getDate()).slice(-2);
  return y + "-" + m + "-" + dt;
}
