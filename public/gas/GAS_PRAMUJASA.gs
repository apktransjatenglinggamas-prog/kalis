/**
 * ============================================================================
 * TEMAN ANTENG - GOOGLE APPS SCRIPT DATABASE PRAMUJASA
 * ============================================================================
 * ID FOLDER PARENT: 1KbBfIfthyR4BzIK00ncigm_yAtg5LNxq
 * ID SHEET ADMINISTRASI: 12J4ofv-nYpPYCYcL-cwrhsHafqSBanw01aAdWZAA1RY
 * 
 * FITUR:
 * 1. Mendefinisikan jsonOut_ di baris teratas (Mencegah ReferenceError: jsonOut_ is not defined).
 * 2. Otomatis membentuk Folder Tahun (misal: "2026") di dalam Folder Utama.
 * 3. Otomatis membentuk File Spreadsheet bulanan (misal: "DB_PRAMUJASA_202611") di dalam Folder Tahun.
 * 4. Otomatis membuat Tab "DATA_PRAMUJASA" (rekap per rit) dan "DETAIL_YYYYMMDD" (rincian per halte).
 * 5. Mapping kolom berbasis nama header (header-aware), sehingga rumus-rumus tambahan di DATA_PRAMUJASA
 *    TIDAK AKAN TERTAMPA / RUSAK saat data baru masuk.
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
    return jsonOut_({
      ok: true,
      status: "Pramujasa GAS aktif",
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
    return jsonOut_({ ok: false, error: "Server Pramujasa sibuk. Silakan coba lagi." });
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

    // 1. Dapatkan atau buat Spreadsheet DB_PRAMUJASA_YYYYMM di dalam Folder Tahun
    var ss = getOrCreateSpreadsheetBulanan_("DB_PRAMUJASA_" + namaBulan, tahun);

    var globalData = body.globalData || {};
    var idPerjalanan = String(globalData.ID_PERJALANAN || body.idPerjalanan || "").trim();

    if (!idPerjalanan) {
      return jsonOut_({ ok: false, error: "ID_PERJALANAN wajib diisi." });
    }

    // 2. Simpan Rekap Rit ke DATA_PRAMUJASA
    var sheetGlobal = getOrCreateSheetGlobalPramujasa_(ss);
    var isDuplicate = simpanHeaderAwareDataPramujasa_(sheetGlobal, globalData, idPerjalanan);
    if (isDuplicate) {
      return jsonOut_({
        ok: false,
        duplicate: true,
        error: "ID_PERJALANAN " + idPerjalanan + " SUDAH ADA di DATA_PRAMUJASA."
      });
    }

    // 3. Simpan Rincian Halte ke Tab DETAIL_YYYYMMDD
    var tglCompact = tanggal.replace(/-/g, "");
    var sheetDetailName = body.sheetDetail || ("DETAIL_" + tglCompact);
    var sheetDetail = getOrCreateSheetDetailPramujasa_(ss, sheetDetailName);
    var detailCount = 0;

    if (body.detailList && Array.isArray(body.detailList)) {
      detailCount = simpanDetailHaltePramujasa_(sheetDetail, body.detailList, idPerjalanan, tanggal);
    }

    return jsonOut_({
      ok: true,
      status: "TERSIMPAN",
      idPerjalanan: idPerjalanan,
      detailTersimpan: detailCount
    });

  } catch (err) {
    return jsonOut_({ ok: false, error: "Gagal menyimpan Pramujasa: " + err.toString() });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Simpan Data Rekap ke DATA_PRAMUJASA dengan Header-Aware Mapping
 * (Tidak merusak kolom rumus di Google Sheets)
 */
function simpanHeaderAwareDataPramujasa_(sheet, globalData, idPerjalanan) {
  var data = sheet.getDataRange().getValues();
  if (data.length > 1) {
    var idColIdx = 1; // Default kolom B
    for (var c = 0; c < data[0].length; c++) {
      if (String(data[0][c]).toUpperCase().trim() === "ID_PERJALANAN") {
        idColIdx = c;
        break;
      }
    }
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][idColIdx] || "").trim() === idPerjalanan) {
        return true; // Duplikat
      }
    }
  }

  var headers = data[0];
  var newRow = new Array(headers.length);

  for (var j = 0; j < headers.length; j++) {
    var h = String(headers[j]).toUpperCase().trim();
    if (h === "ID_PRAMUJASA_TRANSAKSI") newRow[j] = globalData.ID_PRAMUJASA_TRANSAKSI || ("PJT_" + Date.now());
    else if (h === "ID_PERJALANAN") newRow[j] = idPerjalanan;
    else if (h === "ID_PRAMUJASA" || h === "PRAMUJASA") newRow[j] = globalData.ID_PRAMUJASA || globalData.PRAMUJASA || "-";
    else if (h === "ID_PRAMUDI" || h === "PRAMUDI") newRow[j] = globalData.PRAMUDI || globalData.ID_PRAMUDI || "-";
    else if (h === "SHIFT") newRow[j] = globalData.SHIFT || "SHIFT 1";
    else if (h === "ID_LOKASI") newRow[j] = globalData.ID_LOKASI || "-";
    else if (h === "JAM_TIBA") newRow[j] = globalData.JAM_TIBA || "-";
    else if (h === "TOTAL_PNP_NAIK") newRow[j] = parseInt(globalData.TOTAL_PNP_NAIK, 10) || 0;
    else if (h === "TOTAL_PNP_TURUN") newRow[j] = parseInt(globalData.TOTAL_PNP_TURUN, 10) || 0;
    else if (h === "TOTAL_TUNAI") newRow[j] = parseInt(globalData.TOTAL_TUNAI, 10) || 0;
    else if (h === "TOTAL_NON_TUNAI") newRow[j] = parseInt(globalData.TOTAL_NON_TUNAI, 10) || 0;
    else if (h === "TOTAL_MANUAL") newRow[j] = parseInt(globalData.TOTAL_MANUAL, 10) || 0;
    else if (h === "STATUS_VALIDASI") newRow[j] = globalData.STATUS_VALIDASI || "TERVALIDASI";
    else if (h === "CREATED_AT") newRow[j] = globalData.CREATED_AT || new Date().toLocaleString("id-ID");
    else if (h === "CREATED_BY") newRow[j] = globalData.CREATED_BY || "-";
    else if (h === "KETERANGAN") newRow[j] = globalData.KETERANGAN || "-";
    else if (h === "UPDATED_AT") newRow[j] = globalData.UPDATED_AT || new Date().toLocaleString("id-ID");
    else if (h === "UPDATED_BY") newRow[j] = globalData.UPDATED_BY || "-";
    else {
      // Jika kolom formula tambahan (misal Total, Selisih, Setoran), biarkan kosong agar formula baris tetap berlaku
      newRow[j] = "";
    }
  }

  sheet.appendRow(newRow);
  return false;
}

/**
 * Simpan Rincian Halte ke Tab DETAIL_YYYYMMDD
 */
function simpanDetailHaltePramujasa_(sheet, detailList, idPerjalanan, tanggal) {
  var count = 0;
  for (var i = 0; i < detailList.length; i++) {
    var d = detailList[i];
    var rincianTunai = d.rincianTunai || {};
    var rincianNon = d.rincianNonTunai || {};
    var rincianMan = d.rincianManual || {};

    var row = [
      d.idDetail || ("DTL_" + idPerjalanan + "_" + (i + 1)), // 1. ID_DETAIL
      idPerjalanan,                                          // 2. ID_PERJALANAN
      tanggal,                                               // 3. TANGGAL
      d.idHalte || "",                                       // 4. ID_HALTE
      d.namaHalte || "",                                     // 5. NAMA_HALTE
      d.jamTiba || "",                                       // 6. JAM_TIBA
      parseInt(rincianTunai.umum, 10) || 0,                 // 7. TUNAI_UMUM
      parseInt(rincianTunai.pelajar, 10) || 0,              // 8. TUNAI_PELAJAR
      parseInt(rincianTunai.buruh, 10) || 0,                // 9. TUNAI_BURUH
      parseInt(rincianTunai.lansia, 10) || 0,               // 10. TUNAI_LANSIA
      parseInt(rincianTunai.disabilitas, 10) || 0,          // 11. TUNAI_DISABILITAS
      parseInt(rincianTunai.veteran, 10) || 0,              // 12. TUNAI_VETERAN
      parseInt(rincianNon.umum, 10) || 0,                   // 13. NONTUNAI_UMUM
      parseInt(rincianNon.pelajar, 10) || 0,                // 14. NONTUNAI_PELAJAR
      parseInt(rincianNon.buruh, 10) || 0,                  // 15. NONTUNAI_BURUH
      parseInt(rincianNon.lansia, 10) || 0,                 // 16. NONTUNAI_LANSIA
      parseInt(rincianNon.disabilitas, 10) || 0,            // 17. NONTUNAI_DISABILITAS
      parseInt(rincianNon.veteran, 10) || 0,                // 18. NONTUNAI_VETERAN
      parseInt(rincianMan.umum, 10) || 0,                   // 19. MANUAL_UMUM
      parseInt(rincianMan.pelajar, 10) || 0,                // 20. MANUAL_PELAJAR
      parseInt(rincianMan.buruh, 10) || 0,                  // 21. MANUAL_BURUH
      parseInt(rincianMan.lansia, 10) || 0,                 // 22. MANUAL_LANSIA
      parseInt(rincianMan.disabilitas, 10) || 0,            // 23. MANUAL_DISABILITAS
      parseInt(rincianMan.veteran, 10) || 0,                // 24. MANUAL_VETERAN
      parseInt(d.penumpangNaik, 10) || 0,                   // 25. TOTAL_NAIK_HALTE
      parseInt(d.penumpangTurun, 10) || 0,                  // 26. TOTAL_TURUN_HALTE
      parseInt(d.transit, 10) || 0,                         // 27. TRANSIT
      parseInt(d.ppt, 10) || 0,                             // 28. PPT
      d.keterangan || "-",                                  // 29. KETERANGAN
      d.petugas || "-",                                     // 30. PETUGAS
      d.waktuKirim || new Date().toLocaleString("id-ID")    // 31. WAKTU_KIRIM
    ];

    sheet.appendRow(row);
    count++;
  }
  return count;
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
 * Pastikan Sheet DATA_PRAMUJASA dan Header 17 Kolom Ada
 */
function getOrCreateSheetGlobalPramujasa_(ss) {
  var sheet = ss.getSheetByName("DATA_PRAMUJASA");
  if (!sheet) {
    sheet = ss.getSheets()[0];
    sheet.setName("DATA_PRAMUJASA");
  }

  if (sheet.getLastRow() === 0) {
    var headers = [
      "ID_PRAMUJASA_TRANSAKSI", "ID_PERJALANAN", "ID_PRAMUJASA", "SHIFT",
      "ID_LOKASI", "JAM_TIBA", "TOTAL_PNP_NAIK", "TOTAL_PNP_TURUN",
      "TOTAL_TUNAI", "TOTAL_NON_TUNAI", "TOTAL_MANUAL", "STATUS_VALIDASI",
      "CREATED_AT", "CREATED_BY", "KETERANGAN", "UPDATED_AT", "UPDATED_BY"
    ];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#e2e8f0");
    sheet.setFrozenRows(1);
  }

  return sheet;
}

/**
 * Pastikan Sheet DETAIL_YYYYMMDD Ada
 */
function getOrCreateSheetDetailPramujasa_(ss, sheetName) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    var headers = [
      "ID_DETAIL", "ID_PERJALANAN", "TANGGAL", "ID_HALTE", "NAMA_HALTE", "JAM_TIBA",
      "TUNAI_UMUM", "TUNAI_PELAJAR", "TUNAI_BURUH", "TUNAI_LANSIA", "TUNAI_DISABILITAS", "TUNAI_VETERAN",
      "NONTUNAI_UMUM", "NONTUNAI_PELAJAR", "NONTUNAI_BURUH", "NONTUNAI_LANSIA", "NONTUNAI_DISABILITAS", "NONTUNAI_VETERAN",
      "MANUAL_UMUM", "MANUAL_PELAJAR", "MANUAL_BURUH", "MANUAL_LANSIA", "MANUAL_DISABILITAS", "MANUAL_VETERAN",
      "TOTAL_NAIK_HALTE", "TOTAL_TURUN_HALTE", "TRANSIT", "PPT",
      "KETERANGAN", "PETUGAS", "WAKTU_KIRIM"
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
