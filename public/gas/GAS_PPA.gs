/**
 * ============================================================================
 * TEMAN ANTENG - GOOGLE APPS SCRIPT DATABASE PPA (PENGAWAS PENUMPANG ARMADA)
 * ============================================================================
 * ID FOLDER PARENT: 1KbBfIfthyR4BzIK00ncigm_yAtg5LNxq
 * ID SHEET ADMINISTRASI: 12J4ofv-nYpPYCYcL-cwrhsHafqSBanw01aAdWZAA1RY
 * 
 * FITUR:
 * 1. Mendefinisikan jsonOut_ di baris teratas (Mencegah ReferenceError: jsonOut_ is not defined).
 * 2. Otomatis membentuk Folder Tahun (misal: "2026") di dalam Folder Utama.
 * 3. Otomatis membentuk File Spreadsheet bulanan (misal: "DB_PPA_202611") di dalam Folder Tahun.
 * 4. Otomatis membuat Tab "DATA_PPA" beserta 16 kolom header baku.
 * 5. Mengirimkan dan mensinkronkan data validasi PPA ke Database Timer (DB_TIMER_YYYYMM).
 * 6. Menolak duplikat ID_PERJALANAN + POS + ARAH.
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
      status: "PPA GAS aktif",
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
    return jsonOut_({ ok: false, error: "Server PPA sibuk. Silakan coba lagi." });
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

    // 1. Dapatkan atau buat Spreadsheet DB_PPA_YYYYMM di dalam Folder Tahun
    var ss = getOrCreateSpreadsheetBulanan_("DB_PPA_" + namaBulan, tahun);
    var sheet = getOrCreateSheetPpa_(ss);

    var idPerjalanan = String(body.idPerjalanan || "").trim();
    var pos = String(body.pos || body.posPPA || "").trim();
    var arah = String(body.arah || "").trim();
    if (!arah) {
      var upPos = pos.toUpperCase();
      if (upPos.indexOf("BK_BP") !== -1 || upPos.endsWith("_BP")) arah = "BP";
      else if (upPos.indexOf("BP_BK") !== -1 || upPos.endsWith("_BK")) arah = "BK";
    }

    if (!idPerjalanan || !pos) {
      return jsonOut_({ ok: false, error: "ID_PERJALANAN dan POS wajib diisi." });
    }

    // 2. Cek Duplikat ID_PERJALANAN + POS (+ ARAH)
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      var exTanggal = String(data[i][0] || "").trim();
      var exId = String(data[i][1] || "").trim();
      var exPos = String(data[i][2] || "").trim();
      var exArah = String(data[i][4] || "").trim(); // kolom E arah
      if (exTanggal === tanggal && exId === idPerjalanan && exPos === pos) {
        if (!arah || !exArah || exArah === arah) {
          return jsonOut_({
            ok: false,
            duplicate: true,
            error: "ID_PERJALANAN " + idPerjalanan + " pada POS " + pos + " SUDAH ADA di database PPA."
          });
        }
      }
    }

    // 3. Susun 16 Kolom Baris PPA
    var waktuKirim = body.waktuKirim || new Date().toLocaleString("id-ID");
    var rowData = [
      tanggal,                                     // 1. TANGGAL
      idPerjalanan,                                // 2. ID_PERJALANAN
      pos,                                         // 3. POS
      body.jamTiba || body.jamTibaPos || "",       // 4. JAM_TIBA
      arah,                                        // 5. AKTUAL / ARAH
      body.waktuTempuhKePos || "",                 // 6. WAKTU_TEMPUH_KE_POS
      body.headwayPos || "",                       // 7. HEADWAY_POS
      parseInt(body.all, 10) || parseInt(body.allPnp, 10) || 0, // 8. ALL
      parseInt(body.naik, 10) || parseInt(body.pnpNaik, 10) || 0, // 9. NAIK
      parseInt(body.turun, 10) || parseInt(body.pnpTurun, 10) || 0, // 10. TURUN
      body.keterangan || body.ket || "-",          // 11. KETERANGAN
      body.petugas || "-",                         // 12. PETUGAS
      body.koridor || "KOR01",                     // 13. KORIDOR
      body.noLambung || "",                        // 14. ARMADA
      body.rit || "",                              // 15. RIT
      waktuKirim                                   // 16. WAKTU_KIRIM
    ];

    sheet.appendRow(rowData);

    // 4. SINKRONISASI KE DATABASE TIMER (DB_TIMER_YYYYMM di Google Drive)
    var timerSyncHasil = sinkronisasiKeDbTimer_(tahun, namaBulan, body);

    return jsonOut_({
      ok: true,
      status: "TERSIMPAN",
      idPerjalanan: idPerjalanan,
      pos: pos,
      sinkronTimer: timerSyncHasil
    });

  } catch (err) {
    return jsonOut_({ ok: false, error: "Gagal menyimpan PPA: " + err.toString() });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * SINKRONISASI KE DATABASE TIMER
 * Menemukan file DB_TIMER_YYYYMM di folder tahun dan mencatat log kedatangan PPA
 */
function sinkronisasiKeDbTimer_(tahun, namaBulan, ppaBody) {
  try {
    var parentFolder = DriveApp.getFolderById(ID_FOLDER_PARENT);
    var yearFolders = parentFolder.getFoldersByName(tahun);
    if (!yearFolders.hasNext()) return false;
    var yf = yearFolders.next();

    var timerFiles = yf.getFilesByName("DB_TIMER_" + namaBulan);
    if (!timerFiles.hasNext()) return false;

    var ssTimer = SpreadsheetApp.open(timerFiles.next());
    var sheetPpaLog = ssTimer.getSheetByName("LOG_PPA_TIMER");
    if (!sheetPpaLog) {
      sheetPpaLog = ssTimer.insertSheet("LOG_PPA_TIMER");
      sheetPpaLog.appendRow([
        "TANGGAL", "ID_PERJALANAN", "POS", "JAM_TIBA_POS", "AKTUAL_TIMER",
        "WAKTU_TEMPUH", "HEADWAY", "ALL_PNP", "NAIK", "TURUN", "PETUGAS_PPA", "WAKTU_KIRIM"
      ]);
      sheetPpaLog.getRange(1, 1, 1, 12).setFontWeight("bold").setBackground("#e2e8f0");
    }

    sheetPpaLog.appendRow([
      ppaBody.tanggal || "",
      ppaBody.idPerjalanan || "",
      ppaBody.pos || "",
      ppaBody.jamTiba || "",
      ppaBody.aktual || "",
      ppaBody.waktuTempuhKePos || "",
      ppaBody.headwayPos || "",
      ppaBody.all || 0,
      ppaBody.naik || 0,
      ppaBody.turun || 0,
      ppaBody.petugas || "",
      ppaBody.waktuKirim || new Date().toLocaleString("id-ID")
    ]);
    return true;
  } catch (e) {
    return false;
  }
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
 * Pastikan Sheet DATA_PPA dan Header 16 Kolom Ada
 */
function getOrCreateSheetPpa_(ss) {
  var sheet = ss.getSheetByName("DATA_PPA");
  if (!sheet) {
    sheet = ss.getSheets()[0];
    sheet.setName("DATA_PPA");
  }

  if (sheet.getLastRow() === 0) {
    var headers = [
      "TANGGAL", "ID_PERJALANAN", "POS", "JAM_TIBA", "AKTUAL",
      "WAKTU_TEMPUH_KE_POS", "HEADWAY_POS", "ALL", "NAIK", "TURUN",
      "KETERANGAN", "PETUGAS", "KORIDOR", "ARMADA", "RIT", "WAKTU_KIRIM"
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
