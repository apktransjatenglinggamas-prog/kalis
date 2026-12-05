/**
 * ============================================================================
 * TEMAN ANTENG - GOOGLE APPS SCRIPT DATABASE TIMER
 * ============================================================================
 * ID FOLDER PARENT: 1KbBfIfthyR4BzIK00ncigm_yAtg5LNxq
 * ID SHEET ADMINISTRASI: 12J4ofv-nYpPYCYcL-cwrhsHafqSBanw01aAdWZAA1RY
 * 
 * FITUR:
 * 1. Otomatis membentuk Folder Tahun (misal: "2026") di dalam Folder Utama.
 * 2. Otomatis membentuk File Spreadsheet perbulan (misal: "DB_TIMER_202611") di dalam Folder Tahun.
 * 3. Otomatis membuat Tab "DATA_TIMER" beserta 16 kolom header baku.
 * 4. Kolom "Selisih_Menit" DIHITUNG OTOMATIS secara presisi (integer menit bertanda),
 *    sehingga TIDAK AKAN PERNAH menghasilkan ERROR (#VALUE!, #REF!, #NAME?) di Google Sheets.
 * 5. Menerima kiriman dari Modul Timer dan sinkronisasi validasi dari Modul PPA.
 * ============================================================================
 */

var ID_FOLDER_PARENT = "1KbBfIfthyR4BzIK00ncigm_yAtg5LNxq";
var ID_SHEET_ADMINISTRASI = "12J4ofv-nYpPYCYcL-cwrhsHafqSBanw01aAdWZAA1RY";

/**
 * HELPER RESMI JSON OUTPUT (Mencegah ReferenceError: jsonOut_ is not defined)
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

    if (action === "master") {
      return jsonOut_({
        ok: true,
        status: "Master Timer aktif",
        folderParent: ID_FOLDER_PARENT,
        sheetAdministrasi: ID_SHEET_ADMINISTRASI
      });
    }

    if (p.idPerjalanan) {
      var idTarget = String(p.idPerjalanan).trim();
      var rec = cariTimerRecordById_(idTarget);
      if (rec) {
        return jsonOut_({ ok: true, found: true, data: rec });
      } else {
        return jsonOut_({ ok: true, found: false, message: "ID_PERJALANAN belum ada di DB_TIMER" });
      }
    }

    return jsonOut_({
      ok: true,
      status: "Timer GAS aktif",
      folder: ID_FOLDER_PARENT,
      sheet: ID_SHEET_ADMINISTRASI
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
    return jsonOut_({ ok: false, error: "Server sibuk. Silakan coba kirim lagi." });
  }

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonOut_({ ok: false, error: "Payload kosong." });
    }

    var body = JSON.parse(e.postData.contents);
    var action = body.action || "saveTimer";

    // 1. JIKA REQUEST DARI MODUL PPA (Sinkronisasi PPA ke Database Timer)
    if (action === "savePpa") {
      var resPpa = prosesSimpanPpaKeTimer_(body);
      return jsonOut_(resPpa);
    }

    // 2. REQUEST SIMPAN DATA DARI MODUL TIMER
    var resTimer = prosesSimpanTimer_(body);
    return jsonOut_(resTimer);

  } catch (err) {
    return jsonOut_({ ok: false, error: "Gagal memproses data Timer: " + err.toString() });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Logika Simpan Data Timer
 */
function prosesSimpanTimer_(data) {
  var tanggal = data.tanggal || normalisasiTanggalHariIni_();
  var tahun = tanggal.split("-")[0] || "2026";
  var bulanAngka = tanggal.split("-")[1] || "01";
  var namaBulan = tahun + ("0" + bulanAngka).slice(-2); // misal "202611"

  // Dapatkan File Spreadsheet Bulanan di dalam Folder Tahun
  var ss = getOrCreateSpreadsheetBulanan_("DB_TIMER_" + namaBulan, tahun);
  var sheet = getOrCreateSheetTimer_(ss);

  var idPerjalanan = String(data.idPerjalanan || "").trim();
  if (!idPerjalanan) {
    return { ok: false, error: "ID_PERJALANAN tidak boleh kosong." };
  }

  // Cek Duplikat ID_PERJALANAN di Sheet DATA_TIMER
  var dataRange = sheet.getDataRange().getValues();
  for (var i = 1; i < dataRange.length; i++) {
    var existingId = String(dataRange[i][2] || "").trim(); // Kolom C = ID_PERJALANAN
    if (existingId === idPerjalanan) {
      return { ok: false, duplicate: true, message: "ID_PERJALANAN " + idPerjalanan + " SUDAH ADA di database Timer." };
    }
  }

  // Hitung Selisih_Menit (Integer bertanda: Positif = Telat, Negatif = Lebih Awal, 0 = Tepat Waktu)
  var jadwal = String(data.jadwal || "").trim();
  var aktual = String(data.aktual || "").trim();
  var selisihMenit = 0;
  if (data.selisihMenit !== undefined && data.selisihMenit !== null) {
    selisihMenit = parseInt(data.selisihMenit, 10) || 0;
  } else {
    selisihMenit = hitungSelisihMenitSafe_(jadwal, aktual);
  }

  // Susun 16 Kolom Sesuai Header Baku DATA_TIMER
  var rowData = [
    tanggal,                                        // 1. TANGGAL_OPERASIONAL
    data.idTransaksi || (idPerjalanan + "-T" + Date.now()), // 2. ID_TIMER_TRANSAKSI
    idPerjalanan,                                   // 3. ID_PERJALANAN
    data.petugas || "-",                            // 4. ID_TIMER (Nama Petugas)
    data.terminal || "-",                           // 5. ID_LOKASI_TIMER (Terminal)
    aktual,                                         // 6. JAM_TIBA_AKTUAL
    jadwal,                                         // 7. JADWAL_BERANGKAT
    aktual,                                         // 8. JAM_BERANGKAT_AKTUAL
    selisihMenit,                                   // 9. Selisih_Menit (ANGKA INTEGER BERSIH, ANTI-ERROR)
    parseInt(data.pnpNaik, 10) || 0,                // 10. TOTAL_PENUMPANG
    parseInt(data.pnpTransit, 10) || 0,             // 11. PENUMPAMG_TRANSIT
    parseInt(data.pnpTurun, 10) || 0,               // 12. PENUMPANG_TURUN
    data.kendala || "-",                            // 13. ID_KENDALA
    data.catatan || data.keterangan || "-",         // 14. KETERANGAN
    data.status || "PENDING",                       // 15. STATUS_VALIDASI
    0                                               // 16. WAKTU_TEMPUH
  ];

  sheet.appendRow(rowData);
  return { ok: true, status: "TERSIMPAN", idPerjalanan: idPerjalanan, selisihMenit: selisihMenit };
}

/**
 * Simpan/Update Validasi PPA ke Database Timer
 */
function prosesSimpanPpaKeTimer_(ppaData) {
  var tanggal = ppaData.tanggal || normalisasiTanggalHariIni_();
  var tahun = tanggal.split("-")[0] || "2026";
  var bulanAngka = tanggal.split("-")[1] || "01";
  var namaBulan = tahun + ("0" + bulanAngka).slice(-2);

  var ss = getOrCreateSpreadsheetBulanan_("DB_TIMER_" + namaBulan, tahun);
  
  // Pastikan ada sheet log PPA di dalam DB_TIMER
  var sheetPpa = ss.getSheetByName("LOG_PPA_TIMER");
  if (!sheetPpa) {
    sheetPpa = ss.insertSheet("LOG_PPA_TIMER");
    sheetPpa.appendRow([
      "TANGGAL", "ID_PERJALANAN", "POS", "JAM_TIBA_POS", "AKTUAL_TIMER",
      "WAKTU_TEMPUH", "HEADWAY", "ALL_PNP", "NAIK", "TURUN", "PETUGAS_PPA", "WAKTU_KIRIM"
    ]);
  }

  sheetPpa.appendRow([
    ppaData.tanggal || "",
    ppaData.idPerjalanan || "",
    ppaData.pos || "",
    ppaData.jamTiba || "",
    ppaData.aktual || "",
    ppaData.waktuTempuhKePos || "",
    ppaData.headwayPos || "",
    ppaData.all || 0,
    ppaData.naik || 0,
    ppaData.turun || 0,
    ppaData.petugas || "",
    ppaData.waktuKirim || new Date().toLocaleString("id-ID")
  ]);

  return { ok: true, status: "PPA_TERSIMPAN_DI_TIMER", idPerjalanan: ppaData.idPerjalanan };
}

/**
 * Cari Record Timer berdasarkan ID_PERJALANAN
 */
function cariTimerRecordById_(idTarget) {
  try {
    var thn = new Date().getFullYear().toString();
    var bln = ("0" + (new Date().getMonth() + 1)).slice(-2);
    var namaBulan = thn + bln;
    var ss = getOrCreateSpreadsheetBulanan_("DB_TIMER_" + namaBulan, thn);
    var sheet = ss.getSheetByName("DATA_TIMER");
    if (!sheet) return null;
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][2] || "").trim() === idTarget) {
        return {
          idPerjalanan: data[i][2],
          tanggal: data[i][0],
          petugas: data[i][3],
          terminal: data[i][4],
          jadwal: data[i][6],
          aktual: data[i][7],
          selisihMenit: data[i][8],
          pnpNaik: data[i][9],
          pnpTransit: data[i][10],
          pnpTurun: data[i][11]
        };
      }
    }
  } catch (e) {}
  return null;
}

/**
 * Hitung Selisih Menit Safe (Integer signed: Aktual - Jadwal)
 */
function hitungSelisihMenitSafe_(jadwal, aktual) {
  if (!jadwal || !aktual) return 0;
  var parseToMin = function(timeStr) {
    var cleaned = String(timeStr).replace(".", ":").trim();
    var parts = cleaned.split(":");
    if (parts.length < 2) return null;
    var h = parseInt(parts[0], 10);
    var m = parseInt(parts[1], 10);
    if (isNaN(h) || isNaN(m)) return null;
    return h * 60 + m;
  };

  var mJd = parseToMin(jadwal);
  var mAk = parseToMin(aktual);
  if (mJd === null || mAk === null) return 0;

  var diff = mAk - mJd;
  if (diff < -720) diff += 1440;
  else if (diff > 720) diff -= 1440;
  return diff;
}

/**
 * OTOMATIS: Dapatkan atau buat Folder Tahun di dalam ID_FOLDER_PARENT,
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
 * Pastikan Sheet DATA_TIMER dan Header 16 Kolom Ada
 */
function getOrCreateSheetTimer_(ss) {
  var sheet = ss.getSheetByName("DATA_TIMER");
  if (!sheet) {
    sheet = ss.getSheets()[0];
    sheet.setName("DATA_TIMER");
  }

  if (sheet.getLastRow() === 0) {
    var headers = [
      "TANGGAL_OPERASIONAL", "ID_TIMER_TRANSAKSI", "ID_PERJALANAN", "ID_TIMER",
      "ID_LOKASI_TIMER", "JAM_TIBA_AKTUAL", "JADWAL_BERANGKAT", "JAM_BERANGKAT_AKTUAL",
      "Selisih_Menit", "TOTAL_PENUMPANG", "PENUMPAMG_TRANSIT", "PENUMPANG_TURUN",
      "ID_KENDALA", "KETERANGAN", "STATUS_VALIDASI", "WAKTU_TEMPUH"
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
