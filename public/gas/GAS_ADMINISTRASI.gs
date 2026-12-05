/**
 * ============================================================================
 * TEMAN ANTENG - GOOGLE APPS SCRIPT DB_ADMINISTRASI (MASTER DATA & AUTH)
 * ============================================================================
 * ID FOLDER PARENT: 1KbBfIfthyR4BzIK00ncigm_yAtg5LNxq
 * ID SHEET ADMINISTRASI: 12J4ofv-nYpPYCYcL-cwrhsHafqSBanw01aAdWZAA1RY
 * 
 * FITUR:
 * 1. Menyediakan endpoint autentikasi akun & role seluruh pegawai (Timer, PPA, Pramujasa, Kasir, Admin, Koorlay).
 * 2. Mengakses dan memelihara data pegawai di spreadsheet DB_ADMINISTRASI (12J4ofv-nYpPYCYcL-cwrhsHafqSBanw01aAdWZAA1RY).
 * 3. Mengelola folder tahunan dan link antar database operasional di Google Drive.
 * ============================================================================
 */

var ID_FOLDER_PARENT = "1KbBfIfthyR4BzIK00ncigm_yAtg5LNxq";
var ID_SHEET_ADMINISTRASI = "12J4ofv-nYpPYCYcL-cwrhsHafqSBanw01aAdWZAA1RY";

/**
 * HELPER RESMI JSON OUTPUT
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
    var action = p.action || "users";

    if (action === "users") {
      var users = getDaftarPegawaiAdministrasi_();
      return jsonOut_({ ok: true, count: users.length, users: users });
    }

    if (action === "check_user" && p.username) {
      var user = cariPegawaiByUsername_(p.username);
      if (user) {
        return jsonOut_({ ok: true, found: true, user: user });
      } else {
        return jsonOut_({ ok: true, found: false, message: "Username tidak ditemukan." });
      }
    }

    return jsonOut_({
      ok: true,
      status: "DB_ADMINISTRASI GAS Aktif",
      folder: ID_FOLDER_PARENT,
      sheet: ID_SHEET_ADMINISTRASI
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: err.toString() });
  }
}

/**
 * POST Handler (Autentikasi & Absensi/Login)
 */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonOut_({ ok: false, error: "Payload kosong." });
    }

    var body = JSON.parse(e.postData.contents);
    var action = body.action || "login";

    if (action === "login") {
      var u = String(body.username || "").trim().toLowerCase();
      var p = String(body.password || "").trim();
      var peg = cariPegawaiByUsername_(u);

      if (!peg) {
        return jsonOut_({ ok: false, message: "Username atau Nama Pegawai tidak ditemukan." });
      }

      // Default password 1234 jika password di sheet kosong
      var passValid = (!peg.password || peg.password === "1234")
        ? (p === "1234" || p === peg.password)
        : (p === peg.password);

      if (!passValid) {
        return jsonOut_({ ok: false, message: "Password salah." });
      }

      if (peg.status && peg.status.toUpperCase() !== "AKTIF") {
        return jsonOut_({ ok: false, message: "Akun berstatus " + peg.status + " (tidak aktif)." });
      }

      return jsonOut_({
        ok: true,
        success: true,
        message: "Login berhasil",
        user: {
          username: peg.username,
          nama: peg.nama,
          role: peg.role,
          idJabatan: peg.idJabatan,
          koridor: peg.koridor,
          status: peg.status
        }
      });
    }

    return jsonOut_({ ok: false, error: "Aksi tidak dikenal: " + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: err.toString() });
  }
}

/**
 * Membaca data pegawai dari sheet DB_ADMINISTRASI
 */
function getDaftarPegawaiAdministrasi_() {
  var ss = SpreadsheetApp.openById(ID_SHEET_ADMINISTRASI);
  var sheet = ss.getSheets()[0];
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];

  // Cari baris header
  var headerIdx = 0;
  for (var r = 0; r < Math.min(values.length, 5); r++) {
    for (var c = 0; c < values[r].length; c++) {
      if (String(values[r][c]).toUpperCase().trim() === "USERNAME") {
        headerIdx = r;
        break;
      }
    }
  }

  var list = [];
  for (var i = headerIdx + 1; i < values.length; i++) {
    var row = values[i];
    var uname = String(row[1] || "").trim();
    if (!uname || uname.toUpperCase() === "USERNAME") continue;

    list.push({
      idJabatan: String(row[0] || "").trim(),
      username: uname,
      nip: String(row[2] || "").trim(),
      nama: String(row[3] || uname).trim(),
      koridor: String(row[4] || "KORIDOR PURWOKERTO-PURBALINGGA").trim(),
      role: String(row[5] || "").trim(),
      status: String(row[6] || "AKTIF").trim(),
      password: "1234"
    });
  }

  return list;
}

/**
 * Cari pegawai berdasarkan username
 */
function cariPegawaiByUsername_(uname) {
  var list = getDaftarPegawaiAdministrasi_();
  var uLower = uname.toLowerCase();
  for (var i = 0; i < list.length; i++) {
    if (list[i].username.toLowerCase() === uLower || list[i].nama.toLowerCase() === uLower) {
      return list[i];
    }
  }
  return null;
}
