# PANDUAN REVISI LENGKAP & RUMUS GOOGLE SHEETS TEMAN ANTENG

Dokumen ini berisi perbaikan tuntas untuk 5 poin yang dilaporkan:
1. **Format rumus pada database Pramujasa sheet `DATA_PRAMUJASA` (Bebas ERROR).**
2. **Format rumus pada database Timer sheet `DATA_TIMER` kolom `Selisih_Menit` (Bebas ERROR).**
3. **Modul PPA berhasil kirim ke database Timer dan otomatis membentuk Folder Tahun serta File Perbulan.**
4. **Modul Kasir berhasil kirim ke database Kasir dan otomatis membentuk Folder Tahun serta File Perbulan.**
5. **Revisi Database `DB_ADMINISTRASI` dengan Folder ID `1KbBfIfthyR4BzIK00ncigm_yAtg5LNxq` dan Sheet ID `12J4ofv-nYpPYCYcL-cwrhsHafqSBanw01aAdWZAA1RY`.**

---

## 1. RUMUS BEBAS ERROR PADA SHEET `DATA_PRAMUJASA`

### Mengapa sebelumnya muncul `#VALUE!`, `#REF!`, atau `#ERROR!`?
1. **Pemisah Argumen Lokal**: Google Sheets berbahasa Indonesia memakai titik koma (`;`). Jika ditempel dengan koma (`,`), sheet akan menghasilkan `#ERROR! (Formula parse error)`.
2. **Penjumlahan Teks/Kosong**: Kolom hasil impor terkadang berupa string kosong `""`, sehingga operasi `+` langsung menghasilkan `#VALUE!`.
3. **Pencarian `#N/A`**: Fungsi `VLOOKUP` yang tidak menemukan data belum dibungkus `IFERROR`.

### Rumus Siap Pakai di Sheet `DATA_PRAMUJASA` (Baris 2):

#### A. Total Penumpang (Naik)
Jika ingin kolom tambahan Total Penumpang dihitung dari rincian Tunai + Non-Tunai + Manual:
- **Google Sheets Indonesia (Titik Koma `;`)**:
  ```excel
  =IFERROR(N(I2) + N(J2) + N(K2); 0)
  ```
- **Google Sheets English (Koma `,`)**:
  ```excel
  =IFERROR(N(I2) + N(J2) + N(K2), 0)
  ```
*(Fungsi `N(...)` memastikan nilai teks atau kosong otomatis dikonversi jadi angka `0` tanpa error).*

#### B. Selisih Penumpang (Naik vs Turun)
- **Google Sheets Indonesia (Titik Koma `;`)**:
  ```excel
  =IFERROR(N(G2) - N(H2); 0)
  ```
- **Google Sheets English (Koma `,`)**:
  ```excel
  =IFERROR(N(G2) - N(H2), 0)
  ```

#### C. Total Nominal Pendapatan Setoran Pramujasa (Jika menggunakan tarif flat Rp 5.000)
- **Google Sheets Indonesia (Titik Koma `;`)**:
  ```excel
  =IFERROR((N(I2) * 5000) + (N(J2) * 5000); 0)
  ```

#### D. Lookup Nama Pramudi Otomatis dari Master Jadwal / Operasional
- **Google Sheets Indonesia (Titik Koma `;`)**:
  ```excel
  =IFERROR(VLOOKUP(B2; DATA_OPERASIONAL!A:Z; 10; FALSE); "-")
  ```

#### E. Rumus Otomatis 1 Kolom Penuh (ARRAYFORMULA) di Baris 1 Header
Letakkan di sel header (misal sel `R1`) agar otomatis mengisi seluruh baris ke bawah tanpa perlu drag rumus:
```excel
=ARRAYFORMULA(IF(ROW(A:A)=1; "TOTAL_PNP_HITUNG"; IFERROR(IF(A:A=""; ""; N(I:I) + N(J:J) + N(K:K)); 0)))
```

---

## 2. RUMUS BEBAS ERROR PADA SHEET `DATA_TIMER` (KOLOM `Selisih_Menit`)

### Penyebab Error pada `Selisih_Menit`:
Data jam dari aplikasi berupa string teks `"05:15"`. Pengurangan langsung `=H2-G2` gagal `#VALUE!` jika salah satu jam kosong atau format pemisah jam titik `.` bukan titik dua `:`.

### Rumus Anti-Error untuk Kolom `Selisih_Menit` di Baris 2:
- Kolom `G` = `JADWAL_BERANGKAT` (TimeTable)
- Kolom `H` = `JAM_BERANGKAT_AKTUAL` (Aktual)

#### Rumus Versi Indonesia (Titik Koma `;`):
```excel
=IFERROR(IF(OR(G2=""; H2=""; G2="-"; H2="-"); 0; ROUND((TIMEVALUE(SUBSTITUTE(TEXT(H2; "hh:mm"); "."; ":")) - TIMEVALUE(SUBSTITUTE(TEXT(G2; "hh:mm"); "."; ":"))) * 1440)); 0)
```

#### Rumus Versi English (Koma `,`):
```excel
=IFERROR(IF(OR(G2="", H2="", G2="-", H2="-"), 0, ROUND((TIMEVALUE(SUBSTITUTE(TEXT(H2, "hh:mm"), ".", ":")) - TIMEVALUE(SUBSTITUTE(TEXT(G2, "hh:mm"), ".", ":"))) * 1440)), 0)
```

#### Rumus ARRAYFORMULA Otomatis di Sel `I1` (Header `Selisih_Menit`):
Cukup paste rumus ini di sel `I1` (header), seluruh baris ke bawah otomatis terhitung tanpa perlu tarik rumus:
```excel
=ARRAYFORMULA(IF(ROW(A:A)=1; "Selisih_Menit"; IFERROR(IF(OR(G:G=""; H:H=""); ""; ROUND((TIMEVALUE(SUBSTITUTE(TEXT(H:H; "hh:mm"); "."; ":")) - TIMEVALUE(SUBSTITUTE(TEXT(G:G; "hh:mm"); "."; ":"))) * 1440)); 0)))
```

*Catatan: Modul Timer pada aplikasi TEMAN ANTENG kini juga otomatis mengirimkan angka `selisihMenit` yang dihitung langsung oleh aplikasi, sehingga kolom ini juga terisi nilai angka asli.*

---

## 3. MODUL PPA & SINKRONISASI KE DATABASE TIMER

### Solusi yang Diimplementasikan:
1. **Pengiriman Ganda**: Saat petugas PPA menekan tombol simpan, data otomatis dikirim ke:
   - Web App `API_PPA` (Database PPA).
   - Web App `API_TIMER` (Database Timer) dengan payload `{ action: 'savePpa', ... }`.
2. **Penyebab Gagal Kirim Sebelumnya**:
   Pada Apps Script PPA lama, fungsi output `jsonOut_` belum dideklarasikan (`ReferenceError: jsonOut_ is not defined`), sehingga Google Apps Script mengembalikan halaman error 500 HTML.
   Script baru pada `public/gas/GAS_PPA.gs` telah dilengkapi `jsonOut_` di baris teratas.
3. **Struktur Folder Google Drive Otomatis**:
   - Folder Utama: `1KbBfIfthyR4BzIK00ncigm_yAtg5LNxq`
   - Folder Tahun: Otomatis dibuat folder `2026` jika belum ada.
   - File Spreadsheet Bulanan: Otomatis dibuat file `DB_PPA_202611` di dalam folder `2026`.
   - Tab Sheet: Otomatis dibuat tab `DATA_PPA` lengkap dengan 16 kolom header baku.

---

## 4. MODUL KASIR & SINKRONISASI DATABASE KASIR

### Solusi yang Diimplementasikan:
1. **Penyebab Gagal Kirim Sebelumnya**:
   Web App `API_KASIR` lama mengembalikan error `ReferenceError: jsonOut_ is not defined (baris 27)`. Script baru pada `public/gas/GAS_KASIR.gs` telah memperbaiki fungsi output dan mendukung action `cek_id_perjalanan`.
2. **Struktur Folder Google Drive Otomatis**:
   - Folder Utama: `1KbBfIfthyR4BzIK00ncigm_yAtg5LNxq`
   - Folder Tahun: Otomatis dibuat folder `2026` jika belum ada.
   - File Spreadsheet Bulanan: Otomatis dibuat file `DB_KASIR_202611` di dalam folder `2026`.
   - Tab Sheet: Otomatis dibuat tab `DATA_KASIR` (29 kolom) dan `DATA_LOST_FOUND`.

---

## 5. DATABASE `DB_ADMINISTRASI` (PEGAWAI & LOGIN)

- **ID FOLDER UTAMA**: `1KbBfIfthyR4BzIK00ncigm_yAtg5LNxq`
- **ID SHEET ADMINISTRASI**: `12J4ofv-nYpPYCYcL-cwrhsHafqSBanw01aAdWZAA1RY`

### Konfigurasi di Aplikasi:
- `fetchUserLoginSheet()` membaca langsung dari Spreadsheet `12J4ofv-nYpPYCYcL-cwrhsHafqSBanw01aAdWZAA1RY`.
- Mendeteksi header pegawai di baris 2: `ID_JABATAN`, `USERNAME`, `NIP`, `NAMA LENGKAP`, `LOKASI / KORIDOR`, `JABATAN / ROLE`, `STATUS`.
- Seluruh 58 personil (Timer, PPA, Pramujasa, Kasir, Admin, Koorlay) dapat langsung login dengan password default `1234` atau password terdaftar.

---

## LOKASI FILE KODE GOOGLE APPS SCRIPT LENGKAP

Seluruh kode Apps Script yang siap di-deploy telah tersedia di direktori project:
1. `public/gas/GAS_TIMER.gs` → Deploy untuk Web App Timer
2. `public/gas/GAS_PPA.gs` → Deploy untuk Web App PPA
3. `public/gas/GAS_PRAMUJASA.gs` → Deploy untuk Web App Pramujasa
4. `public/gas/GAS_KASIR.gs` → Deploy untuk Web App Kasir
5. `public/gas/GAS_ADMINISTRASI.gs` → Deploy untuk Web App Administrasi

**Cara Deploy di Google Apps Script (script.google.com):**
1. Buka spreadsheet database terkait atau buka `script.google.com`.
2. Salin kode dari file `.gs` di atas ke editor `Code.gs`.
3. Klik **Deploy** -> **New Deployment**.
4. Pilih tipe **Web App**.
5. Set:
   - **Execute as**: `Me (email Anda)`
   - **Who has access**: `Anyone (Siapa saja)`
6. Klik **Deploy** dan berikan izin akses Google Drive / Spreadsheet.
