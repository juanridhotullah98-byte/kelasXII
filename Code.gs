/**
 * ============================================================================
 * MathMobile - Google Apps Script Backend (Code.gs)
 * ============================================================================
 * PANDUAN KONFIGURASI AWAL:
 * 1. Buka Google Apps Script (script.google.com) yang terhubung ke Google Sheets
 *    atau buat project baru.
 * 2. Buka Project Settings (ikon roda gigi) -> Script Properties, lalu tambahkan:
 *    - SPREADSHEET_ID     : ID Google Spreadsheet Anda (dari URL /d/<ID>/edit)
 *    - TEACHER_USERNAME   : Nama login guru (default: "Ulfatul Hasanah")
 *    - TEACHER_PASSWORD   : Password guru (contoh: "262005" - akan di-hash otomatis
 *                           atau Anda bisa isi langsung untuk verifikasi awal)
 *    - DRIVE_FOLDER_ID    : (Opsional) ID folder Google Drive induk untuk tugas.
 *                           Jika kosong, folder "MathMobile_Tugas" dibuat otomatis.
 * 3. Jalankan fungsi `setupMathMobileSheets` sekali dari editor Apps Script
 *    untuk membuat 4 tab sheet terstruktur & memigrasi data lama (jika ada).
 * 4. Klik Deploy -> New deployment -> Web app:
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. Salin URL Web App (/exec) ke variabel `GOOGLE_SHEETS_WEB_APP_URL` di `index.html`.
 * ============================================================================
 */

const SHEET_MAP = {
  students: "Siswa",
  absensi: "Absensi",
  tugas: "Tugas_Proyek",
  kuis: "Kuis_Akhir"
};

const SESSION_SHEET_NAME = "_Sessions";

const HEADERS_MAP = {
  Siswa: [
    "ID Siswa", "NIS", "Nama Lengkap", "Kelas", "Avatar",
    "Tanggal Pendaftaran", "Login Terakhir", "Status Perangkat",
    "Waktu Pembaruan", "PIN Hash", "Device ID", "Device Reset At"
  ],
  Absensi: [
    "ID Absensi", "ID Siswa", "NIS", "Nama Lengkap", "Kelas",
    "Pertemuan", "Status Kehadiran", "Tanggal", "Waktu", "Transaction ID"
  ],
  Tugas_Proyek: [
    "ID Tugas", "ID Siswa", "NIS", "Nama Lengkap", "Kelas",
    "Judul Proyek", "Jawaban", "Link File Google Drive", "File ID",
    "Waktu Pengumpulan", "Status Pemeriksaan", "Nilai", "Komentar Guru", "Transaction ID"
  ],
  Kuis_Akhir: [
    "ID Kuis", "ID Siswa", "NIS", "Nama Lengkap", "Kelas",
    "Jawaban", "Jumlah Benar", "Jumlah Salah", "Skor",
    "Waktu Pengumpulan", "Transaction ID"
  ]
};

// Kunci jawaban kuis akhir (indeks opsi benar 0-based untuk 15 soal)
// Jika jumlah soal berbeda, backend tetap menghitung proporsional berdasarkan kunci yang ada.
const QUIZ_ANSWER_KEY = [1, 2, 0, 3, 1, 2, 0, 1, 3, 2, 1, 0, 2, 3, 1];

/* ============================================================================
 * 1. HELPER SPREADSHEET & KONFIGURASI
 * ============================================================================ */

function getSpreadsheet() {
  const props = PropertiesService.getScriptProperties();
  const ssId = String(props.getProperty("SPREADSHEET_ID") || "").trim();
  if (ssId) {
    return SpreadsheetApp.openById(ssId);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error("SPREADSHEET_ID belum diatur di Script Properties.");
  }
  return active;
}

function getOrCreateSheet(name, headers) {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (headers && headers.length) {
      sheet.appendRow(headers);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    }
  }
  return sheet;
}

function setupMathMobileSheets() {
  const ss = getSpreadsheet();
  Object.keys(HEADERS_MAP).forEach((sheetName) => {
    const headers = HEADERS_MAP[sheetName];
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.appendRow(headers);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    } else {
      // Cek apakah masih memakai format lama (docId, updatedAt, payload_json)
      const firstRow = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0];
      if (String(firstRow[0]).trim() === "docId" && String(firstRow[2]).trim() === "payload_json") {
        migrateLegacySheet(sheet, sheetName, headers);
      } else if (sheet.getLastRow() === 0) {
        sheet.appendRow(headers);
        sheet.setFrozenRows(1);
        sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
      }
    }
  });

  // Pastikan sheet sesi tersedia & tersembunyi
  let sessSheet = ss.getSheetByName(SESSION_SHEET_NAME);
  if (!sessSheet) {
    sessSheet = ss.insertSheet(SESSION_SHEET_NAME);
    sessSheet.appendRow(["Token", "Role", "UserId", "NIS", "ExpiresAtMs"]);
    sessSheet.setFrozenRows(1);
    sessSheet.hideSheet();
  }
  return { ok: true, message: "Setup & migrasi Google Sheets selesai." };
}

function migrateLegacySheet(sheet, sheetName, newHeaders) {
  const rows = sheet.getDataRange().getValues();
  const migratedRows = [];
  for (let i = 1; i < rows.length; i++) {
    const docId = String(rows[i][0] || "").trim();
    const rawJson = rows[i][2];
    if (!docId || !rawJson) continue;
    try {
      const p = JSON.parse(rawJson);
      if (sheetName === "Siswa") {
        migratedRows.push([
          p.id || docId, p.nis || "", p.nama || "", p.kelas || "", p.avatarId || "akira",
          p.createdAt || p.updatedAt || "", p.lastLoginAt || "", p.deviceId ? "Terkunci" : "Bebas",
          p.updatedAt || "", p.pinHash || "", p.deviceId || "", p.deviceResetAtMs || 0
        ]);
      } else if (sheetName === "Absensi") {
        migratedRows.push([
          p.id || docId, p.studentId || "", p.nis || "", p.nama || "", p.kelas || "",
          p.pertemuan || "", p.status || "", p.tanggal || "", p.waktu || p.updatedAt || "", p.txId || ""
        ]);
      } else if (sheetName === "Tugas_Proyek") {
        migratedRows.push([
          p.id || docId, p.studentId || "", p.nis || "", p.nama || "", p.kelas || "",
          p.judul || p.proyek || "", p.jawaban || "", p.fileUrl || "", p.fileId || "",
          p.submittedAt || p.updatedAt || "", p.nilai !== undefined && p.nilai !== "" ? "Dinilai" : "Menunggu",
          p.nilai !== undefined ? p.nilai : "", p.komentar || "", p.txId || ""
        ]);
      } else if (sheetName === "Kuis_Akhir") {
        migratedRows.push([
          p.id || docId, p.studentId || "", p.nis || "", p.nama || "", p.kelas || "",
          JSON.stringify(p.answers || []), p.benar || 0, p.salah || 0, p.skor || 0,
          p.submittedAt || p.updatedAt || "", p.txId || ""
        ]);
      }
    } catch (e) {
      // Abaikan baris rusak
    }
  }
  sheet.clearContents();
  sheet.appendRow(newHeaders);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, newHeaders.length).setFontWeight("bold");
  if (migratedRows.length > 0) {
    sheet.getRange(2, 1, migratedRows.length, newHeaders.length).setValues(migratedRows);
  }
}

/* ============================================================================
 * 2. KEAMANAN, HASHING & MANAJEMEN SESI
 * ============================================================================ */

function sha256Hex(text) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text || ""), Utilities.Charset.UTF_8);
  return raw.map((b) => {
    const v = b < 0 ? b + 256 : b;
    return ("0" + v.toString(16)).slice(-2);
  }).join("");
}

function hashPin(nis, pin) {
  const salt = "MATHMOBILE_SALT_V2_" + String(nis || "").trim().toUpperCase();
  return sha256Hex(salt + "::" + String(pin || "").trim());
}

function createSessionToken(role, userId, nis) {
  const token = Utilities.getUuid() + "-" + sha256Hex(userId + Date.now() + Math.random()).slice(0, 16);
  const expiresAtMs = Date.now() + (12 * 60 * 60 * 1000); // 12 jam
  const sessionObj = { role: role, userId: userId, nis: nis || "", expiresAtMs: expiresAtMs };

  try {
    CacheService.getScriptCache().put("SESS_" + token, JSON.stringify(sessionObj), 21600);
  } catch (e) {}

  try {
    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SESSION_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SESSION_SHEET_NAME);
      sheet.appendRow(["Token", "Role", "UserId", "NIS", "ExpiresAtMs"]);
      sheet.hideSheet();
    }
    sheet.appendRow([token, role, userId, nis || "", expiresAtMs]);
  } catch (e) {}

  return token;
}

function validateSessionToken(token) {
  const t = String(token || "").trim();
  if (!t) return null;

  try {
    const cached = CacheService.getScriptCache().get("SESS_" + t);
    if (cached) {
      const obj = JSON.parse(cached);
      if (obj && obj.expiresAtMs > Date.now()) return obj;
    }
  } catch (e) {}

  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SESSION_SHEET_NAME);
    if (!sheet) return null;
    const rows = sheet.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][0]).trim() === t) {
        const expiresAtMs = Number(rows[i][4] || 0);
        if (expiresAtMs > Date.now()) {
          const obj = {
            role: String(rows[i][1]),
            userId: String(rows[i][2]),
            nis: String(rows[i][3]),
            expiresAtMs: expiresAtMs
          };
          try {
            CacheService.getScriptCache().put("SESS_" + t, JSON.stringify(obj), 21600);
          } catch (e) {}
          return obj;
        }
        return null;
      }
    }
  } catch (e) {}
  return null;
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ============================================================================
 * 3. PEMBACAAN DATA TERSTRUKTUR
 * ============================================================================ */

function readCollection(colName, filterStudentId) {
  const sheetName = SHEET_MAP[colName];
  if (!sheetName) return [];
  const sheet = getOrCreateSheet(sheetName, HEADERS_MAP[sheetName]);
  const rows = sheet.getDataRange().getValues();
  const list = [];

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const id = String(r[0] || "").trim();
    if (!id) continue;

    if (colName === "students") {
      if (filterStudentId && id !== filterStudentId) continue;
      list.push({
        id: id,
        nis: String(r[1] || ""),
        nama: String(r[2] || ""),
        kelas: String(r[3] || ""),
        avatarId: String(r[4] || "akira"),
        createdAt: String(r[5] || ""),
        lastLoginAt: String(r[6] || ""),
        deviceStatus: String(r[7] || "Bebas"),
        updatedAt: String(r[8] || ""),
        deviceId: String(r[10] || ""),
        deviceResetAtMs: Number(r[11] || 0)
      });
    } else if (colName === "absensi") {
      const studentId = String(r[1] || "").trim();
      if (filterStudentId && studentId !== filterStudentId) continue;
      list.push({
        id: id,
        studentId: studentId,
        nis: String(r[2] || ""),
        nama: String(r[3] || ""),
        kelas: String(r[4] || ""),
        pertemuan: String(r[5] || ""),
        status: String(r[6] || ""),
        tanggal: String(r[7] || ""),
        waktu: String(r[8] || ""),
        txId: String(r[9] || "")
      });
    } else if (colName === "tugas") {
      const studentId = String(r[1] || "").trim();
      if (filterStudentId && studentId !== filterStudentId) continue;
      list.push({
        id: id,
        studentId: studentId,
        nis: String(r[2] || ""),
        nama: String(r[3] || ""),
        kelas: String(r[4] || ""),
        judul: String(r[5] || ""),
        jawaban: String(r[6] || ""),
        fileUrl: String(r[7] || ""),
        fileId: String(r[8] || ""),
        submittedAt: String(r[9] || ""),
        statusPemeriksaan: String(r[10] || "Menunggu"),
        nilai: r[11] === "" ? "" : Number(r[11]),
        komentar: String(r[12] || ""),
        txId: String(r[13] || "")
      });
    } else if (colName === "kuis") {
      const studentId = String(r[1] || "").trim();
      if (filterStudentId && studentId !== filterStudentId) continue;
      let answers = [];
      try {
        answers = JSON.parse(r[5] || "[]");
      } catch (e) {}
      list.push({
        id: id,
        studentId: studentId,
        nis: String(r[2] || ""),
        nama: String(r[3] || ""),
        kelas: String(r[4] || ""),
        answers: answers,
        benar: Number(r[6] || 0),
        salah: Number(r[7] || 0),
        skor: Number(r[8] || 0),
        submittedAt: String(r[9] || ""),
        txId: String(r[10] || "")
      });
    }
  }
  return list;
}

function findRowIndexById(sheet, idValue, colIndexZeroBased) {
  const rows = sheet.getDataRange().getValues();
  const target = String(idValue || "").trim();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][colIndexZeroBased || 0] || "").trim() === target) {
      return i + 1; // 1-based row index
    }
  }
  return -1;
}

function isDuplicateTx(sheet, txId, txColIndexZeroBased) {
  if (!txId) return false;
  const rows = sheet.getDataRange().getValues();
  const target = String(txId).trim();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][txColIndexZeroBased] || "").trim() === target) {
      return true;
    }
  }
  return false;
}

/* ============================================================================
 * 4. GOOGLE DRIVE UPLOAD LAMPIRAN TUGAS
 * ============================================================================ */

function getOrCreateSubFolder(parentFolder, name) {
  const cleanName = String(name || "Lainnya").replace(/[\\/:*?"<>|]/g, "_").trim();
  const folders = parentFolder.getFoldersByName(cleanName);
  if (folders.hasNext()) return folders.next();
  return parentFolder.createFolder(cleanName);
}

function uploadFileToDrive(base64Data, fileName, mimeType, kelas, judulProyek, nis, nama) {
  let resolvedMime = String(mimeType || "").trim();
  if (!resolvedMime) {
    const m = String(base64Data || "").match(/^data:([^;]+);base64,/);
    if (m && m[1]) resolvedMime = m[1].trim();
  }
  const allowedMimes = ["image/jpeg", "image/png", "image/webp", "application/pdf"];
  if (!allowedMimes.includes(resolvedMime)) {
    throw new Error("Jenis file tidak didukung. Gunakan JPG, PNG, WEBP, atau PDF.");
  }

  const cleanBase64 = String(base64Data || "").replace(/^data:[^;]+;base64,/, "");
  const bytes = Utilities.base64Decode(cleanBase64);
  if (bytes.length > 5 * 1024 * 1024) {
    throw new Error("Ukuran file melebihi batas maksimal 5 MB.");
  }

  const props = PropertiesService.getScriptProperties();
  const rootId = String(props.getProperty("DRIVE_FOLDER_ID") || "").trim();
  let rootFolder;
  if (rootId) {
    rootFolder = DriveApp.getFolderById(rootId);
  } else {
    const existing = DriveApp.getFoldersByName("MathMobile_Tugas");
    rootFolder = existing.hasNext() ? existing.next() : DriveApp.createFolder("MathMobile_Tugas");
  }

  const kelasFolder = getOrCreateSubFolder(rootFolder, kelas || "Umum");
  const proyekFolder = getOrCreateSubFolder(kelasFolder, judulProyek || "Proyek");
  const siswaFolder = getOrCreateSubFolder(proyekFolder, (nis || "000") + " - " + (nama || "Siswa"));

  const blob = Utilities.newBlob(bytes, resolvedMime, fileName || ("tugas_" + Date.now()));
  const file = siswaFolder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return {
    fileId: file.getId(),
    fileUrl: "https://drive.google.com/file/d/" + file.getId() + "/view"
  };
}

/* ============================================================================
 * 5. ENDPOINT HTTP (doGet & doPost)
 * ============================================================================ */

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || "ping";
  if (action === "ping") {
    return jsonResponse({
      ok: true,
      service: "MathMobile Backend v2",
      timestamp: new Date().toISOString()
    });
  }
  return jsonResponse({
    ok: false,
    error: "Gunakan metode POST untuk operasi data yang aman."
  });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const action = String(body.action || "").trim();

    if (action === "ping") {
      return jsonResponse({ ok: true, service: "MathMobile Backend v2", timestamp: new Date().toISOString() });
    }

    // --- AUTENTIKASI SISWA ---
    if (action === "registerStudent") {
      return handleRegisterStudent(body);
    }
    if (action === "loginStudent") {
      return handleLoginStudent(body);
    }

    // --- AUTENTIKASI GURU ---
    if (action === "loginTeacher") {
      return handleLoginTeacher(body);
    }

    // --- VALIDASI TOKEN SESI UNTUK OPERASI BERIKUTNYA ---
    const session = validateSessionToken(body.token);
    if (!session) {
      return jsonResponse({ ok: false, error: "Sesi tidak valid atau telah berakhir. Silakan login kembali.", code: "UNAUTHORIZED" });
    }

    if (action === "getMine") {
      if (session.role !== "student") {
        return jsonResponse({ ok: false, error: "Akses ditolak." });
      }
      const sid = session.userId;
      return jsonResponse({
        ok: true,
        students: readCollection("students", sid),
        absensi: readCollection("absensi", sid),
        tugas: readCollection("tugas", sid),
        kuis: readCollection("kuis", sid)
      });
    }

    if (action === "getAll") {
      if (session.role !== "teacher") {
        return jsonResponse({ ok: false, error: "Hanya guru yang dapat mengakses seluruh data siswa." });
      }
      return jsonResponse({
        ok: true,
        students: readCollection("students"),
        absensi: readCollection("absensi"),
        tugas: readCollection("tugas"),
        kuis: readCollection("kuis")
      });
    }

    if (action === "submitAbsensi") {
      if (session.role !== "student") return jsonResponse({ ok: false, error: "Hanya siswa yang dapat mengisi absensi." });
      return handleSubmitAbsensi(session, body);
    }

    if (action === "uploadFile") {
      if (session.role !== "student") return jsonResponse({ ok: false, error: "Hanya siswa yang dapat mengunggah file." });
      const res = uploadFileToDrive(body.fileData, body.fileName, body.mimeType, body.kelas, body.judul, session.nis, body.nama);
      return jsonResponse({ ok: true, fileId: res.fileId, fileUrl: res.fileUrl });
    }

    if (action === "submitTugas") {
      if (session.role !== "student") return jsonResponse({ ok: false, error: "Hanya siswa yang dapat mengumpulkan tugas." });
      return handleSubmitTugas(session, body);
    }

    if (action === "submitKuis") {
      if (session.role !== "student") return jsonResponse({ ok: false, error: "Hanya siswa yang dapat mengumpulkan kuis." });
      return handleSubmitKuis(session, body);
    }

    if (action === "updateNilai" || action === "updateKomentar") {
      if (session.role !== "teacher") return jsonResponse({ ok: false, error: "Hanya guru yang dapat memberi nilai/komentar." });
      return handleTeacherGrade(body);
    }

    if (action === "resetDevice") {
      if (session.role !== "teacher") return jsonResponse({ ok: false, error: "Hanya guru yang dapat mereset perangkat siswa." });
      return handleResetDevice(body);
    }

    if (action === "deleteStudent") {
      if (session.role !== "teacher") return jsonResponse({ ok: false, error: "Hanya guru yang dapat menghapus data siswa." });
      return handleDeleteStudent(body);
    }

    if (action === "upsert") {
      return handleGenericUpsert(session, body);
    }

    return jsonResponse({ ok: false, error: "Action tidak dikenal: " + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err.message || err) });
  } finally {
    try {
      lock.releaseLock();
    } catch (e) {}
  }
}

/* ============================================================================
 * 6. HANDLER LOGIKA BISNIS
 * ============================================================================ */

function handleRegisterStudent(body) {
  const nis = String(body.nis || "").trim();
  const nama = String(body.nama || "").trim();
  const kelas = String(body.kelas || "").trim();
  const pin = String(body.pin || "").trim();
  const avatarId = String(body.avatarId || "akira").trim();
  const deviceId = String(body.deviceId || "").trim();

  if (!nis || !nama || !kelas || pin.length < 4) {
    return jsonResponse({ ok: false, error: "NIS, Nama, Kelas, dan PIN (min 4 karakter) wajib diisi." });
  }

  const sheet = getOrCreateSheet(SHEET_MAP.students, HEADERS_MAP.Siswa);
  const existingNisRow = findRowIndexById(sheet, nis, 1);
  if (existingNisRow > 0) {
    return jsonResponse({ ok: false, error: "NIS sudah terdaftar. Silakan pilih menu Login." });
  }

  const studentId = "STU-" + nis.replace(/[^a-zA-Z0-9_-]/g, "");
  const now = new Date().toISOString();
  const pinHash = hashPin(nis, pin);

  sheet.appendRow([
    studentId, nis, nama, kelas, avatarId,
    now, now, deviceId ? "Terkunci" : "Bebas",
    now, pinHash, deviceId, 0
  ]);

  const token = createSessionToken("student", studentId, nis);
  return jsonResponse({
    ok: true,
    token: token,
    student: {
      id: studentId, nis: nis, nama: nama, kelas: kelas,
      avatarId: avatarId, createdAt: now, lastLoginAt: now, deviceId: deviceId
    }
  });
}

function handleLoginStudent(body) {
  const nis = String(body.nis || "").trim();
  const pin = String(body.pin || "").trim();
  const deviceId = String(body.deviceId || "").trim();

  if (!nis || !pin) {
    return jsonResponse({ ok: false, error: "NIS dan PIN wajib diisi." });
  }

  const sheet = getOrCreateSheet(SHEET_MAP.students, HEADERS_MAP.Siswa);
  const rowIdx = findRowIndexById(sheet, nis, 1);
  if (rowIdx < 0) {
    return jsonResponse({ ok: false, error: "NIS tidak ditemukan. Silakan daftar akun terlebih dahulu." });
  }

  const row = sheet.getRange(rowIdx, 1, 1, HEADERS_MAP.Siswa.length).getValues()[0];
  const storedHash = String(row[9] || "");
  if (storedHash && storedHash !== hashPin(nis, pin)) {
    return jsonResponse({ ok: false, error: "PIN tidak sesuai." });
  }

  const storedDeviceId = String(row[10] || "").trim();
  const resetAtMs = Number(row[11] || 0);
  if (storedDeviceId && deviceId && storedDeviceId !== deviceId) {
    return jsonResponse({
      ok: false,
      error: "Akun ini terkunci pada perangkat lain. Hubungi guru untuk reset kunci perangkat."
    });
  }

  const now = new Date().toISOString();
  const studentId = String(row[0]);
  if (!storedDeviceId && deviceId) {
    sheet.getRange(rowIdx, 7, 1, 5).setValues([[now, "Terkunci", now, storedHash || hashPin(nis, pin), deviceId]]);
  } else {
    sheet.getRange(rowIdx, 7).setValue(now);
    sheet.getRange(rowIdx, 9).setValue(now);
  }

  const token = createSessionToken("student", studentId, nis);
  const studentObj = {
    id: studentId,
    nis: nis,
    nama: String(row[2] || ""),
    kelas: String(row[3] || ""),
    avatarId: String(row[4] || "akira"),
    createdAt: String(row[5] || ""),
    lastLoginAt: now,
    deviceId: deviceId || storedDeviceId,
    deviceResetAtMs: resetAtMs
  };

  return jsonResponse({
    ok: true,
    token: token,
    student: studentObj,
    data: {
      students: [studentObj],
      absensi: readCollection("absensi", studentId),
      tugas: readCollection("tugas", studentId),
      kuis: readCollection("kuis", studentId)
    }
  });
}

function handleLoginTeacher(body) {
  const username = String(body.username || "").trim().toLowerCase();
  const password = String(body.password || "").trim();
  const props = PropertiesService.getScriptProperties();
  const expectedUser = String(props.getProperty("TEACHER_USERNAME") || "Ulfatul Hasanah").trim().toLowerCase();
  const expectedPass = String(props.getProperty("TEACHER_PASSWORD") || "262005").trim();

  if (username !== expectedUser || password !== expectedPass) {
    return jsonResponse({ ok: false, error: "Nama atau kata sandi guru tidak sesuai." });
  }

  const token = createSessionToken("teacher", "TEACHER_ADMIN", "");
  return jsonResponse({
    ok: true,
    token: token,
    teacher: { name: "Ulfatul Hasanah, S.Pd." }
  });
}

function handleSubmitAbsensi(session, body) {
  const sheet = getOrCreateSheet(SHEET_MAP.absensi, HEADERS_MAP.Absensi);
  if (isDuplicateTx(sheet, body.txId, 9)) {
    return jsonResponse({ ok: true, deduplicated: true });
  }

  const id = String(body.id || ("ABS-" + session.userId + "-" + Date.now()));
  const now = new Date().toISOString();
  const rowIdx = findRowIndexById(sheet, id, 0);
  const rowData = [
    id, session.userId, session.nis, String(body.nama || ""), String(body.kelas || ""),
    String(body.pertemuan || ""), String(body.status || "Hadir"),
    String(body.tanggal || now.slice(0, 10)), String(body.waktu || now), String(body.txId || "")
  ];

  if (rowIdx > 0) {
    sheet.getRange(rowIdx, 1, 1, rowData.length).setValues([rowData]);
  } else {
    sheet.appendRow(rowData);
  }
  return jsonResponse({ ok: true, id: id });
}

function handleSubmitTugas(session, body) {
  const sheet = getOrCreateSheet(SHEET_MAP.tugas, HEADERS_MAP.Tugas_Proyek);
  if (isDuplicateTx(sheet, body.txId, 13)) {
    return jsonResponse({ ok: true, deduplicated: true });
  }

  let fileUrl = String(body.fileUrl || "");
  let fileId = String(body.fileId || "");
  if (body.fileData && String(body.fileData).length > 50) {
    const uploaded = uploadFileToDrive(
      body.fileData, body.fileName, body.mimeType,
      body.kelas, body.judul, session.nis, body.nama
    );
    fileUrl = uploaded.fileUrl;
    fileId = uploaded.fileId;
  }

  const id = String(body.id || ("TUG-" + session.userId + "-" + Date.now()));
  const now = new Date().toISOString();
  const rowIdx = findRowIndexById(sheet, id, 0);

  if (rowIdx > 0) {
    const existing = sheet.getRange(rowIdx, 1, 1, HEADERS_MAP.Tugas_Proyek.length).getValues()[0];
    const finalUrl = fileUrl || String(existing[7] || "");
    const finalId = fileId || String(existing[8] || "");
    sheet.getRange(rowIdx, 1, 1, 10).setValues([[
      id, session.userId, session.nis, String(body.nama || ""), String(body.kelas || ""),
      String(body.judul || ""), String(body.jawaban || ""), finalUrl, finalId, now
    ]]);
    sheet.getRange(rowIdx, 14).setValue(String(body.txId || ""));
    return jsonResponse({ ok: true, id: id, fileUrl: finalUrl, fileId: finalId });
  }

  sheet.appendRow([
    id, session.userId, session.nis, String(body.nama || ""), String(body.kelas || ""),
    String(body.judul || ""), String(body.jawaban || ""), fileUrl, fileId,
    now, "Menunggu", "", "", String(body.txId || "")
  ]);
  return jsonResponse({ ok: true, id: id, fileUrl: fileUrl, fileId: fileId });
}

function handleSubmitKuis(session, body) {
  const sheet = getOrCreateSheet(SHEET_MAP.kuis, HEADERS_MAP.Kuis_Akhir);
  if (isDuplicateTx(sheet, body.txId, 10)) {
    return jsonResponse({ ok: true, deduplicated: true });
  }

  const answers = Array.isArray(body.answers) ? body.answers : [];
  let benar = 0;
  let salah = 0;
  const total = Math.max(QUIZ_ANSWER_KEY.length, answers.length);

  for (let i = 0; i < QUIZ_ANSWER_KEY.length; i++) {
    if (Number(answers[i]) === QUIZ_ANSWER_KEY[i]) {
      benar++;
    } else {
      salah++;
    }
  }
  const skor = total > 0 ? Math.round((benar / QUIZ_ANSWER_KEY.length) * 100) : 0;

  const id = String(body.id || ("KUIS-" + session.userId));
  const now = new Date().toISOString();
  const rowIdx = findRowIndexById(sheet, id, 0);
  const rowData = [
    id, session.userId, session.nis, String(body.nama || ""), String(body.kelas || ""),
    JSON.stringify(answers), benar, salah, skor, now, String(body.txId || "")
  ];

  if (rowIdx > 0) {
    sheet.getRange(rowIdx, 1, 1, rowData.length).setValues([rowData]);
  } else {
    sheet.appendRow(rowData);
  }
  return jsonResponse({ ok: true, id: id, benar: benar, salah: salah, skor: skor });
}

function handleTeacherGrade(body) {
  const sheet = getOrCreateSheet(SHEET_MAP.tugas, HEADERS_MAP.Tugas_Proyek);
  const rowIdx = findRowIndexById(sheet, body.id, 0);
  if (rowIdx < 0) {
    return jsonResponse({ ok: false, error: "Data tugas tidak ditemukan." });
  }
  if (body.nilai !== undefined) {
    sheet.getRange(rowIdx, 11, 1, 2).setValues([["Dinilai", body.nilai]]);
  }
  if (body.komentar !== undefined) {
    sheet.getRange(rowIdx, 13).setValue(String(body.komentar || ""));
  }
  return jsonResponse({ ok: true });
}

function handleResetDevice(body) {
  const sheet = getOrCreateSheet(SHEET_MAP.students, HEADERS_MAP.Siswa);
  const rowIdx = findRowIndexById(sheet, body.studentId, 0);
  if (rowIdx < 0) {
    return jsonResponse({ ok: false, error: "Data siswa tidak ditemukan." });
  }
  const nowMs = Date.now();
  sheet.getRange(rowIdx, 8).setValue("Bebas");
  sheet.getRange(rowIdx, 11, 1, 2).setValues([["", nowMs]]);
  return jsonResponse({ ok: true, deviceResetAtMs: nowMs });
}

function handleDeleteStudent(body) {
  const studentId = String(body.studentId || "").trim();
  const nama = String(body.nama || "").trim().toLowerCase();
  if (!studentId && !nama) {
    return jsonResponse({ ok: false, error: "ID atau nama siswa wajib diisi." });
  }

  let deletedCount = 0;
  Object.keys(SHEET_MAP).forEach((key) => {
    const sheetName = SHEET_MAP[key];
    const sheet = getOrCreateSheet(sheetName, HEADERS_MAP[sheetName]);
    const rows = sheet.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      const rowId = String(rows[i][0] || "").trim();
      const rowStudentId = String(rows[i][1] || "").trim();
      const rowNama = String(key === "students" ? rows[i][2] : rows[i][3] || "").trim().toLowerCase();
      const matchId = studentId && (key === "students" ? rowId === studentId : rowStudentId === studentId);
      const matchNama = nama && rowNama === nama;
      if (matchId || matchNama) {
        sheet.deleteRow(i + 1);
        deletedCount++;
      }
    }
  });

  return jsonResponse({ ok: true, deletedCount: deletedCount });
}

function handleGenericUpsert(session, body) {
  const col = String(body.colName || "");
  if (col === "absensi") return handleSubmitAbsensi(session, body.payload || {});
  if (col === "tugas") return handleSubmitTugas(session, body.payload || {});
  if (col === "kuis") return handleSubmitKuis(session, body.payload || {});
  if (col === "students" && session.role === "student") {
    const sheet = getOrCreateSheet(SHEET_MAP.students, HEADERS_MAP.Siswa);
    const rowIdx = findRowIndexById(sheet, session.userId, 0);
    if (rowIdx > 0 && body.payload && body.payload.avatarId) {
      sheet.getRange(rowIdx, 5).setValue(String(body.payload.avatarId));
      sheet.getRange(rowIdx, 9).setValue(new Date().toISOString());
    }
    return jsonResponse({ ok: true });
  }
  return jsonResponse({ ok: false, error: "Koleksi tidak valid untuk upsert." });
}
