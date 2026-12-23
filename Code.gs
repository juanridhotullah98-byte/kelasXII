/**
 * MathMobile - Google Apps Script Backend (Code.gs)
 * 1. Jalankan fungsi `setupMathMobileSheets` sekali untuk membuat 4 tab sheet.
 * 2. Deploy -> New deployment -> Web app (Execute as: Me, Who has access: Anyone).
 * 3. Salin URL /exec ke GOOGLE_SHEETS_WEB_APP_URL di landingpage.html.
 */

const SHEET_MAP = {
  students: "Siswa",
  absensi: "Absensi",
  tugas: "Tugas_Proyek",
  kuis: "Kuis_Akhir"
};

function setupMathMobileSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.values(SHEET_MAP).forEach((name) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      sheet.appendRow(["docId", "updatedAt", "payload_json"]);
      sheet.setFrozenRows(1);
    }
  });
}

function getOrCreateSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(["docId", "updatedAt", "payload_json"]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readCollection(colName) {
  const sheetName = SHEET_MAP[colName];
  if (!sheetName) return {};
  const sheet = getOrCreateSheet(sheetName);
  const rows = sheet.getDataRange().getValues();
  const result = {};
  for (let i = 1; i < rows.length; i++) {
    const docId = String(rows[i][0] || "").trim();
    const rawJson = rows[i][2];
    if (!docId || !rawJson) continue;
    try {
      result[docId] = JSON.parse(rawJson);
    } catch (e) {
      // Abaikan baris yang rusak
    }
  }
  return result;
}

function upsertDoc(colName, docId, payload) {
  const sheetName = SHEET_MAP[colName];
  if (!sheetName || !docId) return false;
  const sheet = getOrCreateSheet(sheetName);
  const rows = sheet.getDataRange().getValues();
  const now = new Date().toISOString();
  const jsonStr = JSON.stringify(payload || {});

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === String(docId).trim()) {
      let merged = payload;
      try {
        const existing = JSON.parse(rows[i][2] || "{}");
        merged = Object.assign({}, existing, payload);
      } catch (e) {}
      sheet.getRange(i + 1, 2, 1, 2).setValues([[now, JSON.stringify(merged)]]);
      return true;
    }
  }
  sheet.appendRow([String(docId), now, jsonStr]);
  return true;
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || "all";
  if (action === "ping") {
    return ContentService.createTextOutput(JSON.stringify({ ok: true, service: "MathMobile Sheets" }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  const data = {
    students: readCollection("students"),
    absensi: readCollection("absensi"),
    tugas: readCollection("tugas"),
    kuis: readCollection("kuis")
  };
  return ContentService.createTextOutput(JSON.stringify({ ok: true, data: data }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (body.action === "setPublicDoc") {
      const ok = upsertDoc(body.colName, body.docId, body.payload);
      return ContentService.createTextOutput(JSON.stringify({ ok: ok }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Unknown action" }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
