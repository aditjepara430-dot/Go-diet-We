const SHEET_NAME = "Riwayat_Analisis_Gizi";
const HEADERS = [
  "Tanggal", "Nama / Catatan", "Jenis Kelamin", "Usia (thn)",
  "TB (cm)", "BB (kg)", "IMT (BMI)", "Status Gizi",
  "Target Kalori (kcal)", "Timestamp Input", "Email Akun"
];

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function resolveUserKey(providedKey) {
  const clean = String(providedKey || "").trim().toLowerCase();
  if (clean !== "") return clean.slice(0, 120);
  return "akun_tamu_anonim";
}

function formatDateValue(val, pattern) {
  if (!val) return "";
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), pattern);
  }
  return String(val);
}

function doGet(e) {
  try {
    const action = e && e.parameter && e.parameter.action
      ? String(e.parameter.action).toLowerCase()
      : "";

    if (action === "history") {
      const userKey = resolveUserKey(e.parameter.userKey);
      return jsonResponse({
        success: true,
        userKey: userKey,
        history: getHistoryData(userKey)
      });
    }

    return jsonResponse({
      success: true,
      message: "API Go Diet aktif. Gunakan ?action=history&userKey=... atau POST JSON."
    });
  } catch (error) {
    return jsonResponse({ success: false, message: error.message });
  }
}

function doPost(e) {
  try {
    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    const body = JSON.parse(rawBody);
    const action = String(body.action || "").toLowerCase();

    if (action === "save") {
      return jsonResponse(saveCalculationResult(body.payload || {}, body.userKey));
    }

    if (action === "delete") {
      return jsonResponse(deleteHistoryEntry(body.rowIndex, body.userKey, body.timestamp));
    }

    if (action === "history") {
      const userKey = resolveUserKey(body.userKey);
      return jsonResponse({
        success: true,
        userKey: userKey,
        history: getHistoryData(userKey)
      });
    }

    return jsonResponse({ success: false, message: "Action tidak dikenali: " + action });
  } catch (error) {
    return jsonResponse({ success: false, message: "Request error: " + error.message });
  }
}

function getCalcSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error("Spreadsheet tidak ditemukan. Buka Apps Script langsung dari menu Ekstensi > Apps Script di file Google Sheets.");
  }

  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length)
      .setFontWeight("bold")
      .setBackground("#0d9488")
      .setFontColor("#ffffff");
  } else {
    const lastCol = sheet.getLastColumn();
    const headers = lastCol > 0 ? sheet.getRange(1, 1, 1, lastCol).getValues()[0] : [];
    if (headers.indexOf("Email Akun") === -1) {
      const targetCol = Math.max(lastCol + 1, 11);
      sheet.getRange(1, targetCol)
        .setValue("Email Akun")
        .setFontWeight("bold")
        .setBackground("#0d9488")
        .setFontColor("#ffffff");
    }
  }
  return sheet;
}

function getEmailColumnIndex(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) return 11;
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const idx = headers.indexOf("Email Akun");
  return idx !== -1 ? idx + 1 : 11;
}

function saveCalculationResult(payload, providedUserKey) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sheet = getCalcSheet();
    const userKey = resolveUserKey(providedUserKey);
    const emailCol = getEmailColumnIndex(sheet);
    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
    const genderLabel = (payload.gender === "male" || String(payload.gender).toLowerCase() === "laki-laki")
      ? "Laki-laki"
      : "Perempuan";

    const rowValues = new Array(Math.max(11, emailCol)).fill("");
    rowValues[0] = String(payload.tanggal || "");
    rowValues[1] = String(payload.nama || "Pengukuran Umum");
    rowValues[2] = genderLabel;
    rowValues[3] = Number(payload.usia) || 0;
    rowValues[4] = Number(payload.tb) || 0;
    rowValues[5] = Number(payload.bb) || 0;
    rowValues[6] = Number(payload.imt) || 0;
    rowValues[7] = String(payload.statusGizi || "");
    rowValues[8] = Number(payload.kalori) || 0;
    rowValues[9] = timestamp;
    rowValues[emailCol - 1] = userKey;

    sheet.appendRow(rowValues);
    SpreadsheetApp.flush();

    return {
      success: true,
      message: "Data berhasil disimpan ke Google Sheets untuk ID: " + userKey,
      userKey: userKey,
      history: getHistoryData(userKey)
    };
  } catch (error) {
    return { success: false, message: "Gagal menyimpan: " + error.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function getHistoryData(providedUserKey) {
  try {
    const sheet = getCalcSheet();
    const userKey = resolveUserKey(providedUserKey);
    const emailCol = getEmailColumnIndex(sheet);
    const data = sheet.getDataRange().getValues();
    if (!data || data.length <= 1) return [];

    const rows = data.slice(1);
    const history = [];

    for (let i = 0; i < rows.length; i++) {
      const row = rows[i];
      if (!row[0] && !row[2] && !row[6]) continue;

      const rowUserKey = (emailCol - 1 < row.length)
        ? String(row[emailCol - 1] || "").trim().toLowerCase()
        : "";
      if (rowUserKey !== userKey) continue;

      history.push({
        rowIndex: i + 2,
        tanggal: formatDateValue(row[0], "yyyy-MM-dd"),
        nama: String(row[1] || "-"),
        gender: String(row[2] || "-"),
        usia: Number(row[3]) || 0,
        tb: Number(row[4]) || 0,
        bb: Number(row[5]) || 0,
        imt: Number(row[6]) || 0,
        statusGizi: String(row[7] || "-"),
        kalori: Number(row[8]) || 0,
        timestamp: formatDateValue(row[9], "yyyy-MM-dd HH:mm:ss"),
        owner: rowUserKey
      });
    }

    return history.reverse();
  } catch (error) {
    return [];
  }
}

function deleteHistoryEntry(rowIndex, providedUserKey, expectedTimestamp) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sheet = getCalcSheet();
    const userKey = resolveUserKey(providedUserKey);
    const emailCol = getEmailColumnIndex(sheet);
    const targetRow = Number(rowIndex);

    if (!Number.isInteger(targetRow) || targetRow < 2 || targetRow > sheet.getLastRow()) {
      return { success: false, message: "Baris data tidak valid." };
    }

    const rowRange = sheet.getRange(targetRow, 1, 1, Math.max(11, emailCol)).getValues()[0];
    const rowOwner = String(rowRange[emailCol - 1] || "").trim().toLowerCase();
    if (rowOwner !== userKey) {
      return { success: false, message: "Akses ditolak: Anda tidak berhak menghapus data milik ID lain." };
    }

    if (expectedTimestamp) {
      const rowTs = formatDateValue(rowRange[9], "yyyy-MM-dd HH:mm:ss");
      if (rowTs && rowTs !== String(expectedTimestamp)) {
        return {
          success: false,
          message: "Data di spreadsheet telah berubah. Klik Refresh lalu coba hapus lagi."
        };
      }
    }

    sheet.deleteRow(targetRow);
    SpreadsheetApp.flush();

    return {
      success: true,
      message: "Data berhasil dihapus!",
      userKey: userKey,
      history: getHistoryData(userKey)
    };
  } catch (error) {
    return { success: false, message: "Gagal menghapus: " + error.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}
