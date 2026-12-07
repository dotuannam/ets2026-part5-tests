// Google Apps Script Web App v3 — Dùng chung cho mọi trang Mini Test (Part 7, HK3 Part 5, và ETS 2026 Part 5 Test 1–5)
// Hỗ trợ:
// 1. Tự động phân luồng dữ liệu theo tên tab (tham số `sheet`), tương thích 100% với các trang web trước đó.
// 2. Tự động ghi thêm cột `Test` (Test 1 .. Test 5) đối với tab có cột `Test`.
// 3. Lưu & đồng bộ trạng thái Mở khóa đề thi (`_AppConfig`) từ trang Admin (passcode 2809) sang toàn bộ máy học viên.
//
// HƯỚNG DẪN CẬP NHẬT (30 giây):
// 1. Trên Google Sheet -> Tiện ích mở rộng (Extensions) -> Apps Script
// 2. Dán đè toàn bộ nội dung file này vào Code.gs và bấm Lưu (Ctrl + S)
// 3. Chọn Triển khai (Deploy) -> Quản lý tệp triển khai (Manage deployments)
// 4. Bấm biểu tượng Chỉnh sửa (cây bút) -> Phiên bản (Version): chọn "Phiên bản mới" (New version) -> bấm Triển khai (Deploy)

const DEFAULT_SHEET_NAME = "650_Mini test Part 7 Đơn_ 29Qs";
const CONFIG_SHEET_NAME = "_AppConfig";
const ADMIN_PASSCODE = "2809";

function getOrCreateSheet(sheetName, hasTestCol) {
  const targetName = String(sheetName || DEFAULT_SHEET_NAME).trim() || DEFAULT_SHEET_NAME;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(targetName);
  if (!sheet) {
    sheet = ss.insertSheet(targetName);
  }
  if (sheet.getLastRow() === 0) {
    if (hasTestCol) {
      sheet.appendRow(["ID", "Timestamp", "Test", "Name", "Score", "Total", "Percentage"]);
    } else {
      sheet.appendRow(["ID", "Timestamp", "Name", "Score", "Total", "Percentage"]);
    }
  }
  return sheet;
}

function getConfigSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG_SHEET_NAME);
    sheet.appendRow(["Key", "Value", "UpdatedAt"]);
  }
  return sheet;
}

function readConfigValue(key) {
  const sheet = getConfigSheet();
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(key)) {
      try {
        return JSON.parse(rows[i][1]);
      } catch (err) {
        return rows[i][1];
      }
    }
  }
  return null;
}

function writeConfigValue(key, value) {
  const sheet = getConfigSheet();
  const rows = sheet.getDataRange().getValues();
  const serialized = JSON.stringify(value);
  const now = new Date().toISOString();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(key)) {
      sheet.getRange(i + 1, 2, 1, 2).setValues([[serialized, now]]);
      return;
    }
  }
  sheet.appendRow([String(key), serialized, now]);
}

function sheetHasTestColumn(sheet) {
  if (sheet.getLastRow() === 0) return false;
  const headers = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
  return headers.map(function(h) { return String(h).trim().toLowerCase(); }).indexOf("test") !== -1;
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : "";
  if (action === "getConfig") {
    const key = (e && e.parameter && e.parameter.key) ? String(e.parameter.key) : "";
    const val = readConfigValue(key);
    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok", configSupported: true, key: key, value: val }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const requestedSheet = (e && e.parameter && e.parameter.sheet) ? e.parameter.sheet : DEFAULT_SHEET_NAME;
  const sheet = getOrCreateSheet(requestedSheet, false);
  const hasTest = sheetHasTestColumn(sheet);
  const rows = sheet.getDataRange().getValues();
  const results = [];

  for (let i = 1; i < rows.length; i++) {
    if (hasTest) {
      const [id, timestamp, testTitle, name, score, total, percentage] = rows[i];
      if (!name) continue;
      results.push({
        id: String(id),
        timestamp: String(timestamp),
        testTitle: String(testTitle || ""),
        name: String(name),
        score: Number(score),
        total: Number(total),
        percentage: Number(percentage),
        sheet: sheet.getName(),
        source: "Cloud"
      });
    } else {
      const [id, timestamp, name, score, total, percentage] = rows[i];
      if (!name) continue;
      results.push({
        id: String(id),
        timestamp: String(timestamp),
        name: String(name),
        score: Number(score),
        total: Number(total),
        percentage: Number(percentage),
        sheet: sheet.getName(),
        source: "Cloud"
      });
    }
  }

  return ContentService
    .createTextOutput(JSON.stringify({
      status: "ok",
      multiTab: true,
      configSupported: true,
      sheet: sheet.getName(),
      results: results.reverse()
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    if (data.action === "setConfig") {
      if (String(data.passcode || "") !== ADMIN_PASSCODE) {
        return ContentService
          .createTextOutput(JSON.stringify({ status: "error", message: "Invalid passcode" }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      writeConfigValue(data.key, data.value);
      return ContentService
        .createTextOutput(JSON.stringify({ status: "ok", configSupported: true, key: data.key, value: data.value }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const targetSheet = data.sheet || (e && e.parameter && e.parameter.sheet) || DEFAULT_SHEET_NAME;
    const wantsTestCol = Boolean(data.testTitle);
    const sheet = getOrCreateSheet(targetSheet, wantsTestCol);
    const hasTest = sheetHasTestColumn(sheet);

    if (hasTest) {
      sheet.appendRow([
        data.id || Utilities.getUuid(),
        data.timestamp || new Date().toISOString(),
        data.testTitle || "Test 1",
        data.name || "Unknown",
        Number(data.score || 0),
        Number(data.total || 30),
        Number(data.percentage || 0)
      ]);
    } else {
      sheet.appendRow([
        data.id || Utilities.getUuid(),
        data.timestamp || new Date().toISOString(),
        data.name || "Unknown",
        Number(data.score || 0),
        Number(data.total || 30),
        Number(data.percentage || 0)
      ]);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok", multiTab: true, configSupported: true, sheet: sheet.getName() }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
