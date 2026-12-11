// ================= 設定區 =================
const SHEET_NAME = "日誌"; // 請確認與你的 Google Sheet 下方分頁名稱完全一致
const SECRET_TOKEN = "CHANGE_ME_TOKEN"; // 請修改為自訂驗證密碼，需與網頁右上角 ⚙️ 設定一致
// ==========================================

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    // 1. 驗證 Token
    if (data.token !== SECRET_TOKEN) {
      return createJsonResponse({ status: "error", message: "驗證失敗：Token 錯誤" });
    }

    // 2. 開啟指定工作表
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      return createJsonResponse({ status: "error", message: "找不到工作表：" + SHEET_NAME });
    }

    const action = data.action || "create";
    const tz = ss.getSpreadsheetTimeZone();

    // 3A. 刪除指定列 (delete)
    if (action === "delete") {
      const rowNum = Number(data.rowNumber);
      if (!rowNum || rowNum < 2 || rowNum > sheet.getLastRow()) {
        return createJsonResponse({ status: "error", message: "找不到指定的資料列，請重新整理歷史紀錄" });
      }

      if (data.original && !verifyRowMatch(sheet, rowNum, data.original, tz)) {
        return createJsonResponse({ status: "error", message: "資料內容已變動，請重新開啟歷史紀錄後再試" });
      }

      sheet.deleteRow(rowNum);
      return createJsonResponse({ status: "success", message: "已刪除該筆紀錄" });
    }

    // 3B. 更新指定列 (update)
    if (action === "update") {
      const rowNum = Number(data.rowNumber);
      if (!rowNum || rowNum < 2 || rowNum > sheet.getLastRow()) {
        return createJsonResponse({ status: "error", message: "找不到指定的資料列，請重新整理歷史紀錄" });
      }

      if (data.original && !verifyRowMatch(sheet, rowNum, data.original, tz)) {
        return createJsonResponse({ status: "error", message: "資料內容已變動，請重新開啟歷史紀錄後再試" });
      }

      sheet.getRange(rowNum, 1, 1, 5).setValues([[
        data.date || "",
        data.target || "",
        data.category || "",
        data.value || "",
        data.note || ""
      ]]);

      return createJsonResponse({ status: "success", message: "已更新該筆紀錄" });
    }

    // 3C. 新增資料 (支援單筆或「全部」拆分成多筆獨立資料)
    if (Array.isArray(data.records) && data.records.length > 0) {
      const rows = data.records.map(r => [
        r.date || "",
        r.target || "",
        r.category || "",
        r.value || "",
        r.note || ""
      ]);
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rows.length, 5).setValues(rows);
      return createJsonResponse({ status: "success", message: `已寫入 ${rows.length} 筆紀錄` });
    }

    sheet.appendRow([
      data.date || "",
      data.target || "",
      data.category || "",
      data.value || "",
      data.note || ""
    ]);

    return createJsonResponse({ status: "success", message: "寫入成功" });

  } catch (err) {
    return createJsonResponse({ status: "error", message: err.toString() });
  }
}

function formatCellDateTime(val, tz) {
  if (val instanceof Date) {
    const timePart = Utilities.formatDate(val, tz, "HH:mm");
    const datePart = Utilities.formatDate(val, tz, "yyyy/MM/dd");
    return timePart === "00:00" ? datePart : `${datePart} ${timePart}`;
  }
  return String(val || "").replace(/-/g, "/").trim();
}

function normalizeDateTimeStr(str) {
  if (!str) return "";
  const cleaned = String(str).replace(/-/g, "/").trim();
  const match = cleaned.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})(?:\s+(\d{1,2}):(\d{1,2}))?/);
  if (match) {
    const y = match[1];
    const m = match[2].padStart(2, "0");
    const d = match[3].padStart(2, "0");
    if (match[4] !== undefined && match[5] !== undefined) {
      const hh = match[4].padStart(2, "0");
      const mm = match[5].padStart(2, "0");
      return `${y}/${m}/${d} ${hh}:${mm}`;
    }
    return `${y}/${m}/${d}`;
  }
  return cleaned;
}

function verifyRowMatch(sheet, rowNum, original, tz) {
  const row = sheet.getRange(rowNum, 1, 1, 5).getValues()[0];
  const current = {
    date: normalizeDateTimeStr(formatCellDateTime(row[0], tz)),
    target: String(row[1] || ""),
    category: String(row[2] || ""),
    value: String(row[3] || ""),
    note: String(row[4] || "")
  };

  return (
    current.date === normalizeDateTimeStr(original.date) &&
    current.target === String(original.target || "") &&
    current.category === String(original.category || "") &&
    current.value === String(original.value || "") &&
    current.note === String(original.note || "")
  );
}

function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.action === "history") {
      if (e.parameter.token !== SECRET_TOKEN) {
        return createJsonResponse({ status: "error", message: "驗證失敗：Token 錯誤" });
      }

      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = ss.getSheetByName(SHEET_NAME);
      if (!sheet) {
        return createJsonResponse({ status: "error", message: "找不到工作表：" + SHEET_NAME });
      }

      const lastRow = sheet.getLastRow();
      if (lastRow <= 1) {
        return createJsonResponse({ status: "success", records: [] });
      }

      const filterTarget = String(e.parameter.target || "").trim();
      const filterCategory = String(e.parameter.category || "").trim();
      const totalDataRows = lastRow - 1;
      const values = sheet.getRange(2, 1, totalDataRows, 5).getValues();
      const tz = ss.getSpreadsheetTimeZone();

      const matched = [];
      for (let i = values.length - 1; i >= 0; i--) {
        const row = values[i];
        const rowTarget = String(row[1] || "").trim();
        const rowCategory = String(row[2] || "").trim();

        if (filterTarget && rowTarget !== filterTarget) continue;
        if (filterCategory && rowCategory !== filterCategory) continue;

        matched.push({
          rowNumber: i + 2,
          date: formatCellDateTime(row[0], tz),
          target: rowTarget,
          category: rowCategory,
          value: String(row[3] || ""),
          note: String(row[4] || "")
        });

        if (matched.length >= 10) break;
      }

      return createJsonResponse({ status: "success", records: matched });
    }

    return createJsonResponse({ status: "ok", message: "Cat Care API is running" });

  } catch (err) {
    return createJsonResponse({ status: "error", message: err.toString() });
  }
}

function createJsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
