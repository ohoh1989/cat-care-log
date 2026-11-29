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

    // 3. 寫入資料 (對應欄位：日期 | 對象 | 照護項目 | 數值 | 備註)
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

function doGet(e) {
  try {
    // 若帶有 action=history 參數，則回傳最新 10 筆資料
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

      const startRow = Math.max(2, lastRow - 9);
      const numRows = lastRow - startRow + 1;
      const values = sheet.getRange(startRow, 1, numRows, 5).getValues();
      const tz = ss.getSpreadsheetTimeZone();

      const records = values.map(row => {
        let dateStr = row[0];
        if (dateStr instanceof Date) {
          dateStr = Utilities.formatDate(dateStr, tz, "yyyy/MM/dd");
        }
        return {
          date: String(dateStr || ""),
          target: String(row[1] || ""),
          category: String(row[2] || ""),
          value: String(row[3] || ""),
          note: String(row[4] || "")
        };
      }).reverse();

      return createJsonResponse({ status: "success", records: records });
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
