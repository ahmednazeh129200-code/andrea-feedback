// ============================================================
//  أندريا – Google Apps Script لاستقبال تقييمات العملاء
//  انسخ هذا الكود كله وضعه في Google Apps Script
// ============================================================

const SHEET_ID = "1W6Vi7I9GSvepVNROlxBfoEHbGUmF4LgWSmvnQ0OSSh0";
const SHEET_NAME = "تقييم Andrea";

function doPost(e) {
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];

    // أضف الـ Headers لو الشيت فاضي
    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        "التاريخ والوقت",
        "الاسم",
        "رقم الموبايل",
        "الطعام ⭐",
        "الخدمة ⭐",
        "الأجواء ⭐",
        "التقييم العام ⭐",
        "تعليق"
      ]);
      // تنسيق الـ Header Row
      const headerRange = sheet.getRange(1, 1, 1, 8);
      headerRange.setBackground("#1f3327");
      headerRange.setFontColor("#c9a24b");
      headerRange.setFontWeight("bold");
      headerRange.setHorizontalAlignment("center");
      sheet.setFrozenRows(1);
    }

    // استخرج البيانات من الـ form
    const params = e.parameter;
    const timestamp = new Date().toLocaleString("ar-EG", {
      timeZone: "Africa/Cairo",
      dateStyle: "short",
      timeStyle: "short"
    });

    const name     = params.name     || "—";
    const phone    = params.phone    || "—";
    const food     = params.food     || "—";
    const service  = params.service  || "—";
    const ambiance = params.ambiance || "—";
    const overall  = params.overall  || "—";
    const comment  = params.comment  || "—";

    sheet.appendRow([timestamp, name, phone, food, service, ambiance, overall, comment]);

    // ضبط عرض الأعمدة تلقائياً
    sheet.autoResizeColumns(1, 8);

    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// دالة للاختبار اليدوي من داخل Apps Script
function testSetup() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  Logger.log("اتصل بالشيت بنجاح: " + ss.getName());
}
