/**
 * مِداد PDF — جمع بريد المشتركين في التحديثات داخل جدول Google Sheets
 * يُلصق هذا الكود في: الجدول ← الإضافات (Extensions) ← Apps Script
 * ثم يُنشر كتطبيق ويب (انظر SETUP-ar.md).
 */
const SHEET_NAME = "المشتركون";

function doPost(e) {
  const p = (e && e.parameter) || {};
  // حقل خفي لا يملؤه إلا الروبوتات
  if (p.website) return reply_({ ok: true });

  const email = String(p.email || "").trim().toLowerCase();
  const valid = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email) && email.length <= 254;
  if (!valid || p.consent !== "yes") return reply_({ ok: false, error: "invalid" });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(["تاريخ التسجيل", "البريد الإلكتروني", "الموافقة على التحديثات", "لغة المتصفح", "المصدر", "ملغى"]);
      sh.setFrozenRows(1);
    }
    // تجنّب التكرار: البريد نفسه لا يُسجَّل مرتين
    const n = sh.getLastRow() - 1;
    const emails = n > 0 ? sh.getRange(2, 2, n, 1).getValues().map(function (r) { return String(r[0]).toLowerCase(); }) : [];
    if (emails.indexOf(email) === -1) {
      sh.appendRow([new Date(), email, "نعم", String(p.lang || "").slice(0, 20), String(p.source || "").slice(0, 80), ""]);
    }
  } finally {
    lock.releaseLock();
  }
  return reply_({ ok: true });
}

// فتح رابط التطبيق في المتصفح يعرض هذه الرسالة (للتأكد من أنه يعمل)
function doGet() {
  return ContentService.createTextOutput("Midad PDF subscribers endpoint is running.");
}

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
