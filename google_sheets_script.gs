// انسخ هذا الكود وضعه في Google Sheets -> Extensions -> Apps Script
// ثم اضغط Deploy -> New deployment -> Web app (Who has access: Anyone)
// ثم انسخ رابط الـ Web app وضعه في متغير GOOGLE_SCRIPT_URL داخل index.html

function doPost(e) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        "التاريخ والوقت",
        "الاسم",
        "رقم الواتساب",
        "البريد الإلكتروني",
        "الباقة المطلوبة",
        "أهم احتياج في العيادة",
        "الرأي أو الاقتراح",
        "كود الخصم",
        "المصدر"
      ]);
    }
    var data = JSON.parse(e.postData.contents || "{}");
    sheet.appendRow([
      new Date().toLocaleString("ar-EG"),
      data.name || "",
      data.phone || "",
      data.email || "",
      data.plan || "",
      data.need || "",
      data.feedback || "",
      data.promo_code || "CALORA50",
      data.source || "waitlist"
    ]);
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, total: sheet.getLastRow() - 1 }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var count = Math.max(0, sheet.getLastRow() - 1);
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, total_reservations: count }))
    .setMimeType(ContentService.MimeType.JSON);
}
