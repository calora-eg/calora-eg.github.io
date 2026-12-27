var SHEET_ID = "1X0BpiXgE29k_hsShuHFB1OV71p4w1cSTHYOQaAPlcdc";

function _normPhone(p) {
  var s = String(p || "").replace(/[^\d]/g, "");
  if (s.indexOf("0020") === 0) s = "0" + s.slice(4);
  else if (s.indexOf("20") === 0 && s.length === 12) s = "0" + s.slice(2);
  return s;
}

function _genUniqueCode(existingCodes) {
  var chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  for (var attempt = 0; attempt < 50; attempt++) {
    var code = "CAL50-";
    for (var i = 0; i < 6; i++) {
      code += chars.charAt(Math.floor(Math.random() * chars.length));
    }
    if (!existingCodes[code]) return code;
  }
  return "CAL50-" + String(Date.now()).slice(-6);
}

function doPost(e) {
  try {
    var sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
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
    var data = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : "{}");
    var normPhone = _normPhone(data.phone);
    var normEmail = String(data.email || "").trim().toLowerCase();

    var values = sheet.getDataRange().getValues();
    var existingCodes = {};
    for (var r = 1; r < values.length; r++) {
      var rowPhone = _normPhone(values[r][2]);
      var rowEmail = String(values[r][3] || "").trim().toLowerCase();
      var rowCode = String(values[r][7] || "").trim().toUpperCase();
      if (rowCode) existingCodes[rowCode] = true;

      if ((normPhone && rowPhone === normPhone) || (normEmail && rowEmail === normEmail)) {
        return ContentService
          .createTextOutput(JSON.stringify({
            ok: false,
            duplicate: true,
            promo_code: rowCode || "",
            message: "تم تسجيل حجزك مسبقاً بهذا الرقم أو البريد الإلكتروني"
          }))
          .setMimeType(ContentService.MimeType.JSON);
      }
    }

    var uniqueCode = _genUniqueCode(existingCodes);
    sheet.appendRow([
      new Date().toLocaleString("ar-EG"),
      data.name || "",
      data.phone || "",
      data.email || "",
      data.plan || "",
      data.need || "",
      data.feedback || "",
      uniqueCode,
      data.source || "waitlist"
    ]);
    return ContentService
      .createTextOutput(JSON.stringify({
        ok: true,
        duplicate: false,
        promo_code: uniqueCode,
        total: Math.max(0, sheet.getLastRow() - 1)
      }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet() {
  var sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
  return ContentService
    .createTextOutput(JSON.stringify({
      ok: true,
      total_reservations: Math.max(0, sheet.getLastRow() - 1)
    }))
    .setMimeType(ContentService.MimeType.JSON);
}
