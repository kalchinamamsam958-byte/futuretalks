// FutureTalks registrations backend (Google Apps Script + Google Sheet)
var SHEET_NAME = "Registrations";

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(["Time","Week","Name","Email","WhatsApp","Role/year","Company/college","Gender","Social media","Interest","Sent via"]);
  }
  return sh;
}

function clean_(v) {
  v = String(v == null ? "" : v).slice(0, 300);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var d = JSON.parse(e.postData.contents);
  sheet_().appendRow([new Date(), "W" + clean_(d.week), clean_(d.name), clean_(d.email), clean_(d.phone),
    clean_(d.role), clean_(d.org), clean_(d.gender), clean_(d.social), clean_(d.interest), clean_(d.via)]);
  return json_({ ok: true });
}

function doGet(e) {
  var vals = sheet_().getDataRange().getValues();
  var wk = "W" + (e.parameter.week || "");
  var week = 0;
  for (var i = 1; i < vals.length; i++) { if (String(vals[i][1]) === wk) week++; }
  return json_({ total: Math.max(vals.length - 1, 0), week: week });
}
