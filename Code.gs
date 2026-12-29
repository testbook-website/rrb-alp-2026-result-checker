/**
 * RRB ALP Result Checker - Google Sheet lead collector
 * 1. Open your Google Sheet > Extensions > Apps Script
 * 2. Paste this code, Save
 * 3. Run "setup" once (authorize when asked) - it creates the header row
 * 4. Deploy > New deployment > Type: Web app
 *      Execute as: Me    |   Who has access: Anyone
 * 5. Copy the Deployment ID (or Web app URL) and share it.
 */

var SHEET_NAME = "RRB ALP Result";
var HEADERS = ["Timestamp", "Region", "Roll Number", "Name", "Mobile", "Result", "Page"];

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}

function setup() { getSheet_(); }

function clean_(v, max) {
  v = String(v || "").trim().slice(0, max || 100);
  // stop formula injection in the sheet
  if (/^[=+\-@]/.test(v)) v = "'" + v;
  return v;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var p = (e && e.parameter) || {};
    var roll = clean_(p.roll, 20);
    var mobile = clean_(p.mobile, 15);
    if (!/^\d{14}$/.test(roll) || !/^\d{10}$/.test(mobile)) {
      return json_({ ok: false, error: "invalid" });
    }
    getSheet_().appendRow([
      new Date(),
      clean_(p.region, 50),
      "'" + roll,          // keep as text so Sheets doesn't show 1.21E+13
      clean_(p.name, 60),
      "'" + mobile,
      clean_(p.result, 40),
      clean_(p.page, 300)
    ]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json_({ ok: true, service: "RRB ALP result checker" });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
