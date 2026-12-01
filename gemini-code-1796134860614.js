const SHEET_NAME = "deadlines";

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(["json"]);
    sheet.appendRow(["[]"]);
  }
  return sheet;
}

function doGet() {
  const sheet = getSheet();
  const raw = sheet.getRange("A2").getValue();
  const list = raw ? JSON.parse(raw) : [];
  return ContentService
    .createTextOutput(JSON.stringify({ deadlines: list }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const sheet = getSheet();
  const body = JSON.parse(e.postData.contents || "{}");
  const list = Array.isArray(body.deadlines) ? body.deadlines : [];
  sheet.getRange("A2").setValue(JSON.stringify(list));
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, count: list.length }))
    .setMimeType(ContentService.MimeType.JSON);
}