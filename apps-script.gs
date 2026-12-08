const SHEET_NAME = "messages";

function doPost(e) {
  const p = (e && e.parameter) || {};

  if (p.website) return ContentService.createTextOutput("ok");

  const name = clean(p.name, 50) || "anon";
  const message = clean(p.message, 2000);
  if (!message) return ContentService.createTextOutput("empty");

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sheet.getLastRow() === 0) sheet.appendRow(["time", "name", "message"]);
    sheet.appendRow([new Date(), name, message]);
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput("ok");
}

function clean(value, max) {
  let s = String(value || "").trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
