/**
 * Nouveau sign-up form -> Google Sheet
 * Paste this into Extensions > Apps Script in your Google Sheet, then deploy as a web app.
 */
const SHEET_NAME = "Signups";

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow(["Timestamp", "First name", "Email", "City", "Pioneer", "Source"]);
      sheet.setFrozenRows(1);
    }
    const p = e.parameter || {};
    sheet.appendRow([
      new Date(),
      (p.name || "").slice(0, 100),
      (p.email || "").slice(0, 200),
      (p.city || "").slice(0, 100),
      p.pioneer === "Yes" ? "Yes" : "No",
      (p.source || "").slice(0, 200)
    ]);
    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
