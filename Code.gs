/**
 * Restore GLP-1s Advocate Worksheet: receives form submissions and adds one row per participant.
 * Paste this into Extensions > Apps Script in your Google Sheet, then deploy it as a web app.
 */

const SHEET_NAME = "Responses";

// Column order in the sheet: [form field name, column header]
const COLUMNS = [
  ["timestamp", "Submitted at"],
  ["name", "Name"],
  ["email", "Email"],
  ["phone", "Phone"],
  ["location", "City or county"],
  ["q_why_lobby_day", "P1: Why Lobby Day?"],
  ["q_why_now", "P1: Why now?"],
  ["q_why_us", "P1: Why us?"],
  ["q_stuck_with_me", "P1: What stuck with me"],
  ["advocates", "P2: Advocates I met"],
  ["why_affect", "P3: How the cut affected me"],
  ["why_possible", "P3: What GLP-1s make possible"],
  ["why_join", "P3: Why I'm joining"],
  ["why_30_seconds", "P3: 30 seconds with a legislator"],
  ["success_changes", "P4: What changes if we win"],
  ["success_lobby_day", "P4: Successful Lobby Day"],
  ["success_worth_it", "P4: Worth my time, win or lose"],
  ["success_obstacles", "P4: Obstacles and how to get ahead"],
  ["success_definition", "P4: Group's definition of success"],
  ["activities", "P5: Activities interested in"],
  ["activities_other", "P5: Other activity"],
  ["looking_forward", "P5: Looking forward to most"],
  ["attendance_needs", "P5: Needs to attend"],
  ["outreach", "P6: Outreach plan"]
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getSheet_();
    const p = (e && e.parameter) || {};
    const row = COLUMNS.map(([key]) => key === "timestamp" ? new Date() : clean_(p[key]));
    sheet.appendRow(row);
    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(COLUMNS.map(([, header]) => header));
    sheet.getRange(1, 1, 1, COLUMNS.length).setFontWeight("bold").setWrap(true);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// Keeps answers as plain text so nothing a participant types is run as a spreadsheet formula.
function clean_(value) {
  const s = String(value || "").slice(0, 5000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
