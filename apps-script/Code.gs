/**
 * Restore GLP-1s Advocate Worksheet
 *
 * 1. Receives each form submission and adds it as a row in the "Responses" tab.
 * 2. Fills in the one-page Advocate Profile with that person's answers, turns it
 *    into a PDF, and emails it to the address they entered.
 *
 * Paste this into Extensions > Apps Script in your Google Sheet, run
 * testProfileEmail once to approve the permissions, then redeploy
 * (Deploy > Manage deployments > Edit > Version: New version).
 */

const SHEET_NAME = "Responses";

// Who the email comes from (display name) and an optional reply-to address.
const SENDER_NAME = "Restore GLP-1s";
const REPLY_TO = ""; // e.g. "team@restoreglp1s.org"; leave blank to reply to the sheet owner

// [form field name, column header]
const COLUMNS = [
  ["timestamp", "Submitted at"],
  ["name", "Name"],
  ["email", "Email"],
  ["phone", "Phone"],
  ["location", "Zip code"],
  ["why_affect", "P1: How the cut affected me"],
  ["why_possible", "P1: How GLP-1 access improves my life"],
  ["why_30_seconds", "P1: 30 seconds with a legislator"],
  ["success_worth_it", "P2: Worth my time, win or lose"],
  ["success_lobby_day", "P2: Successful Lobby Day"],
  ["success_changes", "P2: What changes if we win"],
  ["success_obstacles", "P2: Obstacles and how to get ahead"],
  ["success_definition", "P2: Group's definition of success"],
  ["activities", "P3: Activities interested in"],
  ["activities_other", "P3: Other activity"],
  ["looking_forward", "P3: Looking forward to most"],
  ["attendance_needs", "P3: Needs to attend"],
  ["outreach", "P4: Outreach plan"],
  ["profile_status", "Profile emailed"]
];

// Activity options exactly as the form sends them, with the label shown on the profile.
const ACTIVITY_OPTIONS = [
  ["Legislative hearing or floor session", "Legislative hearing or floor session"],
  ["Speaking with reporters", "Speaking with reporters"],
  ["Social media", "Sharing on social media"],
  ["Group photo", "Group photo on the Capitol steps"],
  ["Advocate dinner or meetup", "Advocate dinner or meetup"]
];

function doPost(e) {
  const p = (e && e.parameter) || {};
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let rowNumber;
  let sheet;
  try {
    sheet = getSheet_();
    rowNumber = appendResponse_(sheet, p);
  } catch (err) {
    lock.releaseLock();
    return json_({ ok: false, error: String(err) });
  }
  lock.releaseLock();

  // Email the filled-in profile. A failure here never loses the saved answers.
  let status;
  try {
    status = sendProfile_(p);
  } catch (err) {
    status = "Error: " + String(err).slice(0, 200);
  }
  try {
    setCell_(sheet, rowNumber, "Profile emailed", status);
  } catch (err) { /* ignore */ }

  return json_({ ok: true });
}

/** Run this once from the editor to approve permissions and see a sample in your own inbox. */
function testProfileEmail() {
  const me = Session.getActiveUser().getEmail();
  const status = sendProfile_({
    name: "Sample Advocate",
    email: me,
    phone: "(916) 555-1234",
    location: "95814",
    why_affect: "I lost coverage in July and had to stop treatment. My blood sugar has gone back up.",
    why_possible: "With my GLP-1 I had more energy, kept my diabetes in check, and went back to work full time.",
    why_30_seconds: "This medication gave me my health back. Please restore coverage so people like me aren't forced to go without.",
    success_worth_it: "Knowing legislators heard real stories from people affected.",
    success_lobby_day: "Every target senator's office hears from a constituent.",
    success_changes: "People can get back to work and avoid expensive hospital stays.",
    success_obstacles: "Budget pressure. We get ahead of it by showing the long-term savings.",
    success_definition: "Success means restored coverage, a packed Capitol on Feb 10, and every advocate's story heard.",
    activities: "Speaking with reporters, Group photo",
    activities_other: "",
    looking_forward: "Meeting other advocates in person.",
    attendance_needs: "Wheelchair-accessible hotel room.",
    outreach: "Who: My sister Ana | Why they'd care: She cares for our mom | How I'll reach them: Phone call\nWho: Local diabetes support group | Why they'd care: Many members use Medi-Cal | How I'll reach them: Monthly meeting"
  });
  Logger.log("Sent to " + me + ": " + status);
}

// ---------- Sheet ----------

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

// Writes each answer under the column with the matching header, adding any missing
// headers at the end, so older versions of the tab keep working.
function appendResponse_(sheet, p) {
  const headerMap = headerMap_(sheet);

  // Each outreach contact gets its own columns: "Outreach N: Who / Why they'd care / How I'll reach them".
  const outreach = parseOutreach_(p.outreach);
  const outreachCells = {};
  outreach.forEach((r, i) => {
    const n = i + 1;
    [["Who", r.who], ["Why they'd care", r.why], ["How I'll reach them", r.how]].forEach(([label, value]) => {
      const header = "Outreach " + n + ": " + label;
      ensureHeader_(sheet, headerMap, header);
      outreachCells[header] = clean_(value);
    });
  });

  const width = sheet.getLastColumn();
  const row = new Array(width).fill("");
  COLUMNS.forEach(([key, header]) => {
    if (key === "profile_status") return;
    const col = headerMap[header];
    row[col - 1] = key === "timestamp" ? new Date() : clean_(p[key]);
  });
  Object.keys(outreachCells).forEach(header => { row[headerMap[header] - 1] = outreachCells[header]; });
  sheet.appendRow(row);
  return sheet.getLastRow();
}

// Adds a column header at the end if it isn't there yet.
function ensureHeader_(sheet, headerMap, header) {
  if (headerMap[header]) return;
  const col = sheet.getLastColumn() + 1;
  sheet.getRange(1, col).setValue(header).setFontWeight("bold");
  headerMap[header] = col;
}

function headerMap_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  const map = {};
  headers.forEach((h, i) => { if (h) map[h.trim()] = i + 1; });
  COLUMNS.forEach(([, header]) => {
    if (!map[header]) {
      const col = sheet.getLastColumn() + 1;
      sheet.getRange(1, col).setValue(header).setFontWeight("bold");
      map[header] = col;
    }
  });
  return map;
}

function setCell_(sheet, row, header, value) {
  const col = headerMap_(sheet)[header];
  sheet.getRange(row, col).setValue(value);
}

// Keeps answers as plain text so nothing a participant types is run as a formula.
function clean_(value) {
  const s = String(value || "").slice(0, 5000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- Email ----------

function sendProfile_(p) {
  const email = String(p.email || "").trim();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return "Skipped: no valid email";
  const name = String(p.name || "").trim() || "Advocate";
  const firstName = name.split(/\s+/)[0];

  const html = buildProfileHtml_(p);
  const pdf = Utilities.newBlob(html, "text/html", "profile.html")
    .getAs("application/pdf")
    .setName("Advocate Profile - " + name.replace(/[^\w .-]/g, "") + ".pdf");

  const body =
    '<div style="font-family:Arial,sans-serif;font-size:15px;color:#1F2937;line-height:1.5">' +
    "<p>Hi " + esc_(firstName) + ",</p>" +
    "<p>Thank you for filling out the advocate worksheet and for joining the fight to restore Medi-Cal coverage of GLP-1s.</p>" +
    "<p>Your Advocate Profile is attached. It brings together your story, what success looks like to you, " +
    "and your outreach plan. Keep it handy as you prepare for Lobby Day in Sacramento on February 10, 2027.</p>" +
    "<p>Your next step: draft your outreach plan before our December 15 meeting.</p>" +
    "<p>Thank you,<br>The Restore GLP-1s team</p></div>";

  const options = { name: SENDER_NAME, htmlBody: body, attachments: [pdf] };
  if (REPLY_TO) options.replyTo = REPLY_TO;
  MailApp.sendEmail(email, "Your Restore GLP-1s Advocate Profile", "Your Advocate Profile is attached.", options);
  return "Sent " + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MMM d, h:mm a");
}

// ---------- Profile (HTML, converted to PDF) ----------
// Built with tables and simple styles so Google's PDF converter lays it out reliably.

function esc_(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function ans_(s) {
  const t = String(s || "").trim();
  return t ? esc_(t).replace(/\n/g, "<br>") : '<span style="color:#9CA3AF">Not answered</span>';
}

function parseOutreach_(text) {
  return String(text || "").split("\n").map(line => {
    const out = { who: "", why: "", how: "" };
    line.split(" | ").forEach(part => {
      const i = part.indexOf(": ");
      if (i < 0) return;
      const label = part.slice(0, i).toLowerCase();
      const val = part.slice(i + 2);
      if (label.indexOf("who") === 0) out.who = val;
      else if (label.indexOf("why") === 0) out.why = val;
      else if (label.indexOf("how") === 0) out.how = val;
    });
    return out;
  }).filter(r => r.who || r.why || r.how);
}

function buildProfileHtml_(p) {
  const NAVY = "#132A36", TEAL = "#0F766E", AMBER = "#F2B544", MUTED = "#5B6472", LINE = "#E5E7EB";
  const lbl = t => '<div style="font-size:8pt;font-weight:bold;color:' + TEAL + ';text-transform:uppercase;letter-spacing:0.5px">' + t + "</div>";
  const h2 = t => '<div style="font-family:Arial,sans-serif;font-size:14pt;font-weight:bold;color:' + NAVY + ';margin:12pt 0 5pt">' + t + "</div>";
  const q = t => '<div style="font-size:9pt;font-weight:bold;color:' + NAVY + '">' + t + "</div>";
  const a = t => '<div style="font-size:10.5pt;color:#1F2937;margin-top:2pt">' + ans_(t) + "</div>";
  const rule = '<div style="border-top:1px solid ' + LINE + ';margin-top:10pt"></div>';

  const chosen = String(p.activities || "").split(",").map(s => s.trim()).filter(Boolean);
  const chosenLabels = ACTIVITY_OPTIONS.filter(([value]) => chosen.indexOf(value) >= 0).map(([, label]) => label);
  const activityList = chosenLabels.length
    ? chosenLabels.map(l => '<div style="font-size:10pt;margin-top:2pt">' + esc_(l) + "</div>").join("")
    : '<div style="font-size:10pt;margin-top:2pt;color:#9CA3AF">None selected</div>';

  let outreach = parseOutreach_(p.outreach);
  while (outreach.length < 5) outreach.push({ who: "", why: "", how: "" });
  const th = t => '<td style="-webkit-print-color-adjust:exact;print-color-adjust:exact;background:#E3F2EF;color:' + TEAL + ';font-size:8.5pt;font-weight:bold;padding:4pt 5pt">' + t + "</td>";
  const td = t => '<td style="border-bottom:1px solid ' + LINE + ';font-size:9.5pt;padding:5pt;vertical-align:top">' + esc_(t) + "</td>";
  const outreachRows = outreach.map(r => "<tr>" + td(r.who) + td(r.why) + td(r.how) + "</tr>").join("");

  const hasSuccess = ["success_worth_it", "success_lobby_day", "success_changes", "success_obstacles", "success_definition"]
    .some(k => String(p[k] || "").trim());

  const pair = (label, key) => '<td style="width:50%;vertical-align:top;padding:0 8pt 7pt 0;border-bottom:1px dashed #D1D5DB">' + q(label) + a(p[key]) + "</td>";

  return '<html><head><meta charset="utf-8"><style>@page{size:8.5in 11in;margin:0.45in 0.5in}*{-webkit-print-color-adjust:exact;print-color-adjust:exact}body{font-family:Arial,sans-serif;color:#1F2937;margin:0}table{border-collapse:collapse;width:100%}</style></head><body>' +
    // Header
    '<table><tr><td style="-webkit-print-color-adjust:exact;print-color-adjust:exact;background:' + NAVY + ';padding:16pt 18pt">' +
    '<div style="font-size:9pt;font-weight:bold;color:#9FD6CF;letter-spacing:1px">RESTORE GLP-1S</div>' +
    '<div style="font-family:Arial,sans-serif;font-size:24pt;font-weight:bold;color:#FFFFFF;margin-top:2pt">Advocate Profile</div>' +
    '<div style="font-size:10.5pt;font-weight:bold;color:' + AMBER + ';margin-top:3pt">Lobby Day &middot; February 10, 2027 &middot; Sacramento</div>' +
    "</td></tr></table>" +
    // Contact
    '<table style="margin-top:10pt"><tr>' +
    '<td style="vertical-align:top;padding-right:8pt">' + lbl("Name") + '<div style="font-size:11pt;margin-top:2pt">' + esc_(p.name) + "</div></td>" +
    '<td style="vertical-align:top;padding-right:8pt">' + lbl("Phone") + '<div style="font-size:11pt;margin-top:2pt">' + esc_(p.phone) + "</div></td>" +
    '<td style="vertical-align:top;padding-right:8pt">' + lbl("Email") + '<div style="font-size:11pt;margin-top:2pt">' + esc_(p.email) + "</div></td>" +
    '<td style="vertical-align:top">' + lbl("Zip") + '<div style="font-size:11pt;margin-top:2pt">' + esc_(p.location) + "</div></td>" +
    "</tr></table>" + rule +
    // My story
    h2("My Story") +
    '<table><tr>' +
    '<td style="width:50%;vertical-align:top;border:1px solid ' + LINE + ';padding:7pt 9pt">' + q("How the coverage cut affected me, my family, or my community") + a(p.why_affect) + "</td>" +
    '<td style="width:10pt"></td>' +
    '<td style="width:50%;vertical-align:top;border:1px solid ' + LINE + ';padding:7pt 9pt">' + q("How access to GLP-1s improves my life and/or my loved one's life") + a(p.why_possible) + "</td>" +
    "</tr></table>" +
    '<table style="margin-top:8pt"><tr><td style="-webkit-print-color-adjust:exact;print-color-adjust:exact;background:#FDF1D6;padding:9pt 12pt">' +
    q('<span style="font-family:Georgia,serif;font-size:18pt;color:' + AMBER + ';vertical-align:-4pt;margin-right:4pt">&ldquo;</span>If I had 30 seconds with a legislator, I would tell them:') +
    '<div style="font-family:Arial,sans-serif;font-size:12pt;color:' + NAVY + ';margin-top:3pt">' + ans_(p.why_30_seconds) + "</div>" +
    "</td></tr></table>" + rule +
    // Success (left out when the worksheet version has no success questions)
    (hasSuccess ? h2("What Success Looks Like") +
    "<table>" +
    "<tr>" + pair("Worth my time, win or lose", "success_worth_it") + pair("A successful Lobby Day", "success_lobby_day") + "</tr>" +
    '<tr><td style="height:5pt"></td><td></td></tr>' +
    "<tr>" + pair("What changes for Californians on Medi-Cal if we win", "success_changes") + pair("Challenges and how to get ahead of them", "success_obstacles") + "</tr>" +
    '<tr><td style="height:5pt"></td><td></td></tr>' +
    '<tr><td colspan="2" style="vertical-align:top;padding:0 0 7pt 0;border-bottom:1px dashed #D1D5DB">' + q("Our group's one-sentence definition of success") + a(p.success_definition) + "</td></tr>" +
    "</table>" + rule : "") +
    // Lobby Day + outreach
    '<table><tr>' +
    '<td style="width:42%;vertical-align:top;padding-right:14pt">' + h2("Lobby Day") + lbl("Interested in") +
    activityList +
    '<div style="margin-top:7pt">' + q("Other Activities") + a(p.activities_other) + "</div>" +
    '<div style="margin-top:7pt">' + q("Looking forward to most") + a(p.looking_forward) + "</div>" +
    '<div style="margin-top:6pt">' + q("Needs to attend") + a(p.attendance_needs) + "</div></td>" +
    '<td style="width:58%;vertical-align:top">' + h2("Outreach Plan") +
    "<table><tr>" + th("Who") + th("Why they'd care") + th("How I'll reach them") + "</tr>" + outreachRows + "</table></td>" +
    "</tr></table>" +
    '<div style="margin-top:14pt;font-size:8pt;color:#8A93A3">Restore GLP-1s &middot; Restoring Medi-Cal coverage of GLP-1s</div>' +
    "</body></html>";
}
