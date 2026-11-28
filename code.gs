/**
 * PG ADMISSION & HOSTEL ALLOTMENT PORTAL  —  Code.gs
 * Deploy as Web App:  Execute as = Me   |   Who has access = Anyone
 * Admin password: Project Settings > Script Properties > ADMIN_PASSWORD
 */

// ===================== CONFIG =====================
var SHEET_ID    = "1CEogPTNdynIa9Cd2tjlk1kv_vrCPHqOjpkxyjby0qe8";
var SHEET_NAME  = "Sheet1";
var INSTITUTE   = "Office of Post-Graduate Admissions";
var INSTITUTE_SUB = "University Residency & Housing Allocation Committee";
var TZ          = "Asia/Kolkata";
var APP_PREFIX  = "PG2026-";

var HEADERS = ["Timestamp", "Student Name", "Applicant Email", "Phone Number",
  "PG Degree Specialization", "Graduation Percentage / CGPA", "Staying Duration Preference",
  "Room Type Preference", "Status", "Email Status", "Application No",
  "Access Token", "Decision Date", "Admin Remarks"];

var C = { TS:1, NAME:2, EMAIL:3, PHONE:4, DEGREE:5, MARKS:6, DURATION:7, ROOM:8,
          STATUS:9, MAIL:10, APPNO:11, TOKEN:12, DECIDED:13, REMARKS:14 };

// ===================== MENU (inside the Sheet) =====================
function onOpen() {
  SpreadsheetApp.getUi().createMenu("🛡️ PG Admissions")
    .addItem("1. Set up sheet headers (run once)", "setupSheet")
    .addItem("2. Show admin dashboard link", "showAdminLink")
    .addToUi();
}

function setupSheet() {
  var sh = getSheet_();
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight("bold").setBackground("#111827").setFontColor("#ffffff");
  sh.setFrozenRows(1);
  sh.getRange("D:D").setNumberFormat("@");
  sh.getRange("A:A").setNumberFormat("dd-MMM-yyyy hh:mm");
  SpreadsheetApp.getUi().alert("Headers ready. Now set ADMIN_PASSWORD in Project Settings > Script Properties.");
}

function showAdminLink() {
  SpreadsheetApp.getUi().alert("Admin dashboard:\n\n" + ScriptApp.getService().getUrl() + "?page=admin");
}

// ===================== ROUTER =====================
function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    if (p.page === "admin") {
      return HtmlService.createHtmlOutputFromFile("Admin")
        .setTitle("PG Admissions — Admin").addMetaTag("viewport", "width=device-width, initial-scale=1.0");
    }
    if (p.page === "print") {
      return renderPrint_(getPrintData_(p.id, p.t));
    }
  } catch (err) {
    return HtmlService.createHtmlOutput("<pre style='font:14px monospace;padding:20px'>Error: " + esc_(err.message) + "</pre>");
  }
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("PG Residency Admission Portal").addMetaTag("viewport", "width=device-width, initial-scale=1.0");
}

// ===================== HELPERS =====================
function getSheet_() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  return ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
}
function clean_(v, max) {
  v = String(v == null ? "" : v).trim().substring(0, max || 120);
  return /^[=+\-@]/.test(v) ? "'" + v : v;     // blocks spreadsheet formula injection
}
function fmt_(d, f) { return (d instanceof Date) ? Utilities.formatDate(d, TZ, f || "dd MMM yyyy, hh:mm a") : String(d || ""); }
function receiptUrl_(appNo, token) {
  return ScriptApp.getService().getUrl() + "?page=print&id=" + encodeURIComponent(appNo) + "&t=" + token;
}
function findRow_(sh, appNo) {
  var last = sh.getLastRow(); if (last < 2) return -1;
  var ids = sh.getRange(2, C.APPNO, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]).trim().toUpperCase() === String(appNo).trim().toUpperCase()) return i + 2;
  return -1;
}
function rowToObj_(r, rowNum) {
  return { row: rowNum, timestamp: fmt_(r[C.TS-1]), name: r[C.NAME-1], email: r[C.EMAIL-1],
    phone: String(r[C.PHONE-1]), degree: r[C.DEGREE-1], marks: String(r[C.MARKS-1]),
    duration: r[C.DURATION-1], room: r[C.ROOM-1], status: r[C.STATUS-1] || "Pending",
    mail: r[C.MAIL-1], appNo: r[C.APPNO-1], token: r[C.TOKEN-1],
    decided: fmt_(r[C.DECIDED-1]), remarks: r[C.REMARKS-1] };
}

// ===================== PUBLIC: SUBMIT =====================
function submitApplication(f) {
  try {
    var name = clean_(f.name, 80), email = String(f.email || "").trim().toLowerCase().substring(0, 120),
        phone = String(f.phone || "").replace(/\D/g, "").slice(-10),
        degree = clean_(f.degree), marks = clean_(f.marks, 30),
        duration = clean_(f.duration), room = clean_(f.room);

    if (name.length < 3) return { status: "error", message: "Please enter your full name." };
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { status: "error", message: "Enter a valid email address." };
    if (!/^[6-9]\d{9}$/.test(phone)) return { status: "error", message: "Enter a valid 10-digit Indian mobile number." };
    if (!marks || !degree || !duration || !room) return { status: "error", message: "Please fill all fields." };

    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    var appNo, token, row;
    try {
      var sh = getSheet_();
      var last = sh.getLastRow();
      if (last > 1) {   // block duplicate active applications from the same email
        var data = sh.getRange(2, 1, last - 1, C.REMARKS).getValues();
        for (var i = 0; i < data.length; i++) {
          if (String(data[i][C.EMAIL-1]).toLowerCase() === email && data[i][C.STATUS-1] !== "Rejected")
            return { status: "error", message: "An application with this email already exists (" + data[i][C.APPNO-1] + "). Use the Track tab." };
        }
      }
      row = Math.max(last, 1) + 1;
      appNo = APP_PREFIX + Utilities.formatString("%04d", row - 1);
      token = Utilities.getUuid().replace(/-/g, "").substring(0, 16);
      sh.getRange(row, C.PHONE).setNumberFormat("@");
      sh.getRange(row, C.APPNO, 1, 2).setNumberFormat("@");   // Application No + Token stay text
      sh.getRange(row, 1, 1, C.REMARKS).setValues([[new Date(), name, email, phone, degree, marks,
        duration, room, "Pending", "Pending", appNo, token, "", ""]]);
      SpreadsheetApp.flush();
    } finally { lock.releaseLock(); }

    var url = receiptUrl_(appNo, token), mailStatus;
    try {
      MailApp.sendEmail({
        to: email, name: INSTITUTE,
        body: "Application received. Your application number is " + appNo + ". Use it with your mobile number to track status.",
        subject: "Application Received — " + appNo,
        htmlBody: mailShell_("Application received",
          "<p>Dear <b>" + esc_(name) + "</b>,</p><p>We have received your PG admission &amp; housing application.</p>" +
          idBox_(appNo) + "<p><b>Course:</b> " + esc_(degree) + "<br><b>Room:</b> " + esc_(room) + "</p>" +
          "<p>Status: <b>Pending review</b>. You will receive another email once a decision is made.</p>" +
          "<p><a href='" + url + "'>View / print your receipt</a></p>")
      });
      mailStatus = "Acknowledgement sent";
    } catch (m) { mailStatus = "Ack failed: " + m.message; }
    getSheet_().getRange(row, C.MAIL).setValue(mailStatus);

    return { status: "success", appNo: appNo, url: url };
  } catch (err) {
    return { status: "error", message: "Server error: " + err.message };
  }
}

// ===================== PUBLIC: TRACK =====================
function trackApplication(appNo, phone) {
  try {
    appNo = String(appNo || "").trim().toUpperCase();
    phone = String(phone || "").replace(/\D/g, "").slice(-10);
    var sh = getSheet_(), row = findRow_(sh, appNo);
    if (row < 0) return { status: "error", message: "Application not found." };
    var o = rowToObj_(sh.getRange(row, 1, 1, C.REMARKS).getValues()[0], row);
    if (String(o.phone).replace(/\D/g, "").slice(-10) !== phone)
      return { status: "error", message: "Application number and phone do not match." };
    return { status: "success", name: o.name, appStatus: o.status, remarks: o.remarks,
             decided: o.decided, room: o.room, url: receiptUrl_(o.appNo, o.token) };
  } catch (e) { return { status: "error", message: e.message }; }
}

// ===================== PRINT DATA =====================
function getPrintData_(appNo, token) {
  if (!appNo || !token) return null;
  var sh = getSheet_(), row = findRow_(sh, appNo);
  if (row < 0) return null;
  var o = rowToObj_(sh.getRange(row, 1, 1, C.REMARKS).getValues()[0], row);
  if (String(o.token).trim() !== String(token).trim()) return null;
  o.today = fmt_(new Date(), "dd MMM yyyy");
  return o;
}

// ===================== ADMIN =====================
function adminLogin(password) {
  var cache = CacheService.getScriptCache();
  if (Number(cache.get("adm_fail") || 0) >= 5)
    return { status: "error", message: "Too many attempts. Try again in 15 minutes." };
  var real = PropertiesService.getScriptProperties().getProperty("ADMIN_PASSWORD");
  if (!real) return { status: "error", message: "ADMIN_PASSWORD not set in Script Properties." };
  if (String(password) !== real) {
    cache.put("adm_fail", String(Number(cache.get("adm_fail") || 0) + 1), 900);
    return { status: "error", message: "Wrong password." };
  }
  var tok = Utilities.getUuid();
  cache.put("adm_" + tok, "1", 21600);   // 6 hours
  return { status: "success", token: tok };
}
function requireAdmin_(tok) {
  if (!tok || !CacheService.getScriptCache().get("adm_" + tok)) throw new Error("Session expired. Please log in again.");
}

function adminList(tok) {
  try {
    requireAdmin_(tok);
    var sh = getSheet_(), last = sh.getLastRow(), out = [];
    if (last > 1) {
      var data = sh.getRange(2, 1, last - 1, C.REMARKS).getValues();
      for (var i = 0; i < data.length; i++) {
        if (!data[i][C.NAME-1]) continue;
        var o = rowToObj_(data[i], i + 2);
        o.url = receiptUrl_(o.appNo, o.token); delete o.token;
        out.push(o);
      }
    }
    return { status: "success", rows: out.reverse() };
  } catch (e) { return { status: "error", message: e.message }; }
}

function adminDecide(tok, appNo, decision, remarks) {
  try {
    requireAdmin_(tok);
    if (decision !== "Approved" && decision !== "Rejected") throw new Error("Invalid decision.");
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    var sh = getSheet_(), row = findRow_(sh, appNo), o;
    try {
      if (row < 0) throw new Error("Application not found.");
      sh.getRange(row, C.STATUS).setValue(decision);
      sh.getRange(row, C.DECIDED).setValue(new Date());
      sh.getRange(row, C.REMARKS).setValue(clean_(remarks, 300));
      SpreadsheetApp.flush();
      o = rowToObj_(sh.getRange(row, 1, 1, C.REMARKS).getValues()[0], row);
    } finally { lock.releaseLock(); }

    var mailStatus = sendDecisionMail_(o, decision);
    sh.getRange(row, C.MAIL).setValue(mailStatus);
    return { status: "success", mail: mailStatus };
  } catch (e) { return { status: "error", message: e.message }; }
}

// ===================== SHARED: DECISION EMAIL =====================
function sendDecisionMail_(o, decision) {
  if (!o.email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(o.email))) return "EMAIL FAILED: no valid applicant email";
    var url = receiptUrl_(o.appNo, o.token), body, subject;
    if (decision === "Approved") {
      subject = "ADMISSION & HOUSING APPROVED — " + o.appNo;
      body = "<p>Dear <b>" + esc_(o.name) + "</b>,</p><p>Congratulations! Your PG admission and housing application has been <b style='color:#059669'>APPROVED</b>.</p>" +
        idBox_(o.appNo) + "<p><b>Course:</b> " + esc_(o.degree) + "<br><b>Housing:</b> " + esc_(o.room) +
        "<br><b>Tenure:</b> " + esc_(o.duration) + "</p>" +
        (o.remarks ? "<p><i>Note: " + esc_(o.remarks) + "</i></p>" : "") +
        "<p><a href='" + url + "' style='background:#111827;color:#fff;padding:10px 18px;border-radius:8px;text-decoration:none'>Download Allotment Letter</a></p>" +
        "<p>Please report to campus within 48 hours with original documents.</p>";
    } else {
      subject = "Application Update — " + o.appNo;
      body = "<p>Dear <b>" + esc_(o.name) + "</b>,</p><p>We regret to inform you that your application <b>" + o.appNo +
        "</b> could not be approved at this time.</p>" +
        (o.remarks ? "<p><b>Reason:</b> " + esc_(o.remarks) + "</p>" : "") +
        "<p>You may re-apply or contact the admissions desk for clarification.</p>";
    }
    var mailStatus;
    try {
      MailApp.sendEmail({ to: o.email, name: INSTITUTE, subject: subject, body: subject + " — Application No: " + o.appNo + ". Please view this email in an HTML-capable mail app.", htmlBody: mailShell_(subject, body) });
      mailStatus = decision + " email sent " + fmt_(new Date(), "dd MMM, hh:mm a");
    } catch (m) { mailStatus = "EMAIL FAILED: " + m.message; }
  return mailStatus;
}

// ===================== OWNER APPROVES DIRECTLY IN THE SHEET =====================
// Installable trigger: when you change the Status cell (column I) to Approved / Rejected, the email goes out.
function onSheetEdit(e) {
  try {
    if (!e || !e.range) return;
    var sh = e.range.getSheet();
    if (sh.getName() !== getSheet_().getName()) return;
    if (e.range.getColumn() > C.STATUS || e.range.getLastColumn() < C.STATUS) return;   // edit must include Status column
    var first = Math.max(e.range.getRow(), 2), last = e.range.getLastRow();
    for (var row = first; row <= last; row++) {
      var vals = sh.getRange(row, 1, 1, C.REMARKS).getValues()[0];
      var status = String(vals[C.STATUS-1]).trim();
      if (status !== "Approved" && status !== "Rejected") continue;
      if (!vals[C.NAME-1]) continue;
      if (String(vals[C.MAIL-1]).indexOf(status + " email sent") === 0) continue;   // already emailed, don't repeat

      if (!vals[C.APPNO-1] || !vals[C.TOKEN-1]) {   // row typed in by hand: give it an application no + token
        sh.getRange(row, C.APPNO, 1, 2).setNumberFormat("@");
        if (!vals[C.APPNO-1]) vals[C.APPNO-1] = APP_PREFIX + Utilities.formatString("%04d", row - 1);
        if (!vals[C.TOKEN-1]) vals[C.TOKEN-1] = Utilities.getUuid().replace(/-/g, "").substring(0, 16);
        sh.getRange(row, C.APPNO).setValue(vals[C.APPNO-1]);
        sh.getRange(row, C.TOKEN).setValue(vals[C.TOKEN-1]);
      }
      if (!vals[C.DECIDED-1]) sh.getRange(row, C.DECIDED).setValue(new Date());
      var o = rowToObj_(vals, row);
      sh.getRange(row, C.MAIL).setValue(sendDecisionMail_(o, status));
    }
  } catch (err) { Logger.log("onSheetEdit error: " + err); }
}

// Run this ONCE from the editor. Creates the trigger + a Pending/Approved/Rejected dropdown in the Status column.
function installSheetApprovalTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "onSheetEdit") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("onSheetEdit").forSpreadsheet(SHEET_ID).onEdit().create();
  getSheet_().getRange(2, C.STATUS, 1000, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(["Pending", "Approved", "Rejected"], true).setAllowInvalid(false).build());
  Logger.log("Done. Changing Status to Approved/Rejected in the sheet now sends the email.");
}

// Run to test email: shows the exact error in the Execution log if sending fails.
function testMail() {
  var me = Session.getEffectiveUser().getEmail();
  MailApp.sendEmail({ to: me, subject: "PG portal test mail", body: "If you can read this, email sending works.",
                      htmlBody: mailShell_("Test", "<p>If you can read this, email sending works.</p>") });
  Logger.log("Sent to " + me + ". Remaining daily quota: " + MailApp.getRemainingDailyQuota());
}

// ===================== EMAIL EVERY APPLICANT THEIR APPLICATION NO. =====================
// Run from the editor. Sends each applicant their own Application No + current status + receipt link.
// Skips rows that already received an email containing the number. Set FORCE = true to resend to everyone.
function sendApplicationNumbersToAll() {
  var FORCE = false;
  var sh = getSheet_(), last = sh.getLastRow();
  if (last < 2) { Logger.log("No applicants yet."); return; }
  var sent = 0, skipped = 0, failed = 0;
  for (var row = 2; row <= last; row++) {
    var vals = sh.getRange(row, 1, 1, C.REMARKS).getValues()[0];
    if (!vals[C.NAME-1]) continue;
    var mail = String(vals[C.MAIL-1]);
    if (!FORCE && /^(Acknowledgement sent|Approved email sent|Rejected email sent|App no\. emailed)/.test(mail)) { skipped++; continue; }
    if (MailApp.getRemainingDailyQuota() < 1) { Logger.log("Daily email quota reached. Run again tomorrow."); break; }

    if (!vals[C.APPNO-1] || !vals[C.TOKEN-1]) {          // rows added by hand get a number + token
      sh.getRange(row, C.APPNO, 1, 2).setNumberFormat("@");
      if (!vals[C.APPNO-1]) vals[C.APPNO-1] = APP_PREFIX + Utilities.formatString("%04d", row - 1);
      if (!vals[C.TOKEN-1]) vals[C.TOKEN-1] = Utilities.getUuid().replace(/-/g, "").substring(0, 16);
      sh.getRange(row, C.APPNO).setValue(vals[C.APPNO-1]);
      sh.getRange(row, C.TOKEN).setValue(vals[C.TOKEN-1]);
    }
    var o = rowToObj_(vals, row);
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(o.email))) { sh.getRange(row, C.MAIL).setValue("EMAIL FAILED: no valid applicant email"); failed++; continue; }
    try {
      var subject = "Your Application Number — " + o.appNo;
      MailApp.sendEmail({
        to: o.email, name: INSTITUTE, subject: subject,
        body: "Dear " + o.name + ", your application number is " + o.appNo + ". Current status: " + o.status + ".",
        htmlBody: mailShell_(subject, "<p>Dear <b>" + esc_(o.name) + "</b>,</p><p>Here is your application number for the PG admission &amp; housing portal.</p>" +
          idBox_(o.appNo) + "<p><b>Course:</b> " + esc_(o.degree) + "<br><b>Room requested:</b> " + esc_(o.room) +
          "<br><b>Current status:</b> " + esc_(o.status) + "</p>" +
          "<p><a href='" + receiptUrl_(o.appNo, o.token) + "'>View / print your receipt</a></p>")
      });
      sh.getRange(row, C.MAIL).setValue("App no. emailed " + fmt_(new Date(), "dd MMM, hh:mm a"));
      sent++;
    } catch (err) { sh.getRange(row, C.MAIL).setValue("EMAIL FAILED: " + err.message); failed++; }
  }
  Logger.log("Sent: " + sent + " | Skipped (already emailed): " + skipped + " | Failed: " + failed +
             " | Quota left: " + MailApp.getRemainingDailyQuota());
}

// ===================== PRINT PAGE (built in code, no extra file needed) =====================
function renderPrint_(d) {
  var meta = "width=device-width, initial-scale=1.0";
  if (!d) {
    return HtmlService.createHtmlOutput("<div style='font-family:sans-serif;max-width:480px;margin:15vh auto;text-align:center'>" +
      "<h2>Document not found</h2><p>This link is invalid. Use the Track tab on the portal with your application number.</p></div>")
      .setTitle("Not found").addMetaTag("viewport", meta);
  }
  var st = d.status, cls = st === "Approved" ? "green" : (st === "Rejected" ? "red" : "amber");
  var heading = st === "Approved" ? "LETTER OF ADMISSION &amp; HOUSING ALLOTMENT"
              : st === "Rejected" ? "APPLICATION OUTCOME NOTICE" : "APPLICATION ACKNOWLEDGEMENT RECEIPT";
  var intro = st === "Approved" ? "This is to certify that, following evaluation of academic records and institutional parameters, the committee has approved the admission and housing request of the candidate named below."
            : st === "Rejected" ? "We regret to inform you that the application below could not be approved at this time."
            : "This receipt confirms that your application was received on " + esc_(d.timestamp) + " and is under review. It is not an admission or allotment confirmation.";
  var outro = st === "Approved" ? "Please present this letter at the warden's desk with your original educational records within forty-eight hours to collect your room access."
            : st === "Pending" ? "Keep this application number safe. Check your status anytime on the portal using this number and your registered mobile number." : "";
  function row(k, v) { return "<tr><th>" + k + "</th><td>" + v + "</td></tr>"; }

  var h = "<!DOCTYPE html><html><head><meta charset='UTF-8'><title>Application " + esc_(d.appNo) + "</title>" +
  "<style>body{background:#f3f4f6;padding:30px 16px;font-family:Georgia,serif;color:#111827;margin:0}" +
  ".bar{max-width:800px;margin:0 auto 16px;display:flex;justify-content:space-between;align-items:center;font-family:sans-serif;font-size:12px;color:#6b7280}" +
  ".btn{background:#111827;color:#fff;border:none;padding:12px 22px;font-size:12px;border-radius:8px;cursor:pointer;text-transform:uppercase;font-weight:bold}" +
  ".letter{background:#fff;max-width:800px;margin:0 auto;padding:50px;border:1px solid #e5e7eb;position:relative}" +
  ".head{border-bottom:3px double #111827;padding-bottom:18px;margin-bottom:28px;text-align:center}" +
  ".t{font-size:24px;font-weight:800;letter-spacing:.05em;text-transform:uppercase}.s{font-family:sans-serif;font-size:11px;text-transform:uppercase;color:#6b7280;margin-top:5px;letter-spacing:.1em}" +
  ".meta{display:flex;justify-content:space-between;flex-wrap:wrap;font-family:sans-serif;font-size:13px;color:#4b5563;margin-bottom:26px}" +
  ".sal{font-size:16px;font-weight:700;margin-bottom:16px}.body{font-size:15px;line-height:1.8;text-align:justify;margin-bottom:22px}" +
  "table{width:100%;border-collapse:collapse;margin:20px 0;font-family:sans-serif;font-size:13px}th,td{border:1px solid #e5e7eb;padding:11px 14px;text-align:left}" +
  "th{background:#f9fafb;width:38%;text-transform:uppercase;font-size:11px;color:#6b7280}" +
  ".sig{margin-top:50px;float:right;text-align:center;width:220px;font-family:sans-serif;font-size:13px}.line{border-top:1px solid #111827;padding-top:8px;font-weight:700}" +
  ".stamp{position:absolute;right:40px;top:140px;transform:rotate(-12deg);border:3px solid;padding:6px 16px;font:bold 20px sans-serif;letter-spacing:.1em;opacity:.55}" +
  ".green{color:#059669;border-color:#059669}.amber{color:#b45309;border-color:#b45309}.red{color:#b91c1c;border-color:#b91c1c}" +
  "@media print{body{background:#fff;padding:0}.letter{border:none;padding:0}.bar{display:none!important}}</style></head><body>" +
  "<div class='bar'><span>Application <b>" + esc_(d.appNo) + "</b></span><button class='btn' onclick='window.print()'>Print / Save as PDF</button></div>" +
  "<div class='letter'><div class='head'><div class='t'>" + esc_(INSTITUTE) + "</div><div class='s'>" + esc_(INSTITUTE_SUB) + "</div></div>" +
  "<div class='stamp " + cls + "'>" + esc_(st.toUpperCase()) + "</div>" +
  "<div class='meta'><div>Application No: <b>" + esc_(d.appNo) + "</b></div><div>Date: <b>" + esc_(d.today) + "</b></div></div>" +
  "<div class='sal'>" + heading + "</div><div class='body'>" + intro + "</div><table>" +
  row("Candidate Name", "<b>" + esc_(d.name) + "</b>") + row("Email", esc_(d.email)) + row("Contact Number", esc_(d.phone)) +
  row("PG Specialization", esc_(d.degree)) + row("Graduation Marks", esc_(d.marks)) +
  row(st === "Approved" ? "Housing Allotted" : "Housing Requested", "<b>" + esc_(d.room) + "</b>") +
  row("Stay Tenure", esc_(d.duration)) + row("Applied On", esc_(d.timestamp)) +
  row("Status", "<b>" + esc_(st) + "</b>" + (d.decided ? " (" + esc_(d.decided) + ")" : "")) +
  (d.remarks ? row("Remarks", esc_(d.remarks)) : "") + "</table>" +
  "<div class='body'>" + outro + "</div>" +
  "<div class='sig'><div style='height:46px'></div><div class='line'>Convenor, Admissions</div><div style='font-size:11px;color:#6b7280'>Housing Evaluation Authority</div></div>" +
  "<div style='clear:both'></div></div></body></html>";
  return HtmlService.createHtmlOutput(h).setTitle("Application " + d.appNo).addMetaTag("viewport", meta);
}

function idBox_(appNo) {
  return "<div style='background:#f3f4f6;border:1px dashed #111827;border-radius:10px;padding:12px 16px;margin:14px 0;text-align:center'>" +
    "<div style='font-size:11px;color:#6b7280;text-transform:uppercase'>Your Application / Token No.</div>" +
    "<div style='font-size:22px;font-weight:bold;letter-spacing:.05em'>" + esc_(appNo) + "</div>" +
    "<div style='font-size:11px;color:#6b7280'>Keep this number. Use it with your mobile number to track your status.</div></div>";
}

// ===================== EMAIL TEMPLATE =====================
function esc_(s) {
  return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#39;");
}
function mailShell_(title, inner) {
  return "<div style='font-family:Arial,sans-serif;max-width:560px;margin:auto;border:1px solid #e5e7eb;border-radius:12px;overflow:hidden'>" +
    "<div style='background:#111827;color:#fff;padding:16px 22px;font-size:16px;font-weight:bold'>" + esc_(INSTITUTE) + "</div>" +
    "<div style='padding:22px;color:#111827;font-size:14px;line-height:1.6'>" + inner + "</div>" +
    "<div style='background:#f9fafb;padding:12px 22px;font-size:11px;color:#6b7280'>Automated message — please do not reply.</div></div>";
}
