/**
 * Features
 *  1. Custom menu "MIS Tools"
 *  2. Low stock alert email (Inventory status)
 *  3. Overdue dispatch alert email (Dispatch status)
 *  4. Daily MIS summary email with dashboard KPIs
 *  5. Dashboard PDF export to Drive
 *  6. Data checks on Production_Log and QC_Log
 *  7. One click daily trigger setup
 *
 * Setup: Extensions > Apps Script > paste this file > run onOpen once > authorise.
 */

var CONFIG = {
  recipients: "",              // comma separated emails; blank = sheet owner
  pdfFolderName: "MIS Reports",
  reportTitle: "Factory MIS Daily Summary"
};

function getRecipients_() {
  return CONFIG.recipients || Session.getEffectiveUser().getEmail();
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("MIS Tools")
    .addItem("Send daily summary now", "sendDailySummary")
    .addItem("Send low stock alert", "sendLowStockAlert")
    .addItem("Send overdue dispatch alert", "sendOverdueDispatchAlert")
    .addItem("Export dashboard PDF", "exportDashboardPdf")
    .addSeparator()
    .addItem("Run data checks", "runDataChecks")
    .addItem("Schedule daily 8 AM summary", "createDailyTrigger")
    .addToUi();
}

/** Reads KPI cards from the Dashboard (labels in row 4/7, values in row 5/8). */
function getKpis_() {
  var ws = SpreadsheetApp.getActive().getSheetByName("Dashboard");
  var map = {};
  [[4, 5], [7, 8]].forEach(function (pair) {
    var labels = ws.getRange(pair[0], 1, 1, 12).getDisplayValues()[0];
    var values = ws.getRange(pair[1], 1, 1, 12).getDisplayValues()[0];
    for (var c = 0; c < 12; c += 2) {
      if (labels[c]) map[labels[c]] = values[c];
    }
  });
  return map;
}

/** Daily summary email. */
function sendDailySummary() {
  var k = getKpis_();
  var rows = Object.keys(k).map(function (name) {
    return "<tr><td style='padding:4px 12px;border:1px solid #ccc'>" + name +
           "</td><td style='padding:4px 12px;border:1px solid #ccc;text-align:right'><b>" +
           k[name] + "</b></td></tr>";
  }).join("");
  var html = "<div style='font-family:Arial,sans-serif;font-size:13px'>" +
    "<h3>" + CONFIG.reportTitle + "</h3>" +
    "<p>Report date: " + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd MMM yyyy") + "</p>" +
    "<table style='border-collapse:collapse'>" + rows + "</table>" +
    "<p>Open the workbook for machine wise OEE, downtime and defect detail.</p></div>";
  MailApp.sendEmail({
    to: getRecipients_(),
    subject: CONFIG.reportTitle + " | " + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd MMM"),
    htmlBody: html
  });
}

/** Emails every material at or below reorder level. */
function sendLowStockAlert() {
  var ws = SpreadsheetApp.getActive().getSheetByName("Inventory");
  var data = ws.getDataRange().getValues();
  var lines = [];
  for (var i = 1; i < data.length; i++) {
    var status = data[i][13];
    if (status === "REORDER NOW" || status === "STOCK-OUT") {
      lines.push(data[i][0] + " " + data[i][1] + ": closing " + data[i][6] + " " + data[i][2] +
                 ", reorder level " + data[i][7] + ", cover " + Number(data[i][10]).toFixed(1) + " days (" + status + ")");
    }
  }
  if (!lines.length) { SpreadsheetApp.getActive().toast("No items below reorder level."); return; }
  MailApp.sendEmail(getRecipients_(), "Low stock alert: " + lines.length + " item(s)",
    "These materials need a purchase request:\n\n" + lines.join("\n"));
}

/** Emails all overdue dispatch orders. */
function sendOverdueDispatchAlert() {
  var ws = SpreadsheetApp.getActive().getSheetByName("Dispatch");
  var data = ws.getDataRange().getValues();
  var lines = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][7] === "OVERDUE") {
      var promised = Utilities.formatDate(new Date(data[i][4]), Session.getScriptTimeZone(), "dd MMM");
      lines.push(data[i][0] + " | " + data[i][1] + " | " + data[i][2] + " | qty " + data[i][3] +
                 " | promised " + promised + " | " + data[i][8] + " days late");
    }
  }
  if (!lines.length) { SpreadsheetApp.getActive().toast("No overdue orders."); return; }
  MailApp.sendEmail(getRecipients_(), "Overdue dispatch alert: " + lines.length + " order(s)",
    "Orders past promised date and not dispatched:\n\n" + lines.join("\n"));
}

/** Saves the Dashboard sheet as a PDF in a Drive folder. */
function exportDashboardPdf() {
  var ss = SpreadsheetApp.getActive();
  var ws = ss.getSheetByName("Dashboard");
  var url = "https://docs.google.com/spreadsheets/d/" + ss.getId() + "/export?format=pdf" +
    "&gid=" + ws.getSheetId() + "&size=A4&portrait=false&fitw=true&gridlines=false&sheetnames=false";
  var blob = UrlFetchApp.fetch(url, {
    headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() }
  }).getBlob();
  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd_HHmm");
  blob.setName("MIS_Dashboard_" + stamp + ".pdf");
  var folders = DriveApp.getFoldersByName(CONFIG.pdfFolderName);
  var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(CONFIG.pdfFolderName);
  var file = folder.createFile(blob);
  SpreadsheetApp.getActive().toast("Saved: " + file.getName());
}

/** Flags bad entries in Production_Log and QC_Log with a red background and a note. */
function runDataChecks() {
  var ss = SpreadsheetApp.getActive();
  var issues = [];

  var prod = ss.getSheetByName("Production_Log");
  var p = prod.getDataRange().getValues();
  prod.getRange(2, 1, Math.max(p.length - 1, 1), 19).setBackground(null);
  for (var i = 1; i < p.length; i++) {
    if (!p[i][0]) continue;
    var r = i + 1, msg = [];
    if (p[i][4] > p[i][3] * 1.3) msg.push("Actual exceeds 130% of plan");
    if (p[i][6] > p[i][5]) msg.push("Downtime exceeds planned run time");
    if (p[i][6] > 0 && !p[i][7]) msg.push("Downtime reason missing");
    if (p[i][9] > p[i][4]) msg.push("Rejected exceeds actual");
    if (msg.length) {
      prod.getRange(r, 1, 1, 19).setBackground("#F8CBAD");
      prod.getRange(r, 1).setNote(msg.join("; "));
      issues.push("Production_Log row " + r + ": " + msg.join("; "));
    }
  }

  var qc = ss.getSheetByName("QC_Log");
  var q = qc.getDataRange().getValues();
  qc.getRange(2, 1, Math.max(q.length - 1, 1), 7).setBackground(null);
  for (var j = 1; j < q.length; j++) {
    if (!q[j][0]) continue;
    var rr = j + 1, m2 = [];
    if (!q[j][3]) m2.push("Defect type missing");
    if (!(q[j][4] > 0)) m2.push("Defect qty must be above zero");
    if (q[j][5] !== "Rework" && q[j][5] !== "Scrap") m2.push("Disposition must be Rework or Scrap");
    if (m2.length) {
      qc.getRange(rr, 1, 1, 7).setBackground("#F8CBAD");
      qc.getRange(rr, 1).setNote(m2.join("; "));
      issues.push("QC_Log row " + rr + ": " + m2.join("; "));
    }
  }

  SpreadsheetApp.getUi().alert(issues.length
    ? issues.length + " issue(s) found and highlighted:\n\n" + issues.slice(0, 15).join("\n")
    : "All data checks passed.");
}

/** Creates a daily 8 AM trigger for the summary email (removes old copies first). */
function createDailyTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "sendDailySummary") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("sendDailySummary").timeBased().everyDays(1).atHour(8).create();
  SpreadsheetApp.getActive().toast("Daily 8 AM summary scheduled.");
}
