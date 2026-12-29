/**
 * Google Apps Script — Hridaya Shakti Landing Page Form -> Google Sheet
 * Duplicate Mobile Number Prevention Enabled (LockService + 10-digit normalization)
 *
 * SETUP:
 * 1. Open your Google Sheet -> Extensions -> Apps Script
 * 2. Paste this entire code into Code.gs and Save (Ctrl + S)
 * 3. Click Deploy -> New deployment -> Select type: Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Click Deploy -> Authorize access -> Copy the Web app URL
 * 5. Paste that URL into SHEET_URL inside index.html
 */

var SHEET_NAME = "Leads";

function doGet() {
  return jsonResponse({ status: "ok", message: "Hridaya Shakti Leads Web App is running." });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    // Prevent race conditions if two submissions arrive at the exact same moment
    lock.waitLock(10000);

    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    var data;
    try {
      data = JSON.parse(raw);
    } catch (_) {
      data = (e && e.parameter) ? e.parameter : {};
    }

    var name = String(data.name || data.n || "").trim();
    var phone = normalizePhone(data.phone || data.p || "");
    var city = String(data.city || data.c || "").trim();

    if (!name || !city) {
      return jsonResponse({ status: "error", message: "Please fill in your name and city." });
    }
    if (!/^[6-9]\d{9}$/.test(phone)) {
      return jsonResponse({ status: "error", message: "Please enter a valid 10-digit mobile number." });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow(["Timestamp", "Name", "Mobile", "City", "Source"]);
      sheet.getRange(1, 1, 1, 5).setFontWeight("bold");
      sheet.setFrozenRows(1);
    } else if (sheet.getLastRow() === 0) {
      sheet.appendRow(["Timestamp", "Name", "Mobile", "City", "Source"]);
      sheet.getRange(1, 1, 1, 5).setFontWeight("bold");
      sheet.setFrozenRows(1);
    }

    // Check Column C (Mobile) for duplicate numbers
    var lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      var existing = sheet.getRange(2, 3, lastRow - 1, 1).getDisplayValues();
      for (var i = 0; i < existing.length; i++) {
        if (normalizePhone(existing[i][0]) === phone) {
          return jsonResponse({
            status: "duplicate",
            message: "This mobile number is already registered."
          });
        }
      }
    }

    var timestamp = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MM-yyyy hh:mm:ss a");
    sheet.appendRow([
      timestamp,
      safeCell(name),
      "'" + phone, // Store strictly as plain text so Sheets never formats it
      safeCell(city),
      "Hridaya Shakti LP"
    ]);

    return jsonResponse({
      status: "success",
      message: "Thank you! Your request has been submitted."
    });
  } catch (err) {
    return jsonResponse({
      status: "error",
      message: "Server error. Please try again."
    });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function normalizePhone(val) {
  var digits = String(val || "").replace(/\D/g, "");
  if (digits.length > 10) {
    digits = digits.slice(-10);
  }
  return digits;
}

// Prevent spreadsheet formula injection
function safeCell(val) {
  var s = String(val || "");
  return /^[=+\-@\t\r]/.test(s) ? "'" + s : s;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
