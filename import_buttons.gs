/**
 * Account Tracker – Import Functions
 * ====================================
 * Paste this entire file into Extensions → Apps Script in your spreadsheet,
 * then Save.  Two functions appear below; they are triggered by the
 * "Import Evals from Staging" and "Import Payouts from Staging" buttons on
 * the Dashboard sheet.
 *
 * To link buttons after pasting:
 *   1. On the Dashboard sheet, click a button shape.
 *   2. Click the three-dot menu → Assign script.
 *   3. Enter  importEvals  or  importPayouts  (no parentheses).
 */

// ---------------------------------------------------------------------------
// importEvals
// ---------------------------------------------------------------------------
/**
 * Reads all rows from _Staging columns A–N, deduplicates against existing
 * Eval Tracker rows on (Account ID [col B] + Date Purchased [col E]), then
 * appends new rows to Eval Tracker.  Clears the staging range when done.
 */
function importEvals() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var stagingSheet = ss.getSheetByName("_Staging");
  var evalSheet    = ss.getSheetByName("Eval Tracker");

  if (!stagingSheet || !evalSheet) {
    SpreadsheetApp.getUi().alert("ERROR: Could not find '_Staging' or 'Eval Tracker' sheet.");
    return;
  }

  // ---- Read staging data (row 3 onward, cols A-N = cols 1-14) ----
  // Row 1 = section banner, Row 2 = header labels → data starts row 3
  var stagingLastRow = stagingSheet.getLastRow();
  if (stagingLastRow < 3) {
    SpreadsheetApp.getUi().alert("No data found in _Staging (Eval columns A–N).");
    return;
  }
  var stagingRange = stagingSheet.getRange(3, 1, stagingLastRow - 2, 14);
  var stagingData  = stagingRange.getValues();

  // ---- Load existing Eval Tracker rows into memory ----
  var evalLastRow = evalSheet.getLastRow();
  var existingData = evalLastRow > 1
    ? evalSheet.getRange(2, 1, evalLastRow - 1, 14).getValues()
    : [];

  // ---- Build dedup set: "AccountID|DatePurchased" ----
  // Account ID = col B (index 1), Date Purchased = col E (index 4)
  var existingKeys = new Set();
  existingData.forEach(function(row) {
    var key = String(row[1]).trim() + "|" + normDate_(row[4]);
    if (row[1] !== "") existingKeys.add(key);
  });

  // ---- Determine next empty row in Eval Tracker ----
  var appendRow = evalLastRow < 2 ? 2 : evalLastRow + 1;

  // ---- Append new rows ----
  var added = 0;
  var skipped = 0;
  var rowsToAppend = [];

  stagingData.forEach(function(row) {
    // Skip completely empty rows
    if (row.every(function(cell) { return cell === "" || cell === null; })) return;

    var key = String(row[1]).trim() + "|" + normDate_(row[4]);
    if (existingKeys.has(key)) {
      skipped++;
    } else {
      rowsToAppend.push(row);
      existingKeys.add(key); // prevent duplicates within the staging batch itself
      added++;
    }
  });

  if (rowsToAppend.length > 0) {
    evalSheet
      .getRange(appendRow, 1, rowsToAppend.length, 14)
      .setValues(rowsToAppend);
  }

  // ---- Clear staging range ----
  stagingRange.clearContent();

  SpreadsheetApp.getUi().alert(
    added + " row(s) added to Eval Tracker.\n" + skipped + " duplicate(s) skipped."
  );
}

// ---------------------------------------------------------------------------
// importPayouts
// ---------------------------------------------------------------------------
/**
 * Reads all rows from _Staging columns P–W (mapped to Payout Ledger cols A–H),
 * deduplicates against existing Payout Ledger rows on
 * (Account ID [col C] + Date Requested [col A]), then appends new rows.
 * Clears the staging range when done.
 */
function importPayouts() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var stagingSheet  = ss.getSheetByName("_Staging");
  var payoutSheet   = ss.getSheetByName("Payout Ledger");

  if (!stagingSheet || !payoutSheet) {
    SpreadsheetApp.getUi().alert("ERROR: Could not find '_Staging' or 'Payout Ledger' sheet.");
    return;
  }

  // Payout staging occupies _Staging cols P–W (indices 16–23, 1-based cols 16–23)
  // Row 1 = section banner, Row 2 = header labels → data starts row 3
  var stagingLastRow = stagingSheet.getLastRow();
  if (stagingLastRow < 3) {
    SpreadsheetApp.getUi().alert("No data found in _Staging (Payout columns P–W).");
    return;
  }
  var stagingRange = stagingSheet.getRange(3, 16, stagingLastRow - 2, 8);
  var stagingData  = stagingRange.getValues();

  // ---- Load existing Payout Ledger rows ----
  var payoutLastRow = payoutSheet.getLastRow();
  var existingData = payoutLastRow > 1
    ? payoutSheet.getRange(2, 1, payoutLastRow - 1, 8).getValues()
    : [];

  // ---- Dedup set: "AccountID|DateRequested" ----
  // Account ID = col C (index 2), Date Requested = col A (index 0)
  var existingKeys = new Set();
  existingData.forEach(function(row) {
    var key = String(row[2]).trim() + "|" + normDate_(row[0]);
    if (row[2] !== "") existingKeys.add(key);
  });

  var appendRow = payoutLastRow < 2 ? 2 : payoutLastRow + 1;

  var added = 0;
  var skipped = 0;
  var rowsToAppend = [];

  stagingData.forEach(function(row) {
    if (row.every(function(cell) { return cell === "" || cell === null; })) return;

    var key = String(row[2]).trim() + "|" + normDate_(row[0]);
    if (existingKeys.has(key)) {
      skipped++;
    } else {
      rowsToAppend.push(row);
      existingKeys.add(key);
      added++;
    }
  });

  if (rowsToAppend.length > 0) {
    payoutSheet
      .getRange(appendRow, 1, rowsToAppend.length, 8)
      .setValues(rowsToAppend);
  }

  stagingRange.clearContent();

  SpreadsheetApp.getUi().alert(
    added + " row(s) added to Payout Ledger.\n" + skipped + " duplicate(s) skipped."
  );
}

// ---------------------------------------------------------------------------
// Helper: normalise a date value to a stable string for dedup comparison
// ---------------------------------------------------------------------------
function normDate_(value) {
  if (!value || value === "") return "";
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return String(value).trim();
}

// ---------------------------------------------------------------------------
// Optional: onOpen menu for manual triggering without buttons
// ---------------------------------------------------------------------------
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Account Tracker")
    .addItem("Import Evals from Staging",   "importEvals")
    .addItem("Import Payouts from Staging", "importPayouts")
    .addToUi();
}
