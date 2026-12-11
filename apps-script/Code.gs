/**
 * SolverSearch waitlist: Google Apps Script web app with referral links.
 *
 * The waitlist form on solversearch.com (waitlist.html) POSTs these fields:
 *   Name, Email, Phone, Occupation, Referred By
 *
 * For each new signup this script:
 *   1. Adds a row, filling every column whose header matches a field name.
 *   2. Makes a short unique "Referral Code" for the new person.
 *   3. Keeps "Referred By" only if it is a real code already on the sheet.
 *   4. Puts a COUNTIF formula in "Referral Count" (if that column exists).
 *   5. Returns {"result":"success","code":"ABC123","existing":false} so the site
 *      can show the person their link: https://solversearch.com/?ref=ABC123
 *
 * If the email is already on the list, no new row is added and the person's
 * existing code is returned with "existing": true.
 *
 * Setup steps are in apps-script/README.md.
 */

// Name of the tab that holds the waitlist. Leave '' to use the first tab.
var SHEET_NAME = '';

// Header names in row 1 of the sheet. They must match exactly.
var COL_EMAIL = 'Email';
var COL_CODE = 'Referral Code';
var COL_REFERRED_BY = 'Referred By';
var COL_COUNT = 'Referral Count';
// Any of these headers gets the signup time.
var TIME_HEADERS = ['Timestamp', 'timestamp', 'Date', 'date'];

// Letters and digits that are hard to mix up (no 0/O, 1/I/L).
var CODE_ALPHABET = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
var CODE_LENGTH = 6;

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (err) {
    return json_({ result: 'error', error: 'busy, please try again' });
  }

  try {
    var sheet = getSheet_();
    var params = (e && e.parameter) || {};
    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
      .map(function (h) { return String(h).trim(); });

    var emailCol = headers.indexOf(COL_EMAIL);
    var codeCol = headers.indexOf(COL_CODE);
    var refCol = headers.indexOf(COL_REFERRED_BY);
    var countCol = headers.indexOf(COL_COUNT);
    if (codeCol === -1 || refCol === -1) {
      return json_({ result: 'error', error: 'Add "' + COL_CODE + '" and "' + COL_REFERRED_BY + '" columns to row 1 of the sheet.' });
    }

    var email = String(params[COL_EMAIL] || '').trim();
    if (!email) return json_({ result: 'error', error: 'email is required' });

    // Read the existing emails and codes once.
    var lastRow = sheet.getLastRow();
    var rows = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, headers.length).getValues() : [];
    var codes = {};
    var emailLower = email.toLowerCase();
    var existingRowIndex = -1;
    for (var i = 0; i < rows.length; i++) {
      var c = String(rows[i][codeCol] || '').trim().toUpperCase();
      if (c) codes[c] = true;
      if (emailCol !== -1 && existingRowIndex === -1 &&
          String(rows[i][emailCol] || '').trim().toLowerCase() === emailLower) {
        existingRowIndex = i;
      }
    }

    // Already on the list: hand back their code (making one if their row predates referrals).
    if (existingRowIndex !== -1) {
      var existingCode = String(rows[existingRowIndex][codeCol] || '').trim().toUpperCase();
      var sheetRow = existingRowIndex + 2;
      if (!existingCode) {
        existingCode = newCode_(codes);
        sheet.getRange(sheetRow, codeCol + 1).setValue(existingCode);
        if (countCol !== -1) setCountFormula_(sheet, sheetRow, codeCol, refCol, countCol);
      }
      return json_({ result: 'success', code: existingCode, existing: true });
    }

    // Only keep "Referred By" if it is a code that already exists.
    var referredBy = String(params[COL_REFERRED_BY] || '').trim().toUpperCase();
    if (!codes[referredBy]) referredBy = '';

    var code = newCode_(codes);
    var now = new Date();
    var newRow = headers.map(function (header) {
      if (header === COL_CODE) return code;
      if (header === COL_REFERRED_BY) return referredBy;
      if (header === COL_COUNT) return '';
      if (TIME_HEADERS.indexOf(header) !== -1) return now;
      return params[header] !== undefined ? params[header] : '';
    });

    var rowNumber = sheet.getLastRow() + 1;
    sheet.getRange(rowNumber, 1, 1, newRow.length).setValues([newRow]);
    if (countCol !== -1) setCountFormula_(sheet, rowNumber, codeCol, refCol, countCol);

    return json_({ result: 'success', code: code, existing: false, row: rowNumber });
  } catch (err) {
    return json_({ result: 'error', error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Lets you open the web app URL in a browser to check it is deployed.
function doGet() {
  return json_({ result: 'ok', message: 'SolverSearch waitlist is running.' });
}

/**
 * Run once by hand (Run > backfillReferralCodes) to give a code and a
 * Referral Count formula to everyone who joined before referrals existed.
 */
function backfillReferralCodes() {
  var sheet = getSheet_();
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(function (h) { return String(h).trim(); });
  var codeCol = headers.indexOf(COL_CODE);
  var refCol = headers.indexOf(COL_REFERRED_BY);
  var countCol = headers.indexOf(COL_COUNT);
  if (codeCol === -1 || refCol === -1) {
    throw new Error('Add "' + COL_CODE + '" and "' + COL_REFERRED_BY + '" columns to row 1 first.');
  }
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  var values = sheet.getRange(2, codeCol + 1, lastRow - 1, 1).getValues();
  var codes = {};
  values.forEach(function (r) { var c = String(r[0] || '').trim().toUpperCase(); if (c) codes[c] = true; });
  for (var i = 0; i < values.length; i++) {
    if (!String(values[i][0] || '').trim()) values[i][0] = newCode_(codes);
  }
  sheet.getRange(2, codeCol + 1, values.length, 1).setValues(values);
  if (countCol !== -1) {
    for (var row = 2; row <= lastRow; row++) setCountFormula_(sheet, row, codeCol, refCol, countCol);
  }
}

function getSheet_() {
  var key = PropertiesService.getScriptProperties().getProperty('key');
  var ss = key ? SpreadsheetApp.openById(key) : SpreadsheetApp.getActiveSpreadsheet();
  var sheet = SHEET_NAME ? ss.getSheetByName(SHEET_NAME) : ss.getSheets()[0];
  if (!sheet) throw new Error('Sheet "' + SHEET_NAME + '" not found');
  return sheet;
}

function newCode_(taken) {
  for (var attempt = 0; attempt < 50; attempt++) {
    var code = '';
    for (var i = 0; i < CODE_LENGTH; i++) {
      code += CODE_ALPHABET.charAt(Math.floor(Math.random() * CODE_ALPHABET.length));
    }
    if (!taken[code]) {
      taken[code] = true;
      return code;
    }
  }
  throw new Error('Could not make a unique referral code');
}

// =IF(F2="","",COUNTIF(G:G,F2)) where F is Referral Code and G is Referred By.
function setCountFormula_(sheet, row, codeCol, refCol, countCol) {
  var codeA1 = columnLetter_(codeCol + 1) + row;
  var refLetter = columnLetter_(refCol + 1);
  sheet.getRange(row, countCol + 1)
    .setFormula('=IF(' + codeA1 + '="","",COUNTIF(' + refLetter + ':' + refLetter + ',' + codeA1 + '))');
}

function columnLetter_(n) {
  var s = '';
  while (n > 0) {
    var m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
