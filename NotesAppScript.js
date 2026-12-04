// Google Apps Script — deploy as web app from the spreadsheet's script editor
// 1. Open the spreadsheet → Extensions → Apps Script
// 2. Paste this code (replace any existing code)
// 3. Change SECRET below to your own passphrase
// 4. Click Deploy → Manage deployments → Edit → Update version → Deploy

const SHEET_NAME = 'Master Sheet';
const OPTY_COL = 1;    // Column A — OPTY_ID
const NOTES_COL = 21;  // Column U — Notes (default for plain ID keys)
const SECRET = 'pubsec2027';  // Change this to your own passphrase

// Map note-id prefixes to spreadsheet columns
var COL_MAP = {
  'acct': 8,   // Column H — ACCT_NM
  'amt': 2,    // Column B — TOTAL_OPENPIPE_ALLOC_AMT
  'fc': 5,     // Column E — MGR_FORCST_JUDG_TXT
  'stg': 6,    // Column F — OPTY_STG_NM
  'ctry': 13,  // Column M — DRVD_APM_CNTRY_NM
  'mgr': 15,   // Column O — OVA_LVL_10_USR_NM
  'uc': 17,    // Column Q — Use Case
  'dep': 19,   // Column S — Deployment Type
};

function doPost(e) {
  try {
    var token = e.parameter.token;
    if (token !== SECRET) {
      return HtmlService.createHtmlOutput('<h2 style="color:red">Unauthorized — wrong passphrase.</h2>');
    }
    var notesJson = e.parameter.notes;
    var allData = JSON.parse(notesJson);
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    var ids = sheet.getRange(2, OPTY_COL, sheet.getLastRow() - 1, 1).getValues();
    var updated = 0;
    for (var key in allData) {
      if (!allData[key]) continue;

      var colonIdx = key.indexOf(':');
      var prefix = colonIdx > -1 ? key.substring(0, colonIdx) : '';
      var optyId = colonIdx > -1 ? key.substring(colonIdx + 1) : key;

      // rank is display-only — no spreadsheet column
      if (prefix === 'rank') continue;

      var col = prefix && COL_MAP[prefix] ? COL_MAP[prefix] : NOTES_COL;

      for (var i = 0; i < ids.length; i++) {
        if (ids[i][0] === optyId) {
          sheet.getRange(i + 2, col).setValue(allData[key]);
          updated++;
          break;
        }
      }
    }
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;padding:40px;text-align:center">' +
      '<h2 style="color:#4ade80">Synced successfully</h2>' +
      '<p>' + updated + ' cell(s) updated.</p>' +
      '<p style="color:#888">You can close this tab.</p></div>'
    );
  } catch (err) {
    return HtmlService.createHtmlOutput('<h2 style="color:red">Error: ' + err.message + '</h2>');
  }
}
