/**
 * Prinesther Happy Home Preparatory School — Report Card Cloud Sync Backend
 * Paste into Google Sheets -> Extensions -> Apps Script -> Deploy as Web App
 * Execute as: Me | Who has access: Anyone
 */
function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('REPORT_CARDS_DB');
    if (!sheet) {
      sheet = ss.insertSheet('REPORT_CARDS_DB');
    }
    if (payload.action === 'SYNC_DB' && payload.db) {
      var jsonStr = JSON.stringify(payload.db);
      // Split across cells if > 45,000 chars (Google Sheets cell limit is 50,000 chars)
      var chunkSize = 45000;
      var chunks = [];
      for (var i = 0; i < jsonStr.length; i += chunkSize) {
        chunks.push([jsonStr.substring(i, i + chunkSize)]);
      }
      sheet.clear();
      sheet.getRange(1, 1).setValue(new Date().toISOString());
      sheet.getRange(1, 2).setValue(chunks.length);
      if (chunks.length > 0) {
        sheet.getRange(2, 1, chunks.length, 1).setValues(chunks);
      }
      return ContentService.createTextOutput(JSON.stringify({ status: 'success', updatedAt: new Date().toISOString() }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: 'Unknown action' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('REPORT_CARDS_DB');
    if (!sheet || sheet.getLastRow() < 2) {
      return ContentService.createTextOutput(JSON.stringify({ status: 'empty', db: null }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    var updatedAt = sheet.getRange(1, 1).getValue();
    var chunkCount = Number(sheet.getRange(1, 2).getValue() || 1);
    var values = sheet.getRange(2, 1, chunkCount, 1).getValues();
    var jsonStr = values.map(function(r) { return r[0]; }).join('');
    var parsed = JSON.parse(jsonStr);
    return ContentService.createTextOutput(JSON.stringify({ status: 'success', updatedAt: updatedAt, db: parsed }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
