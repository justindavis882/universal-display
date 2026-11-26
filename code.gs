const SHEET_NAME = 'Queue';

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['ID', 'Timestamp', 'Title', 'Body', 'Type', 'Duration', 'Sound']);
  }
}

// POST: Called by your external apps to push a notification
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);

    const id = Utilities.getUuid();
    const timestamp = new Date().toISOString();
    const title = data.title || 'NOTIFICATION';
    const body = data.body || '';
    const type = data.type || 'info';
    const duration = Number(data.duration) || 30;
    const sound = data.sound || 'none'; // e.g., 'alert_01' .. 'alert_06', or 'none'

    sheet.appendRow([id, timestamp, title, body, type, duration, sound]);

    // Keep sheet tidy: retain only the last 50 alerts
    if (sheet.getLastRow() > 51) {
      sheet.deleteRow(2);
    }

    return ContentService.createTextOutput(
      JSON.stringify({ status: 'ok', id: id })
    ).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ status: 'error', message: err.toString() })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

// GET: Polled by the signage display to fetch the latest message
function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  
  if (!sheet || sheet.getLastRow() < 2) {
    return ContentService.createTextOutput(
      JSON.stringify({ message: null })
    ).setMimeType(ContentService.MimeType.JSON);
  }

  const lastRow = sheet.getLastRow();
  const row = sheet.getRange(lastRow, 1, 1, 7).getValues()[0];

  const payload = {
    id: row[0],
    timestamp: row[1],
    title: row[2],
    body: row[3],
    type: row[4],
    duration: row[5],
    sound: row[6] || 'none'
  };

  return ContentService.createTextOutput(
    JSON.stringify({ message: payload })
  ).setMimeType(ContentService.MimeType.JSON);
}
