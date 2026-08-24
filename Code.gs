/**
 * Client Timer — Google Apps Script backend.
 *
 * Setup:
 * 1. Create a Google Sheet with two tabs:
 *    - "Clients"  — column A, list of client names starting in A2 (A1 = header "Client")
 *    - "TimeLog"  — leave empty, headers get written automatically
 * 2. Extensions > Apps Script, paste this file in as Code.gs, save.
 * 3. Deploy > New deployment > Web app.
 *    - Execute as: Me
 *    - Who has access: Anyone (or "Anyone with Google account" if you want a login gate)
 * 4. Copy the deployment URL into index.html's SCRIPT_URL constant.
 */

const CLIENTS_SHEET = 'Clients';
const LOG_SHEET = 'TimeLog';
const HEADERS = ['Client', 'Start Time', 'End Time', 'Duration (hrs)', 'Date'];

function doGet(e) {
  const action = e.parameter.action;
  if (action === 'clients') {
    return jsonResponse({ clients: getClients() });
  }
  return jsonResponse({ error: 'Unknown action' });
}

function doPost(e) {
  const body = JSON.parse(e.postData.contents);
  const action = body.action;

  if (action === 'start') {
    startEntry(body.client, body.startTime);
    return jsonResponse({ ok: true });
  }

  if (action === 'stop') {
    stopEntry(body.client, body.startTime, body.endTime);
    return jsonResponse({ ok: true });
  }

  return jsonResponse({ error: 'Unknown action' });
}

function getClients() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CLIENTS_SHEET);
  if (!sheet) return [];
  const values = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 0), 1).getValues();
  return values.map(r => r[0]).filter(String);
}

function getLogSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(LOG_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(LOG_SHEET);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
  }
  return sheet;
}

function startEntry(client, startTimeIso) {
  const sheet = getLogSheet();
  const start = new Date(startTimeIso);
  sheet.appendRow([client, start, '', '', Utilities.formatDate(start, Session.getScriptTimeZone(), 'yyyy-MM-dd')]);
}

function stopEntry(client, startTimeIso, endTimeIso) {
  const sheet = getLogSheet();
  const start = new Date(startTimeIso);
  const end = new Date(endTimeIso);
  const data = sheet.getDataRange().getValues();

  // Find the matching open row (same client, same start time, empty end time), searching from the bottom.
  for (let i = data.length - 1; i >= 1; i--) {
    const row = data[i];
    const rowClient = row[0];
    const rowStart = row[1] instanceof Date ? row[1].getTime() : NaN;
    const rowEnd = row[2];
    if (rowClient === client && rowStart === start.getTime() && !rowEnd) {
      const hours = (end.getTime() - start.getTime()) / (1000 * 60 * 60);
      sheet.getRange(i + 1, 3).setValue(end);
      sheet.getRange(i + 1, 4).setValue(Math.round(hours * 100) / 100);
      return;
    }
  }
  // Fallback: no matching open row found, just log a completed entry.
  const hours = (end.getTime() - start.getTime()) / (1000 * 60 * 60);
  sheet.appendRow([client, start, end, Math.round(hours * 100) / 100, Utilities.formatDate(start, Session.getScriptTimeZone(), 'yyyy-MM-dd')]);
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
