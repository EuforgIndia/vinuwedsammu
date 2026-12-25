function doGet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Wishes');
  const rows = sheet ? sheet.getDataRange().getValues().slice(1) : [];
  const wishes = rows
    .filter((row) => String(row[1] || '').trim() && String(row[2] || '').trim())
    .slice(-100)
    .reverse()
    .map((row) => ({ name: String(row[1]), message: String(row[2]) }));

  return ContentService
    .createTextOutput(JSON.stringify(wishes))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const p = e.parameter || {};
  if (p.action === 'wish') return saveWish(p);

  const phone = String(p.phone || '').replace(/\D/g, '');
  const yes = p.attending === 'Yes';
  const count = yes ? Number(p.count) : 0;
  if (!p.name || phone.length !== 10 ||
      (yes && !(Number.isInteger(count) && count >= 1 && count <= 20))) {
    return ContentService.createTextOutput('BAD');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    const rows = sheet.getDataRange().getValues();
    let row = rows.findIndex((r, i) => i > 0 && String(r[2]) === phone) + 1;
    if (!row) row = sheet.getLastRow() + 1;
    sheet.getRange(row, 1, 1, 5).setValues([[
      new Date(), "'" + p.name.slice(0, 80), "'" + phone,
      yes ? 'Yes' : 'No', count
    ]]);
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput('OK');
}

function saveWish(p) {
  const name = String(p.name || '').trim();
  const message = String(p.message || '').trim();
  if (!name || name.length > 80 || !message || message.length > 500) {
    return ContentService.createTextOutput('BAD');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = spreadsheet.getSheetByName('Wishes');
    if (!sheet) {
      sheet = spreadsheet.insertSheet('Wishes');
      sheet.appendRow(['Timestamp', 'Name', 'Wish', 'Status']);
    }

    const row = sheet.getLastRow() + 1;
    sheet.getRange(row, 2, 1, 2).setNumberFormat('@');
    sheet.getRange(row, 1, 1, 4).setValues([[
      new Date(), name, message, 'APPROVED'
    ]]);
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput('OK');
}
