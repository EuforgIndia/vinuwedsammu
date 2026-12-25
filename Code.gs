function doPost(e) {
  const p = e.parameter;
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
