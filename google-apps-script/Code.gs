// Deploy as a web app running as the sheet owner. Use a dedicated spreadsheet.
const SPREADSHEET_ID = '1HqjM64ZzZLYXOf22fJSnOA5JsRZL_wBtZWrscSZNlv8';
const TAB_NAME = 'Website enquiries';
function doPost(e) {
  try {
    const data = e.parameter || {};
    const name = String(data.name || '').trim().slice(0, 100);
    const phone = String(data.phone || '').trim().slice(0, 30);
    const message = String(data.message || '').trim().slice(0, 1000);
    if (!name || !phone) throw new Error('Name and phone are required');
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const book = SpreadsheetApp.openById(SPREADSHEET_ID);
      let sheet = book.getSheetByName(TAB_NAME);
      if (!sheet) {
        sheet = book.insertSheet(TAB_NAME);
        sheet.appendRow(['Received at', 'Name', 'Phone', 'Message']);
      }
      // Prevent visitor-provided text from becoming spreadsheet formulas.
      const safe = value => /^[=+\-@\t\r]/.test(value) ? "'" + value : value;
      sheet.appendRow([new Date(), safe(name), safe(phone), safe(message)]);
    } finally { lock.releaseLock(); }
    return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ok:false})).setMimeType(ContentService.MimeType.JSON);
  }
}
