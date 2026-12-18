/* Majlis & Makers request log.
   The website sends a copy of every booking, gift box quote, retreat enquiry, survey answer and
   piece of feedback here, and this script adds it as a new row in the spreadsheet: one tab per form,
   newest at the bottom. The Status column starts at "New" for the team to update.
   Setup: README.md, "Request log". */

const TABS = {
  booking: 'Bookings',
  quote: 'Gift box quotes',
  retreat: 'Retreat enquiries',
  survey: 'Survey',
  feedback: 'Feedback'
};
const STATUSES = ['New', 'Replied', 'Confirmed', 'Done', 'No reply'];

function doPost(e) {
  let data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    return reply('bad request');
  }
  const tab = data && TABS[data.type];
  if (!tab || !data.fields || typeof data.fields !== 'object') return reply('bad request');

  const row = Object.assign(
    {'Received': new Date(), 'Status': 'New'},
    data.fields,
    {'Sent to WhatsApp': data.to || '', 'Language': data.lang === 'ar' ? 'Arabic' : 'English'}
  );

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const book = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = book.getSheetByName(tab) || book.insertSheet(tab);
    let head = sheet.getLastColumn() ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0] : [];
    // a new tab, or a field the site didn't send before: add the missing column headings
    const missing = Object.keys(row).filter(k => head.indexOf(k) < 0);
    if (missing.length) {
      sheet.getRange(1, head.length + 1, 1, missing.length).setValues([missing]).setFontWeight('bold');
      sheet.setFrozenRows(1);
      head = head.concat(missing);
      if (missing.indexOf('Status') >= 0) {
        const col = head.indexOf('Status') + 1;
        sheet.getRange(2, col, sheet.getMaxRows() - 1).setDataValidation(
          SpreadsheetApp.newDataValidation().requireValueInList(STATUSES).setAllowInvalid(true).build());
      }
    }
    sheet.appendRow(head.map(k => (k in row ? clean(row[k]) : '')));
  } finally {
    lock.releaseLock();
  }
  return reply('ok');
}

/* Opening the web app link in a browser shows this, to check the deployment works. */
function doGet() {
  return reply('The Majlis & Makers request log is running.');
}

/* Run this once from the editor (select testLog, then Run) to give the script permission
   and see a test row appear in the Feedback tab. Delete the row afterwards. */
function testLog() {
  doPost({postData: {contents: JSON.stringify({
    type: 'feedback', to: 'test', lang: 'en',
    fields: {'Feedback': 'Test row from the script editor', 'Name': ''}
  })}});
}

/* Keep values as plain text: trim very long ones, and stop text that starts with = + - @
   (a phone number such as +971...) from being read as a formula. */
function clean(v) {
  if (v instanceof Date || typeof v === 'number') return v;
  const s = String(v == null ? '' : v).slice(0, 2000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function reply(text) {
  return ContentService.createTextOutput(text);
}
