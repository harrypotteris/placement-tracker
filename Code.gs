
const SHEET = 'Mails';
const SENDERS = ['placement@example.com']; // change to your placement cell's address

function fetchMails() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['id', 'date', 'from', 'subject', 'body', 'link']);
  }

  // IDs already saved, so nothing is added twice
  const seen = new Set(sheet.getDataRange().getValues().map(r => r[0]));

  const query = '(' + SENDERS.map(s => 'from:' + s).join(' OR ') + ') newer_than:30d';
  const rows = [];

  GmailApp.search(query, 0, 100).forEach(thread => {
    thread.getMessages().forEach(m => {
      const fromSPC = SENDERS.some(s => m.getFrom().includes(s));
      if (!fromSPC || seen.has(m.getId())) return;
      rows.push([
        m.getId(),
        m.getDate(),
        clean(m.getFrom()),
        clean(m.getSubject()),
        clean(m.getPlainBody().slice(0, 45000)), // cell size limit
        thread.getPermalink()
      ]);
    });
  });

  if (rows.length) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 6).setValues(rows);
  }
  console.log(rows.length + ' new mails added');
}

// stops mail text from being run as a spreadsheet formula
function clean(text) {
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}
