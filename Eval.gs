const EVAL_TAB = 'Eval';
const SAMPLE_SIZE = 15;

function setupEval() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(EVAL_TAB) || ss.insertSheet(EVAL_TAB);
  sheet.getRange('A:J').setNumberFormat('@'); // stop Sheets changing dates
  sheet.getRange(1, 1, 1, 11).setValues([[
    'mail_row', 'company', 'ctc', 'deadline',
    'got_company', 'got_ctc', 'got_deadline',
    'company_ok', 'ctc_ok', 'deadline_ok', 'mail_text']]);
}

// adds random processed mails that are not in the Eval tab yet
function pickRows() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(EVAL_TAB);
  const used = new Set(sheet.getDataRange().getDisplayValues().map(r => r[0]));

  const rows = ss.getSheetByName('Mails').getDataRange().getValues()
    .map((r, i) => ({ status: r[6], row: String(i + 1) }))
    .filter(x => x.status === 'done' && !used.has(x.row))
    .map(x => ({ row: x.row, key: Math.random() }))
    .sort((a, b) => a.key - b.key)
    .slice(0, SAMPLE_SIZE)
    .map(x => [x.row]);

  if (rows.length) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 1).setValues(rows);
  }
  console.log(rows.length + ' rows added');
}

// puts each mail's new text next to its labels
function showMails() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(EVAL_TAB);
  const mails = ss.getSheetByName('Mails');

  sheet.getDataRange().getValues().slice(1).forEach((r, i) => {
    if (!r[0]) return;
    const [subject, body] = mails.getRange(Number(r[0]), 4, 1, 2).getValues()[0];
    sheet.getRange(i + 2, 11).setValue(clean(subject + '\n\n' + trimMail(body)));
  });
  sheet.setColumnWidth(11, 500);
}

// label columns B to D before running this
function runEval() {
  const start = Date.now();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mails = ss.getSheetByName('Mails');
  const sheet = ss.getSheetByName(EVAL_TAB);
  const rows = sheet.getDataRange().getDisplayValues();

  for (let i = 1; i < rows.length; i++) {
    const [mailRow, company, ctc, deadline] = rows[i];
    if (!mailRow || !company || !ctc || !deadline) continue; // not labelled
    if (rows[i][7] !== '') continue; // already scored
    if (Date.now() - start > 4.5 * 60 * 1000) break;

    const [id, date, from, subject, body] =
      mails.getRange(Number(mailRow), 1, 1, 5).getValues()[0];
    try {
      const got = extract(subject, date, body);
      const g = [got.company, got.ctc, got.deadline].map(v => String(v || 'none'));
      const ok = [
        sameName(g[0], company),
        nums(g[1]) === nums(ctc),
        g[2].slice(0, 16) === deadline.trim().slice(0, 16) // date and time
      ].map(x => x ? '1' : '0');
      sheet.getRange(i + 1, 5, 1, 6).setValues([[...g, ...ok]]);
    } catch (e) {
      console.log('Mail row ' + mailRow + ' failed: ' + e.message);
    }
  }
  report();
}

// a shorter or longer form of the same name counts as a match
function sameName(a, b) {
  const x = String(a).toLowerCase().replace(/[^a-z0-9]/g, '');
  const y = String(b).toLowerCase().replace(/[^a-z0-9]/g, '');
  return x.includes(y) || y.includes(x);
}

function nums(s) {
  const found = String(s).replace(/,/g, '').match(/\d+(\.\d+)?/g);
  return found ? found.map(Number).join('|') : 'none';
}

function report() {
  const rows = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(EVAL_TAB)
    .getDataRange().getDisplayValues().slice(1).filter(r => r[7] !== '');
  ['company', 'ctc', 'deadline'].forEach((name, k) => {
    const right = rows.filter(r => r[7 + k] === '1').length;
    console.log(name + ': ' + right + '/' + rows.length);
  });
}
