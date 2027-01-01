
const FIELDS = ['company', 'role', 'ctc', 'location', 'eligibility', 'deadline', 'how_to_apply'];

function buildJobs() {
  const start = Date.now();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mails = ss.getSheetByName('Mails');
  const jobs = ss.getSheetByName('Jobs') || ss.insertSheet('Jobs');
  if (jobs.getLastRow() === 0) jobs.appendRow([...FIELDS, 'last_mail', 'link']);

  // oldest first, so later updates overwrite earlier values
  const rows = mails.getDataRange().getValues().slice(1)
    .map((r, i) => ({ r, row: i + 2 }))
    .filter(x => !x.r[6]) // column G marks processed mails
    .sort((a, b) => new Date(a.r[1]) - new Date(b.r[1]));

  let done = 0;
  for (const { r, row } of rows) {
    if (Date.now() - start > 4.5 * 60 * 1000) break; // Apps Script time limit
    const [id, date, from, subject, body, link] = r;

    // don't send name lists to the model
    if (/(find|below)[\s\S]{0,80}(shortlist|list of)|shortlisted (for|candidates)/i.test(trimMail(body))) {
      mails.getRange(row, 7).setValue('skipped');
      done++;
      continue;
    }

    try {
      saveJob(jobs, extract(subject, date, body), date, link);
      mails.getRange(row, 7).setValue('done');
      done++;
    } catch (e) {
      console.log('Row ' + row + ' failed: ' + e.message); // retried next run
    }
    Utilities.sleep(1500);
  }
  console.log(done + ' processed, ' + (rows.length - done) + ' left');
}

function saveJob(sheet, job, date, link) {
  const data = sheet.getDataRange().getValues();
  const i = data.findIndex((r, n) => n > 0 && r[8] === link);
  if (i === -1 && job.type !== 'new_job' && job.type !== 'update') return;

  const old = i === -1 ? [] : data[i];
  const values = FIELDS.map((f, n) => {
    const keep = old[n] && (f === 'company' || !job[f]);
    return keep ? old[n] : clean(String(job[f] || ''));
  });
  values.push(date, link);

  const target = i === -1 ? sheet.getLastRow() + 1 : i + 1;
  sheet.getRange(target, 1, 1, values.length).setValues([values]);
}

function autoUpdate() {
  fetchMails();
  buildJobs();
}

// run once by hand to start the hourly update
function setupAuto() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'autoUpdate')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('autoUpdate').timeBased().everyHours(1).create();
}
