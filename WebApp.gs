
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Placement Jobs')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getJobs() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone();
  const sheet = ss.getSheetByName('Jobs');
  sheet.getRange('J1').setValue('status');
  const [head, ...rows] = sheet.getDataRange().getValues();
  const now = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');

  const jobs = rows.filter(r => r[0]).map(r => {
    const job = {};
    head.forEach((h, i) => job[h] = r[i] instanceof Date
      ? Utilities.formatDate(r[i], tz, 'yyyy-MM-dd HH:mm') : String(r[i]));
    job.closed = job.deadline !== '' && job.deadline < now;
    return job;
  });

  // open (soonest first), then no deadline, then closed (latest first)
  const rank = j => j.closed ? 2 : j.deadline ? 0 : 1;
  return jobs.sort((a, b) => rank(a) - rank(b) ||
    (a.closed ? b.deadline.localeCompare(a.deadline) : a.deadline.localeCompare(b.deadline)));
}

function setStatus(link, status) {
  if (!['', 'ongoing', 'done'].includes(status)) throw new Error('Bad status');
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Jobs');
  const i = sheet.getDataRange().getValues().findIndex((r, n) => n > 0 && r[8] === link);
  if (i === -1) throw new Error('Job not found');
  sheet.getRange(i + 1, 10).setValue(status);
}
