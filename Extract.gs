
const MODEL = 'nvidia/nemotron-3.5-lightning-30b-a3b';
const TEST_ROW = 2; // sheet row to test

function testExtract() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Mails');
  const [id, date, from, subject, body] = sheet.getRange(TEST_ROW, 1, 1, 5).getValues()[0];
  console.log(JSON.stringify(extract(subject, date, body), null, 2));
}

function trimMail(body) {
  return String(body)
    .split(/\n\s*On [\s\S]{0,200}?wrote:/)[0]                                  // drop quoted replies
    .split(/\n\s*\*?(Warm Regards|Best regards|Thanks & Regards|Regards)/i)[0] // drop signature
    .replace(/\S+@\S+\.\w+/g, '[email]')
    .replace(/\bB\d{2}[A-Z]{2}\d{4}\b/gi, '[roll]');
}

function extract(subject, date, body) {
  const key = PropertiesService.getScriptProperties().getProperty('NVIDIA_KEY');
  if (!key) throw new Error('NVIDIA_KEY is missing in Script properties');

  const sent = Utilities.formatDate(new Date(date),
    SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(),
    'EEEE, yyyy-MM-dd HH:mm');

  const prompt = `Extract details from this college placement mail.
Reply with only JSON with these keys:
company, type ("new_job", "update", "shortlist" or "other"), role, ctc,
location, eligibility, deadline (YYYY-MM-DD HH:mm), how_to_apply.
Use null if the mail does not say. Never guess.
If there are several roles, list them in role as one comma-separated string.
For ctc, list EVERY salary figure for all degrees and stages, as one string.
Resolve "today" and "tomorrow" from the date the mail was sent.
If the deadline has a time but no date, use the date the mail was sent.
If the deadline has a date but no time, or says EOD, use 23:59.
Mail sent: ${sent}
Subject: ${subject}
Body:
${trimMail(body)}`;

  const res = UrlFetchApp.fetch('https://integrate.api.nvidia.com/v1/chat/completions', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + key },
    payload: JSON.stringify({
      model: MODEL,
      temperature: 0,
      max_tokens: 4000,
      chat_template_kwargs: { enable_thinking: false },
      messages: [{ role: 'user', content: prompt }]
    }),
    muteHttpExceptions: true
  });

  if (res.getResponseCode() !== 200) {
    throw new Error(res.getResponseCode() + ': ' + res.getContentText());
  }

  const choice = JSON.parse(res.getContentText()).choices[0];
  const text = choice.message.content || '';
  const match = text.replace(/<think>[\s\S]*?<\/think>/g, '').match(/\{[\s\S]*\}/);
  if (!match) {
    throw new Error('No JSON. finish_reason=' + choice.finish_reason);
  }
  return JSON.parse(match[0]);
}
