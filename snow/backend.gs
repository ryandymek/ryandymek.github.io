/**
 * C&J's Snow Shoveling: receives the website form, filters spam,
 * logs each request to this spreadsheet and emails both boys.
 *
 * Setup: create a Google Sheet > Extensions > Apps Script > paste this file.
 * Edit ALERT_EMAILS, then Deploy > New deployment > Web app
 *   Execute as: Me.   Who has access: Anyone.
 * Optional captcha: Project Settings > Script Properties >
 *   add TURNSTILE_SECRET (from Cloudflare Turnstile).
 */
const ALERT_EMAILS = ['first@example.com', 'second@example.com'];
const MAX_PER_HOUR = 15;

function doPost(e) {
  const p = (e && e.parameter) || {};
  const get = (k, max) => String(p[k] || '').trim().slice(0, max || 100);

  // Spam checks. "website" is a hidden field that people never fill in.
  if (get('website')) return reply(true);              // let the bot think it worked
  if (Number(p.elapsed) < 3000) return reply(false, 'Please wait a moment and try again.');

  const d = {
    type: get('type') === 'service' ? 'service' : 'comment',
    name: get('name'), phone: get('phone', 30), email: get('email'),
    address: get('address', 150), size: get('size', 30), deicer: get('deicer', 3), when: get('when'),
    rating: get('rating', 1), message: get('message', 1000)
  };

  if (!d.name) return reply(false, 'Please add your name.');
  if (d.type === 'service' && (d.phone.replace(/\D/g, '').length < 10 || !d.address)) {
    return reply(false, 'Please add a 10-digit phone number and your address.');
  }
  if (d.type === 'comment' && !d.message && !d.rating) {
    return reply(false, 'Please add a rating or a message.');
  }
  if (/https?:\/\/|www\./i.test(d.name + ' ' + d.address + ' ' + d.when + ' ' + d.message)) {
    return reply(false, 'Please remove web links and try again.');
  }
  if (!passesCaptcha(get('cf-turnstile-response', 3000))) {
    return reply(false, 'Please complete the "I am human" check.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache();
    const key = 'count-' + new Date().toISOString().slice(0, 13);
    const count = Number(cache.get(key) || 0);
    if (count >= MAX_PER_HOUR) return reply(false, 'We are swamped. Please text or call us.');
    cache.put(key, String(count + 1), 3600);
    log(d);
  } finally {
    lock.releaseLock();
  }

  const subject = d.type === 'service'
    ? 'SNOW JOB: ' + d.name + ' (' + d.size + ')'
    : 'Website comment from ' + d.name;
  const body = Object.keys(d).filter(k => d[k]).map(k => k + ': ' + d[k]).join('\n');
  MailApp.sendEmail(ALERT_EMAILS.join(','), subject.replace(/[\r\n]+/g, ' '), body);
  return reply(true);
}

function passesCaptcha(token) {
  const secret = PropertiesService.getScriptProperties().getProperty('TURNSTILE_SECRET');
  if (!secret) return true;                            // captcha not switched on
  if (!token) return false;
  const res = UrlFetchApp.fetch('https://challenges.cloudflare.com/turnstile/v0/siteverify', {
    method: 'post', payload: { secret: secret, response: token }
  });
  return JSON.parse(res.getContentText()).success === true;
}

function log(d) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sheet.getLastRow() === 0) sheet.appendRow(['received'].concat(Object.keys(d)));
  // A leading apostrophe stops typed text from running as a spreadsheet formula.
  const safe = Object.values(d).map(v => /^[=+\-@]/.test(v) ? "'" + v : v);
  sheet.appendRow([new Date()].concat(safe));
}

function reply(ok, error) {
  return ContentService.createTextOutput(JSON.stringify({ ok: ok, error: error || '' }))
    .setMimeType(ContentService.MimeType.JSON);
}
