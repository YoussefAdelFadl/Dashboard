// Paste into your Google Sheet: Extensions > Apps Script. Do NOT upload to GitHub.
const CAL_SECRET = 'CHANGE-ME-to-a-long-random-phrase';
// the only tab this script reads or writes; type its name exactly
const CAL_SHEET_NAME = 'Calendar';
// new columns go at the end, so existing rows stay in place
const CAL_COLS = ['id','title','type','date','start','end','repeat','notes','stop','skip','done','remind'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.key !== CAL_SECRET) return calReply({ok: false, error: 'wrong secret key'});
    lock.waitLock(20000);
    const sheet = calGetSheet();
    if (body.action === 'list') return calReply({ok: true, events: calReadEvents(sheet)});

    const ids = sheet.getDataRange().getDisplayValues().slice(1).map(r => r[0]);
    const at = ids.indexOf(body.event.id);
    if (body.action === 'delete') {
      if (at >= 0) sheet.deleteRow(at + 2);
    } else if (body.action === 'save') {
      const row = at >= 0 ? at + 2 : sheet.getLastRow() + 1;
      sheet.getRange(row, 1, 1, CAL_COLS.length)
        .setNumberFormat('@') // keep dates and times as plain text
        .setValues([CAL_COLS.map(c => body.event[c] || '')]);
    }
    return calReply({ok: true});
  } catch (err) {
    return calReply({ok: false, error: String(err)});
  } finally {
    lock.releaseLock();
  }
}

function calGetSheet() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = book.getSheetByName(CAL_SHEET_NAME) || book.insertSheet(CAL_SHEET_NAME);
  // stop if the tab already holds something other than calendar events
  const first = sheet.getRange(1, 1).getDisplayValue();
  if (sheet.getLastRow() > 0 && first !== 'id') {
    throw new Error('Tab "' + CAL_SHEET_NAME + '" holds other data. Use an empty tab.');
  }
  if (sheet.getMaxColumns() < CAL_COLS.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), CAL_COLS.length - sheet.getMaxColumns());
  }
  sheet.getRange(1, 1, 1, CAL_COLS.length).setValues([CAL_COLS]);
  return sheet;
}

function calReadEvents(sheet) {
  return sheet.getDataRange().getDisplayValues().slice(1).filter(r => r[0])
    .map(r => Object.fromEntries(CAL_COLS.map((c, i) => [c, r[i] || ''])));
}

function calReply(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---------- Email reminders ----------

// Run this once by hand to switch reminders on.
function setupReminders() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sendReminders')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendReminders').timeBased().everyMinutes(5).create();
}

function sendReminders() {
  const tz = Session.getScriptTimeZone();
  const now = Date.now();
  const store = PropertiesService.getScriptProperties();
  const sent = JSON.parse(store.getProperty('sent') || '{}');
  const events = calReadEvents(calGetSheet());

  // today and tomorrow, so reminders just after midnight aren't missed
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const next = new Date(today + 'T12:00:00Z');
  next.setUTCDate(next.getUTCDate() + 1);

  [today, next.toISOString().slice(0, 10)].forEach(day => {
    events.forEach(ev => {
      if (ev.type.charAt(0) === '_' || ev.remind === '' || !calOccurs(ev, day) || ev.done.split(',').includes(day)) return;
      const time = !ev.start || ev.start === 'allday' ? '08:00' : ev.start;
      const at = Utilities.parseDate(day + ' ' + time, tz, 'yyyy-MM-dd HH:mm').getTime();
      const key = ev.id + '|' + day + '|' + time;
      if (sent[key] || now < at - Number(ev.remind) * 60000 || now > at + 15 * 60000) return;
      MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
        'Reminder: ' + ev.title + ' on ' + day + ' ' + time,
        ev.title + '\n' + day + ' ' + time + (ev.notes ? '\n\n' + ev.notes : ''));
      sent[key] = at;
      store.setProperty('sent', JSON.stringify(sent));
    });
  });

  Object.keys(sent).forEach(k => { if (sent[k] < now - 3 * 86400000) delete sent[k]; });
  store.setProperty('sent', JSON.stringify(sent));
}

function calOccurs(e, day) {
  if (day < e.date || e.skip.split(',').includes(day) || (e.stop && day > e.stop)) return false;
  const rule = e.repeat.split('+')[0];
  const d = new Date(day + 'T12:00:00Z');
  if (rule.indexOf('days:') === 0) return rule.slice(5).split(',').includes(String(d.getUTCDay()));
  if (rule === 'daily') return true;
  if (rule === 'weekly') return d.getUTCDay() === new Date(e.date + 'T12:00:00Z').getUTCDay();
  const last = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 1, 0)).getUTCDate();
  if (rule === 'monthly') return d.getUTCDate() === Math.min(Number(e.date.slice(8)), last);
  if (rule === 'yearly') {
    const md = e.date.slice(5);
    const leap = new Date(Date.UTC(d.getUTCFullYear(), 1, 29)).getUTCDate() === 29;
    return day.slice(5) === (md === '02-29' && !leap ? '02-28' : md);
  }
  return day === e.date;
}
