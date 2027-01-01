// Paste into Extensions > Apps Script in your Google Sheet.
const MEDIA = ['type', 'name', 'status', 'progress', 'rating', 'note', 'deleted', 'kind', 'current', 'total'];
const HABIT = ['name', 'emoji', 'cat', 'target', 'weekly', 'order', 'deleted', 'desc', 'time'];
const REMINDER_HOUR = 20; // 24-hour clock, in the script's time zone
const WEEK_START = 0; // match app.js
const SECRET = 'CHANGE-ME-to-a-long-random-phrase';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const req = JSON.parse(e.postData.contents);
    if (SECRET.startsWith('CHANGE-ME')) return reply({ error: 'set SECRET in Code.gs' });
    if (req.key !== SECRET) return reply({ error: 'wrong secret key' });

    const { habits, checks, media } = load();
    merge(media, req.data.media || {});
    write('Media', ['id', ...MEDIA, 'updated'],
      Object.entries(media).map(([id, m]) => [id, ...MEDIA.map(k => m[k]), m.t]));
    merge(habits, req.data.habits);
    merge(checks, req.data.checks);
    write('Habits', ['id', ...HABIT, 'updated'],
      Object.entries(habits).map(([id, h]) => [id, ...HABIT.map(k => h[k] ?? ''), h.t]));
    write('Log', ['habit_id', 'date', 'n', 'note', 'miss', 'updated'],
      Object.entries(checks).map(([k, c]) => [...k.split('|'), c.n ?? (c.done ? 1 : 0), c.note || '', !!c.miss, c.t]));
    return reply({ data: { habits, checks, media } });
  } catch (err) {
    return reply({ error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function merge(target, incoming) {
  for (const k in incoming) if (!target[k] || incoming[k].t > target[k].t) target[k] = incoming[k];
}
function sheet(name) {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  return book.getSheetByName(name) || book.insertSheet(name);
}
// Reads rows by column name, so sheets from the first version still load
function read(name) {
  const [head, ...rows] = sheet(name).getDataRange().getDisplayValues();
  return rows.filter(r => r[0]).map(r => Object.fromEntries(head.map((k, i) => [k, r[i]])));
}
function load() {
  const habits = {}, checks = {};
  read('Habits').forEach(r => habits[r.id] = {
    name: r.name, desc: r.desc || '', time: r.time || '', emoji: r.emoji || '', cat: r.cat || '', target: Number(r.target) || 1,
    weekly: Number(r.weekly) || 7, order: Number(r.order) || 0,
    deleted: String(r.deleted).toLowerCase() === 'true', t: Number(r.updated) });
  read('Log').forEach(r => checks[r.habit_id + '|' + r.date] = {
    n: r.n !== undefined ? Number(r.n) : String(r.done).toLowerCase() === 'true' ? 1 : 0,
    note: r.note || '', miss: String(r.miss).toLowerCase() === 'true', t: Number(r.updated) });
  const media = {};
  read('Media').forEach(r => media[r.id] = {
    type: r.type, kind: r.kind || '', current: r.current || '', total: r.total || '', name: r.name, status: r.status, progress: r.progress, rating: Number(r.rating),
    note: r.note, deleted: String(r.deleted).toLowerCase() === 'true', t: Number(r.updated) });
  return { habits, checks, media };
}
function write(name, header, rows) {
  const s = sheet(name), all = [header, ...rows];
  s.clearContents();
  s.getRange(1, 1, all.length, header.length)
    .setNumberFormat('@')
    .setValues(all.map(r => r.map(String)));
}
function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Run this once from the editor to switch on the daily email
function setupReminder() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sendReminder')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendReminder').timeBased().everyDays(1).atHour(REMINDER_HOUR).create();
}

function sendReminder() {
  const { habits, checks } = load();
  const zone = Session.getScriptTimeZone(), now = new Date();
  const day = back => Utilities.formatDate(new Date(now.getTime() - back * 864e5), zone, 'yyyy-MM-dd');
  const since = (Number(Utilities.formatDate(now, zone, 'u')) % 7 - WEEK_START + 7) % 7;
  const full = (id, back) => (checks[id + '|' + day(back)]?.n || 0) >= habits[id].target;
  const due = Object.keys(habits).filter(id => {
    const h = habits[id];
    if (h.deleted || full(id, 0)) return false;
    let done = 0;
    for (let i = 0; i <= since; i++) if (full(id, i)) done++;
    return h.weekly >= 7 || done < h.weekly;
  });
  if (due.length) MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Habits left today',
    due.map(id => '- ' + habits[id].emoji + ' ' + habits[id].name).join('\n'));
}
