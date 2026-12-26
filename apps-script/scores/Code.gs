/**
 * Sunday Golf Hub - score backend (Google Apps Script, bound to the "Sunday Scores" Google Sheet)
 * Sheet "Scores" columns: A Timestamp | B Player | C Course | D Date | E Front | F Back | G Total
 * Sheet "Players" column A: player names (header in row 1)
 * Deploy: Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone
 * Optional: Project Settings > Script properties > ENTRY_CODE = a club passcode (stops random submissions)
 */
const COURSES = ['Highgate', 'Lodge'];

function dateCell_(iso) { return new Date(Date.UTC(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10), 12)); }
function fmtRow_(s, r) { s.getRange(r, 1).setNumberFormat('dd/mm/yyyy hh:mm'); s.getRange(r, 4).setNumberFormat('dd/mm/yyyy'); }
function sheet_(name) { return SpreadsheetApp.getActive().getSheetByName(name); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function iso_(v) { return v instanceof Date ? Utilities.formatDate(v, 'Europe/London', 'yyyy-MM-dd') : String(v).slice(0, 10); }

function doGet(e) {
  const a = (e && e.parameter && e.parameter.action) || 'scores';
  if (a === 'ping') return json_({ ok: true });
  const players = sheet_('Players').getRange(2, 1, Math.max(sheet_('Players').getLastRow() - 1, 1), 1).getValues().flat().filter(String);
  if (a === 'players') return json_({ ok: true, players: players, codeRequired: !!PropertiesService.getScriptProperties().getProperty('ENTRY_CODE') });
  const s = sheet_('Scores'), n = s.getLastRow() - 1;
  const rows = n < 1 ? [] : s.getRange(2, 2, n, 6).getValues()
    .filter(r => r[0] && r[2])
    .map(r => [r[0], r[1], iso_(r[2]), Number(r[3]), Number(r[4]), Number(r[5])]);
  return json_({ ok: true, rounds: rows, players: players, updated: new Date().toISOString() });
}

function validate_(d) {
  const player = String(d.player || '').trim(), course = String(d.course || '').trim();
  const date = String(d.date || '').slice(0, 10), f = Number(d.front), b = Number(d.back);
  const known = sheet_('Players').getRange(2, 1, Math.max(sheet_('Players').getLastRow() - 1, 1), 1).getValues().flat();
  if (known.indexOf(player) < 0) return { error: 'Unknown player.' };
  if (COURSES.indexOf(course) < 0) return { error: 'Pick Highgate or Lodge.' };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { error: 'Bad date.' };
  if (!(f >= 0 && f <= 30 && b >= 0 && b <= 30) || f % 1 || b % 1) return { error: 'Front and back 9 must be whole numbers from 0 to 30.' };
  return { player: player, course: course, date: date, f: f, b: b };
}
function saveScore_(v) {
  const s = sheet_('Scores'), n = s.getLastRow() - 1;
  const row = [new Date(), v.player, v.course, dateCell_(v.date), v.f, v.b, v.f + v.b];
  // same player + same date = a correction: replace the earlier entry
  if (n > 0) {
    const vals = s.getRange(2, 2, n, 3).getValues();
    for (let i = 0; i < vals.length; i++) {
      if (vals[i][0] === v.player && iso_(vals[i][2]) === v.date) {
        s.getRange(i + 2, 1, 1, 7).setValues([row]); fmtRow_(s, i + 2);
        return { ok: true, replaced: true, total: v.f + v.b };
      }
    }
  }
  s.appendRow(row); fmtRow_(s, s.getLastRow());
  return { ok: true, replaced: false, total: v.f + v.b };
}
function adminCheck_(code) {
  // wrong codes just get slower; nobody can be locked out
  const cache = CacheService.getScriptCache(), fails = Number(cache.get('fails')) || 0;
  const set = (PropertiesService.getScriptProperties().getProperty('ADMIN_CODE') || '').split(',').map(function (x) { return x.trim(); }).filter(String);
  if (!set.length) return 'The admin code has not been set yet. In this sheet use the Sunday Scores menu > Set admin code.';
  if (set.indexOf(String(code || '').trim()) < 0) { cache.put('fails', String(fails + 1), 600); Utilities.sleep(Math.min(1000 * (fails + 1), 6000)); return 'Wrong admin code.'; }
  cache.remove('fails'); return true;
}
function adminDelete_(d) {
  const player = String(d.player || '').trim(), date = String(d.date || '').slice(0, 10), s = sheet_('Scores'), n = s.getLastRow() - 1;
  if (n > 0) {
    const vals = s.getRange(2, 2, n, 3).getValues();
    for (let i = vals.length - 1; i >= 0; i--) { if (vals[i][0] === player && iso_(vals[i][2]) === date) { s.deleteRow(i + 2); return { ok: true }; } }
  }
  return { ok: false, error: 'That score was not found.' };
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'adminSave' || d.action === 'adminDelete' || d.action === 'adminPing') {
      const g = adminCheck_(d.code); if (g !== true) return json_({ ok: false, error: g });
      if (d.action === 'adminPing') return json_({ ok: true });
      if (d.action === 'adminDelete') return json_(adminDelete_(d));
      const v = validate_(d); if (v.error) return json_({ ok: false, error: v.error });
      return json_(saveScore_(v));
    }
    const need = PropertiesService.getScriptProperties().getProperty('ENTRY_CODE');
    if (need && String(d.code || '').trim() !== need) return json_({ ok: false, error: 'Wrong club code.' });
    const v = validate_(d); if (v.error) return json_({ ok: false, error: v.error });
    return json_(saveScore_(v));
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally { try { lock.releaseLock(); } catch (x) {} }
}

/* ---------- menu: one-off conversion of older rows to real UK-format dates ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Sunday Scores').addItem('Convert dates to UK format (run once)', 'convertDates').addItem('Set admin code(s)', 'setAdminCode').addItem('Turn on monthly backups', 'enableBackups').addItem('Back up now', 'backupMenu').addToUi();
}
function convertDates() {
  const ss = SpreadsheetApp.getActive(); ss.setSpreadsheetLocale('en_GB'); ss.setSpreadsheetTimeZone('Europe/London');
  const s = sheet_('Scores'), n = s.getLastRow() - 1;
  if (n > 0) {
    const r = s.getRange(2, 4, n, 1), v = r.getValues().map(function (x) { return [/^\d{4}-\d{2}-\d{2}/.test(String(x[0])) ? dateCell_(String(x[0]).slice(0, 10)) : x[0]]; });
    r.setValues(v); r.setNumberFormat('dd/mm/yyyy'); s.getRange(2, 1, n, 1).setNumberFormat('dd/mm/yyyy hh:mm');
  }
  SpreadsheetApp.getUi().alert('Done. Dates are now real dates shown as dd/mm/yyyy.');
}

/* ---------- backups: a copy of this sheet in Drive on the 1st of every month ---------- */
function backupNow() {
  const ss = SpreadsheetApp.getActive(), f = DriveApp.getFileById(ss.getId()), name = ss.getName(), it = DriveApp.getFoldersByName('Enville Golf Backups');
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder('Enville Golf Backups');
  f.makeCopy(name + ' backup ' + Utilities.formatDate(new Date(), 'Europe/London', 'yyyy-MM-dd'), folder);
  const files = [], fi = folder.getFiles();
  while (fi.hasNext()) { const x = fi.next(); if (x.getName().indexOf(name + ' backup ') === 0) files.push(x); }
  files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  files.slice(12).forEach(function (x) { x.setTrashed(true); });
}
function enableBackups() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'backupNow') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('backupNow').timeBased().onMonthDay(1).atHour(3).create();
  backupNow();
  SpreadsheetApp.getUi().alert('Done. A copy was saved now and another will be saved on the 1st of every month, in the Drive folder "Enville Golf Backups". The latest 12 copies are kept.');
}
function backupMenu() { backupNow(); SpreadsheetApp.getUi().alert('A backup copy was saved in the Drive folder "Enville Golf Backups".'); }

function setAdminCode() {
  const ui = SpreadsheetApp.getUi(), r = ui.prompt('Admin code(s)', 'Use the SAME code as in the Enville OOM sheet, so one sign-in works for both. Separate several codes with commas.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const v = r.getResponseText().trim();
  if (v.length < 8) { ui.alert('Please use at least 8 characters.'); return; }
  PropertiesService.getScriptProperties().setProperty('ADMIN_CODE', v); ui.alert('Saved.');
}
