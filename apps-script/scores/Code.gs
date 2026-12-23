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

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents);
    const need = PropertiesService.getScriptProperties().getProperty('ENTRY_CODE');
    if (need && String(d.code || '').trim() !== need) return json_({ ok: false, error: 'Wrong club code.' });
    const player = String(d.player || '').trim(), course = String(d.course || '').trim();
    const date = String(d.date || '').slice(0, 10), f = Number(d.front), b = Number(d.back);
    const known = sheet_('Players').getRange(2, 1, Math.max(sheet_('Players').getLastRow() - 1, 1), 1).getValues().flat();
    if (known.indexOf(player) < 0) return json_({ ok: false, error: 'Unknown player.' });
    if (COURSES.indexOf(course) < 0) return json_({ ok: false, error: 'Pick Highgate or Lodge.' });
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return json_({ ok: false, error: 'Bad date.' });
    if (!(f >= 0 && f <= 30 && b >= 0 && b <= 30) || f % 1 || b % 1) return json_({ ok: false, error: 'Front and back 9 must be whole numbers from 0 to 30.' });
    const s = sheet_('Scores'), n = s.getLastRow() - 1;
    const row = [new Date(), player, course, dateCell_(date), f, b, f + b];
    // same player + same date = a correction: replace the earlier entry
    if (n > 0) {
      const vals = s.getRange(2, 2, n, 3).getValues();
      for (let i = 0; i < vals.length; i++) {
        if (vals[i][0] === player && iso_(vals[i][2]) === date) {
          s.getRange(i + 2, 1, 1, 7).setValues([row]); fmtRow_(s, i + 2);
          return json_({ ok: true, replaced: true, total: f + b });
        }
      }
    }
    s.appendRow(row); fmtRow_(s, s.getLastRow());
    return json_({ ok: true, replaced: false, total: f + b });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally { try { lock.releaseLock(); } catch (x) {} }
}

/* ---------- menu: one-off conversion of older rows to real UK-format dates ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Sunday Scores').addItem('Convert dates to UK format (run once)', 'convertDates').addToUi();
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
