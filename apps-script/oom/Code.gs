/**
 * Enville Golf Club - Sunday Order of Merit backend
 * Google Apps Script bound to the "Enville OOM" Google Sheet.
 *
 * Tabs it uses: Rounds, Results, Quarter Standings, Players, Settings, Audit, Photo-<Season>-<Year>
 * The public site reads tabs as CSV:   <web app url>?tab=Rounds   (same contract as before)
 * The admin page sends JSON (POST) with the admin code. Points are always worked out here:
 *   pot = players x 100, paid 45/25/15/10/5 % to places 1-5.
 *
 * Deploy: Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone
 */
const VERSION = '1.5';
const TZ = 'Europe/London';
const SEASONS = ['Winter', 'Spring', 'Summer', 'Autumn'];
const MONTH3 = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
const SPLIT = [45, 25, 15, 10, 5];     // % of the pot for places 1..5
const PER_PLAYER = 100;                // points in the pot per player who played
const COURSES = ['Highgate', 'Lodge'];
const HEAD = {
  'Rounds': ['Round ID','Quarter','Date','Course','Players','Pot','Points Paid','Round Label','Notes','Front 9 Winner','Back 9 Winner','Team Side Winners'],
  'Results': ['Round ID','Date','Place','Player','Merit Points','Stableford','Course'],
  'Quarter Standings': ['Quarter','Position','Player','Month 1','Month 2','Month 3','Total'],
  'Players': ['Player','Active'],
  'Settings': ['key','value'],
  'Announcements': ['ID','Date','Title','Message'],
  'Payouts': ['Round ID','Date','Prize','Player','Amount','Paid'],
  'Gallery': ['ID','Quarter','Date','Name','Caption','File ID','Status'],
  'Audit': ['When','Action','Detail']
};
const DATE_COLS = { 'Rounds': [3], 'Results': [2], 'Announcements': [2], 'Payouts': [2], 'Gallery': [3] };   // real dates, shown as dd/mm/yyyy
const PUBLIC_TABS = ['Rounds','Results','Quarter Standings','Players','Settings','Announcements'];

/* ---------- small helpers ---------- */
function ss_() { return SpreadsheetApp.getActive(); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function iso_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v == null ? '' : v).slice(0, 10); }
function num_(v) { const n = Number(v); return isNaN(n) ? 0 : n; }
function sum_(a) { return a.reduce(function (s, x) { return s + x; }, 0); }
function qOf_(iso) { return SEASONS[Math.floor((+iso.slice(5, 7) - 1) / 3)] + ' ' + iso.slice(0, 4); }
function mIdx_(iso) { return (+iso.slice(5, 7) - 1) % 3; }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function validDate_(s) { if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false; const d = new Date(s + 'T12:00:00Z'); return !isNaN(d) && d.toISOString().slice(0, 10) === s; }

function sheet_(name) {
  let sh = ss_().getSheetByName(name);
  if (!sh && HEAD[name]) { sh = ss_().insertSheet(name); sh.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]); }
  return sh;
}
function read_(name) {
  const sh = sheet_(name), n = sh.getLastRow() - 1, w = HEAD[name].length;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, w).getValues().filter(function (r) { return r.some(function (c) { return c !== '' && c !== null; }); });
}
function toDate_(v) {
  if (v instanceof Date) return v;
  const t = String(v == null ? '' : v);
  return /^\d{4}-\d{2}-\d{2}/.test(t) ? new Date(Date.UTC(+t.slice(0, 4), +t.slice(5, 7) - 1, +t.slice(8, 10), 12)) : v;
}
function put_(name, rows) {
  const sh = sheet_(name), w = HEAD[name].length, n = sh.getLastRow() - 1, dc = DATE_COLS[name] || [];
  sh.getRange(1, 1, 1, w).setValues([HEAD[name]]);
  if (n > 0) sh.getRange(2, 1, n, w).clearContent();
  if (rows.length) {
    const out = rows.map(function (r) { const c = r.slice(); dc.forEach(function (i) { c[i - 1] = toDate_(c[i - 1]); }); return c; });
    sh.getRange(2, 1, rows.length, w).setValues(out);
  }
  dc.forEach(function (c) { sh.getRange(2, c, Math.max(rows.length, n, 1), 1).setNumberFormat('dd/mm/yyyy'); });
}
function audit_(action, detail) { sheet_('Audit').appendRow([Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'), action, detail]); }

function rounds_() {
  return read_('Rounds').map(function (r) {
    return { id: num_(r[0]), quarter: String(r[1]), date: iso_(r[2]), course: String(r[3]), players: r[4] === '' ? null : num_(r[4]),
      pot: r[5] === '' ? null : num_(r[5]), paid: r[6] === '' ? null : num_(r[6]), label: String(r[7]), notes: String(r[8]), front: String(r[9]), back: String(r[10]), team: String(r[11] || '') };
  }).filter(function (r) { return r.id; });
}
function results_() {
  return read_('Results').map(function (r) {
    return { rid: num_(r[0]), date: iso_(r[1]), place: num_(r[2]), player: String(r[3]), points: num_(r[4]), stb: r[5] === '' ? null : num_(r[5]), course: String(r[6]) };
  });
}
function players_() { return read_('Players').map(function (r) { return { name: String(r[0]).trim(), active: String(r[1]).toUpperCase() !== 'N' }; }).filter(function (p) { return p.name; }); }
function announcements_() {
  return read_('Announcements').map(function (r) { return { id: num_(r[0]), date: iso_(r[1]), title: String(r[2]), message: String(r[3]) }; })
    .filter(function (a) { return a.id; }).sort(function (a, b) { return a.date < b.date ? 1 : a.date > b.date ? -1 : b.id - a.id; });
}
function prefixed_(p) { const o = {}; read_('Settings').forEach(function (r) { if (String(r[0]).indexOf(p) === 0) o[String(r[0]).slice(p.length)] = String(r[1]); }); return o; }
function champions_() {
  const o = {}, n = prefixed_('champnote_'), c = prefixed_('champion_');
  Object.keys(c).forEach(function (q) { o[q] = { player: c[q], note: n[q] || '' }; });
  return o;
}
function gallery_() {
  return read_('Gallery').map(function (r) { return { id: num_(r[0]), quarter: String(r[1]), date: iso_(r[2]), name: String(r[3]), caption: String(r[4]), file: String(r[5]), status: String(r[6]) }; })
    .filter(function (g) { return g.id; });
}
function heroModes_() {
  const o = {}; read_('Settings').forEach(function (r) { if (String(r[0]).indexOf('hero_') === 0) o[String(r[0]).slice(5)] = String(r[1]); });
  return o;
}
function setting_(k) { const r = read_('Settings').filter(function (x) { return x[0] === k; })[0]; return r ? String(r[1]) : ''; }
function setSetting_(k, v) {
  const rows = read_('Settings'); let hit = false;
  rows.forEach(function (r) { if (r[0] === k) { r[1] = v; hit = true; } });
  if (!hit) rows.push([k, v]);
  put_('Settings', rows);
}

/* ---------- standings ---------- */
function standingRows_(q, rounds, results, players, champ) {
  const inQ = {}; rounds.forEach(function (r) { if (r.quarter === q) inQ[r.id] = r; });
  const tot = {};
  results.forEach(function (x) { const r = inQ[x.rid]; if (!r) return; const t = tot[x.player] = tot[x.player] || [0, 0, 0]; t[mIdx_(r.date)] += x.points; });
  players.forEach(function (p) { if (p.active && !tot[p.name]) tot[p.name] = [0, 0, 0]; });
  const names = Object.keys(tot).sort(function (a, b) { return sum_(tot[b]) - sum_(tot[a]) || a.localeCompare(b); });
  const rows = names.map(function (n) {
    const s = sum_(tot[n]), pos = 1 + names.filter(function (x) { return sum_(tot[x]) > s; }).length;
    return [q, pos, n, tot[n][0], tot[n][1], tot[n][2], s];
  });
  // a tie for first: the admin names the winner, who goes first and takes position 1
  if (champ && rows.length > 1 && rows[0][6] > 0) {
    const top = rows[0][6], leaders = rows.filter(function (r) { return r[6] === top; });
    const ci = rows.findIndex(function (r) { return r[2] === champ && r[6] === top; });
    if (leaders.length > 1 && ci > 0) { const c = rows.splice(ci, 1)[0]; rows.unshift(c); leaders.forEach(function (r) { if (r !== c) r[1] = 2; }); }
  }
  return rows;
}
function champion_(q) { return setting_('champion_' + q); }
function delSetting_(k) { put_('Settings', read_('Settings').filter(function (r) { return r[0] !== k; })); }
function rebuildQuarter_(q) {
  const keep = read_('Quarter Standings').filter(function (r) { return r[0] !== q; });
  put_('Quarter Standings', keep.concat(standingRows_(q, rounds_(), results_(), players_(), champion_(q))));
}
function relabel_(q) {
  const rows = read_('Rounds'), mine = rows.filter(function (r) { return r[1] === q; }).sort(function (a, b) { return iso_(a[2]) < iso_(b[2]) ? -1 : 1; });
  mine.forEach(function (r, i) { r[7] = 'Round ' + (i + 1); });
  put_('Rounds', rows);
}
function ensureLive_() {
  const cache = CacheService.getScriptCache(), q = qOf_(today_());
  if (cache.get('live_ok') === q) return q;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return q;
  try {
    if (setting_('live_quarter') !== q) setSetting_('live_quarter', q);
    if (!read_('Quarter Standings').some(function (r) { return r[0] === q; })) rebuildQuarter_(q);
    cache.put('live_ok', q, 600);
  } finally { lock.releaseLock(); }
  return q;
}

/* ---------- reading (public) ---------- */
function state_() {
  const rounds = rounds_(), results = results_();
  const photos = ss_().getSheets().map(function (s) { return s.getSheetName(); }).filter(function (n) { return n.indexOf('Photo-') === 0; });
  return { ok: true, version: VERSION, live: setting_('live_quarter'), today: today_(), pot: PER_PLAYER, split: SPLIT, courses: COURSES,
    players: players_(), rounds: rounds, results: results,
    announcements: announcements_(),
    standings: read_('Quarter Standings').map(function (r) { return { quarter: r[0], pos: num_(r[1]), player: r[2], m: [num_(r[3]), num_(r[4]), num_(r[5])], total: num_(r[6]) }; }),
    photos: photos,
    heroes: ss_().getSheets().map(function (s) { return s.getSheetName(); }).filter(function (n) { return n.indexOf('Hero-') === 0; }),
    gallery: gallery_().filter(function (g) { return g.status === 'approved'; }),
    heroModes: heroModes_(), champions: champions_(), photoUrls: prefixed_('photourl_'), heroUrls: prefixed_('herourl_') };
}
function csv_(vals) {
  return vals.map(function (row) {
    return row.map(function (c) {
      const s = c instanceof Date ? iso_(c) : String(c == null ? '' : c);
      return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
    }).join(',');
  }).join('\n');
}
function csvTab_(name) {
  const ok = PUBLIC_TABS.indexOf(name) > -1 || name.indexOf('Photo-') === 0 || name.indexOf('Hero-') === 0;
  if (!ok) return ContentService.createTextOutput('').setMimeType(ContentService.MimeType.CSV);
  const sh = ss_().getSheetByName(name);
  if (!sh || sh.getLastRow() < 1) return ContentService.createTextOutput('').setMimeType(ContentService.MimeType.CSV);
  const vals = sh.getRange(1, 1, sh.getLastRow(), Math.max(sh.getLastColumn(), 1)).getValues();
  return ContentService.createTextOutput(csv_(vals)).setMimeType(ContentService.MimeType.CSV);
}
function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'ping') return json_({ ok: true, version: VERSION });
    ensureLive_();
    if (p.action === 'state') return json_(state_());
    if (p.tab) return csvTab_(String(p.tab));
    return json_({ ok: true, service: 'Enville Sunday Order of Merit', version: VERSION });
  } catch (err) { return json_({ ok: false, error: String(err) }); }
}

/* ---------- admin (POST) ---------- */
function checkCode_(code) {
  // No hard lock-out (so nobody can lock the real admin out). Wrong codes just get slower and slower.
  const cache = CacheService.getScriptCache(), fails = num_(cache.get('fails'));
  const set = (PropertiesService.getScriptProperties().getProperty('ADMIN_CODE') || '').split(',').map(function (x) { return x.trim(); }).filter(String);
  if (!set.length) return 'The admin code has not been set yet. In the Google Sheet use the Enville OOM menu > Set admin code.';
  if (set.indexOf(String(code || '').trim()) < 0) {
    cache.put('fails', String(fails + 1), 600);
    Utilities.sleep(Math.min(1000 * (fails + 1), 6000));
    return 'Wrong admin code.';
  }
  cache.remove('fails');
  return true;
}
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return json_({ ok: false, error: 'Bad request.' }); }
  if (d.action !== 'submitPhoto') {
    const gate = checkCode_(d.code);
    if (gate !== true) return json_({ ok: false, error: gate });
  }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    let out;
    switch (d.action) {
      case 'login': out = { ok: true }; break;
      case 'saveRound': out = saveRound_(d.round || {}); break;
      case 'deleteRound': out = deleteRound_(num_(d.id)); break;
      case 'savePhoto': out = savePhoto_(String(d.quarter || ''), String(d.dataUrl || '')); break;
      case 'deletePhoto': out = deletePhoto_(String(d.quarter || '')); break;
      case 'addPlayer': out = addPlayer_(String(d.name || '')); break;
      case 'setActive': out = setActive_(String(d.name || ''), !!d.active); break;
      case 'submitPhoto': out = submitPhoto_(d); break;
      case 'adminAddPhoto': out = addPhoto_(String(d.quarter || ''), String(d.dataUrl || ''), String(d.name || ''), String(d.caption || ''), 'approved'); break;
      case 'getGallery': out = { ok: true, items: gallery_() }; break;
      case 'approvePhoto': out = approvePhoto_(num_(d.id)); break;
      case 'deleteGalleryPhoto': out = deleteGalleryPhoto_(num_(d.id)); break;
      case 'getMoney': out = getMoney_(); break;
      case 'saveMoneyConfig': out = saveMoneyConfig_(d); break;
      case 'setPaid': out = setPaid_(num_(d.roundId), String(d.prize || ''), String(d.player || ''), !!d.paid); break;
      case 'settlePlayer': out = settlePlayer_(String(d.player || '')); break;
      case 'setChampion': out = setChampion_(String(d.quarter || ''), String(d.player || ''), String(d.note || '')); break;
      case 'clearChampion': out = clearChampion_(String(d.quarter || '')); break;
      case 'setPhotoUrl': out = setUrl_('photourl_', String(d.quarter || ''), String(d.url || ''), false); break;
      case 'clearPhotoUrl': out = clearUrl_('photourl_', String(d.quarter || '')); break;
      case 'setHeroUrl': out = setUrl_('herourl_', String(d.quarter || ''), String(d.url || ''), true); break;
      case 'clearHeroUrl': out = clearUrl_('herourl_', String(d.quarter || '')); break;
      case 'saveHero': out = saveHero_(String(d.quarter || ''), String(d.dataUrl || '')); break;
      case 'setHeroMode': out = setHeroMode_(String(d.quarter || ''), String(d.mode || '')); break;
      case 'deleteHero': out = deleteHero_(String(d.quarter || '')); break;
      case 'addAnnouncement': out = addAnnouncement_(String(d.title || ''), String(d.message || '')); break;
      case 'deleteAnnouncement': out = deleteAnnouncement_(num_(d.id)); break;
      case 'exportQuarter': out = exportQuarter_(String(d.quarter || '')); break;
      default: out = { ok: false, error: 'Unknown action.' };
    }
    CacheService.getScriptCache().remove('live_ok');
    return json_(out);
  } catch (err) { return json_({ ok: false, error: String(err) }); }
  finally { try { lock.releaseLock(); } catch (x) {} }
}

function err_(m) { return { ok: false, error: m }; }
function payout_(players) { const pot = players * PER_PLAYER; return SPLIT.map(function (pc) { return Math.round(pot * pc / 100); }); }

function saveRound_(r) {
  const date = String(r.date || '').slice(0, 10), course = String(r.course || '').trim(), n = Math.round(num_(r.players));
  if (!validDate_(date)) return err_('Please choose a valid date.');
  if (COURSES.indexOf(course) < 0) return err_('Choose Highgate or Lodge.');
  if (!(n >= 5 && n <= 60)) return err_('Number of players must be between 5 and 60 (at least 5 to pay five places).');
  const names = players_().map(function (p) { return p.name; });
  const pl = (r.places || []).slice(0, 5);
  if (pl.length !== 5) return err_('Enter all five places.');
  const seen = {}; let prev = 999;
  for (let i = 0; i < 5; i++) {
    const nm = String(pl[i].player || '').trim(), sf = Math.round(num_(pl[i].stb));
    if (names.indexOf(nm) < 0) return err_('Place ' + (i + 1) + ': choose a player from the list.');
    if (seen[nm]) return err_(nm + ' is in the top 5 twice.');
    seen[nm] = 1;
    if (!(sf >= 10 && sf <= 60)) return err_('Place ' + (i + 1) + ': Stableford should be between 10 and 60.');
    if (sf > prev) return err_('Place ' + (i + 1) + ' has more Stableford points than the place above. Check the order.');
    prev = sf; pl[i] = { player: nm, stb: sf };
  }
  const f9 = String(r.front || '').trim(), b9 = String(r.back || '').trim(), team = String(r.team || '').trim().slice(0, 80);
  if (f9 && names.indexOf(f9) < 0) return err_('Front 9 winner is not in the player list.');
  if (b9 && names.indexOf(b9) < 0) return err_('Back 9 winner is not in the player list.');
  const rounds = read_('Rounds'), id0 = num_(r.id);
  const clash = rounds.filter(function (x) { return iso_(x[2]) === date && num_(x[0]) !== id0; })[0];
  if (clash) return err_('There is already a round on ' + date + ' (' + clash[7] + '). Edit that round instead.');
  const oldRow = id0 ? rounds.filter(function (x) { return num_(x[0]) === id0; })[0] : null;
  if (id0 && !oldRow) return err_('That round no longer exists.');
  const id = id0 || (rounds.reduce(function (m, x) { return Math.max(m, num_(x[0])); }, 0) + 1);
  const q = qOf_(date), pts = payout_(n);
  const newRound = [id, q, date, course, n, n * PER_PLAYER, sum_(pts), '', String(r.notes || '').trim().slice(0, 200), f9, b9, team];
  const keepR = rounds.filter(function (x) { return num_(x[0]) !== id; });
  put_('Rounds', keepR.concat([newRound]));
  const keepP = read_('Results').filter(function (x) { return num_(x[0]) !== id; });
  put_('Results', keepP.concat(pl.map(function (p, i) { return [id, date, i + 1, p.player, pts[i], p.stb, course]; })));
  const touched = [q]; if (oldRow && oldRow[1] !== q) touched.push(String(oldRow[1]));
  touched.forEach(function (t) { relabel_(t); rebuildQuarter_(t); });
  rebuildPayouts_();
  const label = rounds_().filter(function (x) { return x.id === id; })[0].label;
  audit_(oldRow ? 'edit round' : 'add round', label + ' ' + q + ' ' + date + ' ' + course + ' ' + n + ' players');
  return { ok: true, id: id, label: label, quarter: q, pot: n * PER_PLAYER, points: pts, replaced: !!oldRow };
}
function deleteRound_(id) {
  const rounds = read_('Rounds'), row = rounds.filter(function (x) { return num_(x[0]) === id; })[0];
  if (!row) return err_('That round no longer exists.');
  put_('Rounds', rounds.filter(function (x) { return num_(x[0]) !== id; }));
  put_('Results', read_('Results').filter(function (x) { return num_(x[0]) !== id; }));
  relabel_(String(row[1])); rebuildQuarter_(String(row[1])); rebuildPayouts_();
  audit_('delete round', row[7] + ' ' + row[1] + ' ' + iso_(row[2]));
  return { ok: true };
}
function photoTab_(q) { return 'Photo-' + q.replace(' ', '-'); }
function savePhoto_(q, dataUrl) {
  if (!/^(Winter|Spring|Summer|Autumn) \d{4}$/.test(q)) return err_('Choose a quarter.');
  const m = dataUrl.match(/^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/);
  if (!m) return err_('The photo must be a JPEG image.');
  if (m[1].length > 1500000) return err_('That photo is too large. Try a smaller one.');
  const name = photoTab_(q); let sh = ss_().getSheetByName(name);
  if (!sh) sh = ss_().insertSheet(name); else sh.clear();
  const parts = []; for (let i = 0; i < m[1].length; i += 40000) parts.push([m[1].slice(i, i + 40000)]);
  sh.getRange(1, 1, 1, 1).setValues([['photo']]);
  sh.getRange(2, 1, parts.length, 1).setValues(parts);
  audit_('save photo', q);
  return { ok: true };
}
function setChampion_(q, player, note) {
  if (!/^(Winter|Spring|Summer|Autumn) \d{4}$/.test(q)) return err_('Choose a quarter.');
  const rows = read_('Quarter Standings').filter(function (r) { return r[0] === q; }).sort(function (a, b) { return num_(b[6]) - num_(a[6]); });
  if (!rows.length || num_(rows[0][6]) <= 0) return err_('There are no points in ' + q + ' yet.');
  const top = num_(rows[0][6]), leaders = rows.filter(function (r) { return num_(r[6]) === top; }).map(function (r) { return String(r[2]); });
  if (leaders.length < 2) return err_('Nobody is tied for first in ' + q + '. ' + leaders[0] + ' leads outright.');
  if (leaders.indexOf(player) < 0) return err_('The winner must be one of the tied players: ' + leaders.join(', ') + '.');
  setSetting_('champion_' + q, player); setSetting_('champnote_' + q, note.trim().slice(0, 120));
  rebuildQuarter_(q); audit_('set champion', q + ' ' + player);
  return { ok: true, leaders: leaders };
}
function clearChampion_(q) {
  delSetting_('champion_' + q); delSetting_('champnote_' + q); rebuildQuarter_(q); audit_('clear champion', q);
  return { ok: true };
}
function driveId_(u) {
  u = u.trim(); let m = u.match(/\/d\/([A-Za-z0-9_-]{20,})/) || u.match(/[?&]id=([A-Za-z0-9_-]{20,})/) || u.match(/^([A-Za-z0-9_-]{25,})$/);
  return m ? m[1] : '';
}
function setUrl_(prefix, q, url, isHero) {
  if (!/^(Winter|Spring|Summer|Autumn) \d{4}$/.test(q)) return err_('Choose a quarter.');
  const id = driveId_(url);
  if (!id) return err_('That does not look like a Google Drive link. In Drive: right-click the photo > Share > Anyone with the link > Copy link.');
  setSetting_(prefix + q, 'https://drive.google.com/thumbnail?id=' + id + '&sz=w1600');
  if (isHero) setSetting_('hero_' + q, 'custom');
  audit_(prefix + 'set', q);
  return { ok: true };
}
function clearUrl_(prefix, q) {
  delSetting_(prefix + q);
  if (prefix === 'herourl_' && setting_('hero_' + q) === 'custom' && !ss_().getSheetByName(heroTab_(q))) setSetting_('hero_' + q, 'default');
  audit_(prefix + 'clear', q);
  return { ok: true };
}
function heroTab_(q) { return 'Hero-' + q.replace(' ', '-'); }
function saveHero_(q, dataUrl) {
  if (!/^(Winter|Spring|Summer|Autumn) \d{4}$/.test(q)) return err_('Choose a quarter.');
  const m = dataUrl.match(/^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/);
  if (!m) return err_('The image must be a JPEG.');
  if (m[1].length > 1500000) return err_('That image is too large. Try a smaller one.');
  const name = heroTab_(q); let sh = ss_().getSheetByName(name);
  if (!sh) sh = ss_().insertSheet(name); else sh.clear();
  const parts = []; for (let i = 0; i < m[1].length; i += 40000) parts.push([m[1].slice(i, i + 40000)]);
  sh.getRange(1, 1, 1, 1).setValues([['hero']]); sh.getRange(2, 1, parts.length, 1).setValues(parts);
  setSetting_('hero_' + q, 'custom'); audit_('save hero image', q);
  return { ok: true };
}
function setHeroMode_(q, mode) {
  if (!/^(Winter|Spring|Summer|Autumn) \d{4}$/.test(q)) return err_('Choose a quarter.');
  if (['default', 'winner', 'custom'].indexOf(mode) < 0) return err_('Unknown choice.');
  if (mode === 'custom' && !ss_().getSheetByName(heroTab_(q))) return err_('Upload an image first.');
  setSetting_('hero_' + q, mode); audit_('hero image', q + ' ' + mode);
  return { ok: true };
}
function deleteHero_(q) {
  const sh = ss_().getSheetByName(heroTab_(q)); if (sh) ss_().deleteSheet(sh);
  if (setting_('hero_' + q) === 'custom') setSetting_('hero_' + q, 'default');
  audit_('delete hero image', q);
  return { ok: true };
}
function deletePhoto_(q) {
  const sh = ss_().getSheetByName(photoTab_(q));
  if (sh) { ss_().deleteSheet(sh); audit_('delete photo', q); }
  delSetting_('photourl_' + q);
  return { ok: true };
}
function addPlayer_(name) {
  name = name.trim().replace(/\s+/g, ' ');
  if (name.length < 3 || name.length > 40 || /[,"]/.test(name)) return err_('Enter the full name (3 to 40 characters, no commas).');
  const ps = read_('Players');
  if (ps.some(function (r) { return String(r[0]).toLowerCase() === name.toLowerCase(); })) return err_('That player is already on the list.');
  ps.push([name, 'Y']); put_('Players', ps); rebuildQuarter_(setting_('live_quarter') || qOf_(today_()));
  audit_('add player', name);
  return { ok: true };
}
function setActive_(name, active) {
  const ps = read_('Players'); let hit = false;
  ps.forEach(function (r) { if (r[0] === name) { r[1] = active ? 'Y' : 'N'; hit = true; } });
  if (!hit) return err_('Player not found.');
  put_('Players', ps); rebuildQuarter_(setting_('live_quarter') || qOf_(today_()));
  audit_(active ? 'activate player' : 'deactivate player', name);
  return { ok: true };
}

function addAnnouncement_(title, message) {
  title = title.trim(); message = message.trim();
  if (title.length < 2 || title.length > 80) return err_('Give the announcement a title (up to 80 characters).');
  if (message.length < 2 || message.length > 1000) return err_('Write the message (up to 1000 characters).');
  const rows = read_('Announcements'), id = rows.reduce(function (m, r) { return Math.max(m, num_(r[0])); }, 0) + 1;
  rows.push([id, today_(), title, message]); put_('Announcements', rows);
  audit_('add announcement', title);
  return { ok: true, id: id };
}
function deleteAnnouncement_(id) {
  const rows = read_('Announcements'), hit = rows.filter(function (r) { return num_(r[0]) === id; })[0];
  if (!hit) return err_('That announcement no longer exists.');
  put_('Announcements', rows.filter(function (r) { return num_(r[0]) !== id; }));
  audit_('delete announcement', String(hit[2]));
  return { ok: true };
}

/* ---------- photo gallery: players send photos, the admin approves them ---------- */
function galleryFolder_() { const it = DriveApp.getFoldersByName('Enville Golf Photos'); return it.hasNext() ? it.next() : DriveApp.createFolder('Enville Golf Photos'); }
function addPhoto_(q, dataUrl, name, caption, status) {
  if (!/^(Winter|Spring|Summer|Autumn) \d{4}$/.test(q)) return err_('Choose a quarter.');
  const m = dataUrl.match(/^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/);
  if (!m) return err_('The photo must be a JPEG image.');
  if (m[1].length > 2400000) return err_('That photo is too large. Try a smaller one.');
  name = name.trim().replace(/\s+/g, ' ').slice(0, 40); caption = caption.trim().slice(0, 120);
  const file = galleryFolder_().createFile(Utilities.newBlob(Utilities.base64Decode(m[1]), 'image/jpeg', 'photo-' + q.replace(' ', '-') + '-' + new Date().getTime() + '.jpg'));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const rows = read_('Gallery'), id = rows.reduce(function (mx, r) { return Math.max(mx, num_(r[0])); }, 0) + 1;
  rows.push([id, q, today_(), name, caption, file.getId(), status]); put_('Gallery', rows);
  audit_('photo ' + status, q + ' ' + (name || 'anonymous'));
  return { ok: true, id: id, status: status };
}
function submitPhoto_(d) {
  const cache = CacheService.getScriptCache(), n = num_(cache.get('photo_rate'));
  if (n >= 10) return err_('A lot of photos have been sent in the last hour. Please try again later.');
  cache.put('photo_rate', String(n + 1), 3600);
  const out = addPhoto_(String(d.quarter || ''), String(d.dataUrl || ''), String(d.name || ''), String(d.caption || ''), 'pending');
  if (out.ok) { try { MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Enville golf: a photo is waiting for approval', (String(d.name || '').trim() || 'Someone') + ' sent a photo for ' + d.quarter + '. Open the admin page > Photos to approve or delete it.'); } catch (e) {} }
  return out;
}
function approvePhoto_(id) {
  const rows = read_('Gallery'); let hit = false;
  rows.forEach(function (r) { if (num_(r[0]) === id) { r[6] = 'approved'; hit = true; } });
  if (!hit) return err_('That photo no longer exists.');
  put_('Gallery', rows); audit_('photo approved', String(id)); return { ok: true, items: gallery_() };
}
function deleteGalleryPhoto_(id) {
  const rows = read_('Gallery'), hit = rows.filter(function (r) { return num_(r[0]) === id; })[0];
  if (!hit) return err_('That photo no longer exists.');
  try { DriveApp.getFileById(String(hit[5])).setTrashed(true); } catch (e) {}
  put_('Gallery', rows.filter(function (r) { return num_(r[0]) !== id; })); audit_('photo deleted', String(id));
  return { ok: true, items: gallery_() };
}

/* ---------- money: entry fees and who is owed what (admin only) ---------- */
const MONEY_DEFAULT = { fee: 2, front: 0.5, back: 0.5, team: 0.5, winner: 0.5, from: '2027-01-01' };
function moneyCfg_() {
  const c = {};
  Object.keys(MONEY_DEFAULT).forEach(function (k) { const v = setting_('money_' + k); c[k] = v === '' ? MONEY_DEFAULT[k] : (k === 'from' ? v : num_(v)); });
  return c;
}
function rebuildPayouts_() {
  const cfg = moneyCfg_(), paid = {};
  read_('Payouts').forEach(function (r) { paid[num_(r[0]) + '|' + r[2] + '|' + r[3]] = String(r[5]).toUpperCase() === 'Y'; });
  const res = results_(), rows = [];
  rounds_().filter(function (r) { return r.date >= cfg.from && r.players; }).sort(function (a, b) { return a.date < b.date ? -1 : 1; }).forEach(function (r) {
    const win = res.filter(function (x) { return x.rid === r.id && x.place === 1; })[0];
    [['Overall winner', win ? win.player : '', cfg.winner], ['Front 9', r.front, cfg.front], ['Back 9', r.back, cfg.back], ['Team side', r.team, cfg.team]].forEach(function (p) {
      const amt = Math.round(p[2] * r.players * 100) / 100;
      if (amt > 0) rows.push([r.id, r.date, p[0], p[1] || '', amt, paid[r.id + '|' + p[0] + '|' + (p[1] || '')] ? 'Y' : 'N']);
    });
  });
  put_('Payouts', rows);
}
function getMoney_() {
  const cfg = moneyCfg_(), rs = {}; rounds_().forEach(function (r) { rs[r.id] = r; });
  const pay = read_('Payouts').map(function (r) { const rd = rs[num_(r[0])] || {}; return { roundId: num_(r[0]), round: rd.label || '', quarter: rd.quarter || '', date: iso_(r[1]), prize: String(r[2]), player: String(r[3]), amount: num_(r[4]), paid: String(r[5]).toUpperCase() === 'Y' }; });
  const owed = {}; let unassigned = 0, collected = 0;
  pay.forEach(function (p) { collected += p.amount; if (p.paid) return; if (p.player) owed[p.player] = (owed[p.player] || 0) + p.amount; else unassigned += p.amount; });
  return { ok: true, config: cfg, payouts: pay, owed: Object.keys(owed).sort().map(function (n) { return { player: n, amount: Math.round(owed[n] * 100) / 100 }; }), unassigned: Math.round(unassigned * 100) / 100, collected: Math.round(collected * 100) / 100 };
}
function saveMoneyConfig_(d) {
  const o = {}; ['fee', 'front', 'back', 'team', 'winner'].forEach(function (k) { o[k] = Math.round(num_(d[k]) * 100) / 100; });
  if (['fee', 'front', 'back', 'team', 'winner'].some(function (k) { return o[k] < 0 || o[k] > 50; })) return err_('Amounts must be between 0 and 50.');
  if (o.front + o.back + o.team + o.winner > o.fee + 0.001) return err_('The prizes add up to more than the entry fee.');
  const from = String(d.from || '').slice(0, 10); if (!validDate_(from)) return err_('Choose the date money tracking starts.');
  Object.keys(o).forEach(function (k) { setSetting_('money_' + k, String(o[k])); }); setSetting_('money_from', from);
  rebuildPayouts_(); audit_('money settings', JSON.stringify(o) + ' from ' + from);
  return getMoney_();
}
function setPaid_(roundId, prize, player, paid) {
  const rows = read_('Payouts'); let hit = false;
  rows.forEach(function (r) { if (num_(r[0]) === roundId && r[2] === prize && String(r[3]) === player) { r[5] = paid ? 'Y' : 'N'; hit = true; } });
  if (!hit) return err_('That payout no longer exists.');
  put_('Payouts', rows); audit_(paid ? 'paid' : 'unpaid', prize + ' ' + player);
  return getMoney_();
}
function settlePlayer_(player) {
  const rows = read_('Payouts'); let n = 0;
  rows.forEach(function (r) { if (String(r[3]) === player && String(r[5]).toUpperCase() !== 'Y') { r[5] = 'Y'; n++; } });
  put_('Payouts', rows); audit_('settle', player + ' (' + n + ')');
  return getMoney_();
}

/* ---------- quarter workbook for checking / downloading ---------- */
function exportQuarter_(q) {
  if (!/^(Winter|Spring|Summer|Autumn) \d{4}$/.test(q)) return err_('Choose a quarter.');
  const rs = rounds_().filter(function (r) { return r.quarter === q; }).sort(function (a, b) { return a.date < b.date ? -1 : 1; });
  if (!rs.length) return err_('There are no rounds in ' + q + ' yet.');
  const inQ = {}; rs.forEach(function (r) { inQ[r.id] = r; });
  const res = results_().filter(function (x) { return inQ[x.rid]; });
  const props = PropertiesService.getScriptProperties(), key = 'EXPORT_' + q.replace(' ', '_');
  let out = null;
  try { if (props.getProperty(key)) out = SpreadsheetApp.openById(props.getProperty(key)); } catch (x) { out = null; }
  if (!out) {
    out = SpreadsheetApp.create('Enville OOM - ' + q); props.setProperty(key, out.getId());
    try { const parent = DriveApp.getFileById(ss_().getId()).getParents(); if (parent.hasNext()) { const f = DriveApp.getFileById(out.getId()); parent.next().addFile(f); DriveApp.getRootFolder().removeFile(f); } } catch (x) {}
  }
  ['Order of Merit', 'Rounds', 'Results'].forEach(function (n) { const s = out.getSheetByName(n); if (s) s.clear(); else out.insertSheet(n); });
  const dflt = out.getSheetByName('Sheet1'); if (dflt) out.deleteSheet(dflt);
  const mo = [0, 1, 2].map(function (i) { return MONTH3[(SEASONS.indexOf(q.split(' ')[0]) * 3) + i]; });
  const R = out.getSheetByName('Results'), rows = [['Round', 'Date', 'Month', 'Place', 'Player', 'Merit Points', 'Stableford', 'Course']];
  res.forEach(function (x) { const r = inQ[x.rid]; rows.push([r.label, toDate_(r.date), mo[mIdx_(r.date)], x.place, x.player, x.points, x.stb === null ? '' : x.stb, x.course]); });
  R.getRange(1, 1, rows.length, 8).setValues(rows); R.getRange(2, 2, Math.max(rows.length - 1, 1), 1).setNumberFormat('dd/mm/yyyy');
  const S = out.getSheetByName('Rounds'), rr = [['Round', 'Date', 'Course', 'Players', 'Pot (players x ' + PER_PLAYER + ')', 'Points awarded', 'Check', 'Front 9 winner', 'Back 9 winner']];
  rs.forEach(function (r, i) { const n = i + 2; rr.push([r.label, toDate_(r.date), r.course, r.players, '=D' + n + '*' + PER_PLAYER, '=SUMIFS(Results!F:F,Results!A:A,A' + n + ')', '=IF(E' + n + '=F' + n + ',"OK","CHECK")', r.front, r.back]); });
  S.getRange(1, 1, rr.length, 9).setValues(rr); S.getRange(2, 2, Math.max(rr.length - 1, 1), 1).setNumberFormat('dd/mm/yyyy');
  const st = standingRows_(q, rounds_(), results_(), players_(), champion_(q)), O = out.getSheetByName('Order of Merit'), last = st.length + 1;
  const oo = [['Position', 'Player', 'Total', mo[0], mo[1], mo[2], 'Behind leader']];
  st.forEach(function (r, i) { const n = i + 2; oo.push(['=RANK(C' + n + ',$C$2:$C$' + last + ')', r[2], '=SUM(D' + n + ':F' + n + ')',
    '=SUMIFS(Results!$F:$F,Results!$E:$E,$B' + n + ',Results!$C:$C,D$1)', '=SUMIFS(Results!$F:$F,Results!$E:$E,$B' + n + ',Results!$C:$C,E$1)', '=SUMIFS(Results!$F:$F,Results!$E:$E,$B' + n + ',Results!$C:$C,F$1)', '=C' + n + '-MAX($C$2:$C$' + last + ')']); });
  O.getRange(1, 1, oo.length, 7).setValues(oo);
  [O, S, R].forEach(function (s) { s.setFrozenRows(1); });
  audit_('export quarter', q);
  return { ok: true, url: out.getUrl(), quarter: q };
}

/* ---------- menu inside the Google Sheet ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Enville OOM')
    .addItem('Set admin code(s)', 'setAdminCode')
    .addItem('Convert dates to UK format (run once)', 'convertDates')
    .addItem('Turn on monthly backups', 'enableBackups')
    .addItem('Back up now', 'backupMenu')
    .addItem('Recalculate the live quarter', 'recalcLive')
    .addItem('Recalculate a quarter...', 'recalcAsk')
    .addToUi();
}
function setAdminCode() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Admin code(s)', 'Type the code the admin page will ask for. For more than one admin, separate codes with commas. Use something that is not easy to guess.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const v = r.getResponseText().trim();
  if (v.length < 8) { ui.alert('Please use at least 8 characters.'); return; }
  PropertiesService.getScriptProperties().setProperty('ADMIN_CODE', v);
  ui.alert('Saved. The admin page will now ask for this code.');
}
function backupNow() {
  const f = DriveApp.getFileById(ss_().getId()), name = ss_().getName(), it = DriveApp.getFoldersByName('Enville Golf Backups');
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder('Enville Golf Backups');
  f.makeCopy(name + ' backup ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), folder);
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
function convertDates() {
  ss_().setSpreadsheetLocale('en_GB'); ss_().setSpreadsheetTimeZone(TZ);
  ['Rounds', 'Results', 'Announcements'].forEach(function (n) { put_(n, read_(n)); });
  SpreadsheetApp.getUi().alert('Done. Dates are now real dates shown as dd/mm/yyyy, and the sheet is set to the UK.');
}
function recalcLive() { const q = qOf_(today_()); setSetting_('live_quarter', q); rebuildQuarter_(q); SpreadsheetApp.getUi().alert('Recalculated ' + q + '.'); }
function recalcAsk() {
  const ui = SpreadsheetApp.getUi(), r = ui.prompt('Recalculate which quarter?', 'For example: Autumn 2026', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const q = r.getResponseText().trim();
  if (!/^(Winter|Spring|Summer|Autumn) \d{4}$/.test(q)) { ui.alert('That is not a quarter name.'); return; }
  rebuildQuarter_(q); ui.alert('Recalculated ' + q + ' from the Rounds and Results tabs.');
}
