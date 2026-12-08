// NextRole (formerly Ladder) – Google Apps Script backend, version 6 (Google sign-in with a Members list; each member gets their own data; sign-in lasts 90 days).
// Sheets sync, Calendar (exam + goal dates), daily Drive backups and an error log.
//
// Setup:
// 1) Make a new Google Sheet > Extensions > Apps Script. Paste this file.
// 2) Google Cloud console (console.cloud.google.com) > APIs & Services:
//    a) OAuth consent screen: External, fill in the app name and your email. Publish the app (sign-in only asks for name and email, so no review is needed).
//    b) Credentials > Create credentials > OAuth client ID > Web application.
//       Authorised JavaScript origins: the address you open NextRole from, e.g. https://yourname.github.io (no path, no slash at the end).
//    c) Copy the Client ID into CLIENT_ID below.
// 3) Choose "authorize" in the toolbar and click Run once. It adds a Members tab with your own email.
//    Add one row per person who may sign in. Set Active to "no" to lock someone out. You own the "Data" tab;
//    every other member gets their own "Data <email>" tab and their own folders in Drive.
// 4) Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone. Copy the /exec link into NextRole > Settings, then Sign in with Google.
// After edits: Deploy > Manage deployments > pencil icon > Version: New version > Deploy.
const CLIENT_ID = '224850589575-j8hivvqgbrqtg0eufdu05j9hg277iorc.apps.googleusercontent.com';
const VERSION = 6;
const SESS_DAYS = 90; // how long a sign-in lasts; it renews itself while the app is used
let ME = ''; // email of the member making this request
const CAL_NAME = 'Career';

function authorize() {
  LockService.getScriptLock(); CacheService.getScriptCache(); SpreadsheetApp.getActiveSpreadsheet();
  CalendarApp.getDefaultCalendar(); DriveApp.getRootFolder();
  UrlFetchApp.getRequest('https://oauth2.googleapis.com/tokeninfo'); members();
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out({ error: 'Bad request' }); }
  // the client ID is public: the app needs it to show the Google button
  if (b.action === 'cfg') return out({ clientId: CLIENT_ID, v: VERSION });
  if (/^CHANGE_ME/.test(CLIENT_ID)) return out({ error: 'Put your Google client ID in the first lines of Code.gs' });
  const ses = b.sess ? checkSess(b.sess) : null, em = ses ? ses.e : whoIs(b.idt);
  if (!em) return out({ error: 'Sign-in expired. Sign in again.', code: 'auth' });
  // checked on every request, so taking someone off the list locks them out at once
  if (!isMember(em)) { logErr('auth', 'Not on the Members list: ' + em); return out({ error: em + ' is not on the Members list', code: 'member' }); }
  ME = em;
  try {
    const r = route(b);
    // fresh pass after a Google sign-in, or when the current one is past its first 10 days
    if (r && !r.error && (!ses || ses.x - Date.now() < (SESS_DAYS - 10) * 864e5)) { const x = Date.now() + SESS_DAYS * 864e5; r.sess = mkSess(em, x); r.sessExp = x; }
    return out(r);
  }
  catch (x) { logErr(b.action || 'sync', (x && x.stack) || x); return out({ error: String((x && x.message) || x) }); }
}

function route(b) {
  switch (b.action) {
    case 'health': return health();
    case 'backups': return listBackups();
    case 'getbackup': return getBackup(b.fid);
    case 'upload': return uploadFile(b);
    case 'getfile': return getFile(b.fid);
    case 'delfile': return delFile(b.fid);
    case 'snap': return withLock(() => ({ name: saveBackup(Object.values(readData(dataSheet())), 'before-restore') }));
    default: return withLock(() => syncAll(b));
  }
}

function withLock(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { error: 'Busy, try again' };
  try { return fn(); } finally { lock.releaseLock(); }
}

// ---------- Sign-in and members ----------
// Returns the verified email in a Google ID token, or ''.
function whoIs(t) {
  if (typeof t !== 'string' || t.length > 4096 || t.split('.').length !== 3) return '';
  // cheap local check first so junk never costs a fetch
  let p; try { p = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(t.split('.')[1])).getDataAsString()); } catch (x) { return ''; }
  if (p.aud !== CLIENT_ID || +p.exp * 1000 < Date.now()) return '';
  const cache = CacheService.getScriptCache();
  const k = 'idt' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t));
  const hit = cache.get(k);
  if (hit) return hit;
  // Google checks the signature
  const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(t), { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) return '';
  const j = JSON.parse(r.getContentText());
  if (j.aud !== CLIENT_ID || String(j.email_verified) !== 'true' || !/^(https:\/\/)?accounts\.google\.com$/.test(j.iss) || +j.exp * 1000 < Date.now()) return '';
  const em = String(j.email || '').trim().toLowerCase();
  if (em) cache.put(k, em, Math.max(1, Math.min(21600, Math.floor(+j.exp - Date.now() / 1000))));
  return em;
}
// Long sign-in pass: email + expiry, signed with a secret kept in Script Properties.
// To sign everyone out, delete the "sessKey" property in Project Settings > Script Properties.
function sessKey() {
  const P = PropertiesService.getScriptProperties();
  let k = P.getProperty('sessKey');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); P.setProperty('sessKey', k); }
  return k;
}
function sig(p) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(p, sessKey())).replace(/=+$/, ''); }
function mkSess(e, x) { const p = Utilities.base64EncodeWebSafe(JSON.stringify({ e: e, x: x })).replace(/=+$/, ''); return p + '.' + sig(p); }
function checkSess(t) {
  if (typeof t !== 'string' || t.length > 1000) return null;
  const i = t.indexOf('.'), p = t.slice(0, i), g = t.slice(i + 1);
  if (i < 1 || g !== sig(p)) return null;
  let o; try { o = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(p + '==='.slice((p.length + 3) % 4))).getDataAsString()); } catch (x) { return null; }
  return o && typeof o.e === 'string' && +o.x > Date.now() ? { e: o.e, x: +o.x } : null;
}
function owner() { return String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); }
function isOwner() { return !!ME && ME === owner(); }
function members() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Members');
  if (!sh) {
    sh = ss.insertSheet('Members', 0);
    sh.appendRow(['Email', 'Name', 'Active (yes / no)']);
    sh.appendRow([owner(), 'Owner', 'yes']);
    sh.setFrozenRows(1);
  }
  return sh;
}
function isMember(em) {
  return members().getDataRange().getValues().slice(1).some(r =>
    String(r[0]).trim().toLowerCase() === em && !/^(no|n|false|0)$/i.test(String(r[2]).trim()));
}

// ---------- Sheets sync ----------
function dataSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), n = isOwner() ? 'Data' : 'Data ' + ME;
  return ss.getSheetByName(n) || ss.insertSheet(n, ss.getNumSheets());
}
function readData(sh) {
  const m = {};
  sh.getDataRange().getValues().forEach(r => {
    if (!r[0] || r[0] === 'id') return;
    try { m[r[0]] = JSON.parse(r[1]); } catch (x) { logErr('sheet', 'Skipped an unreadable row: ' + r[0]); }
  });
  return m;
}
function syncAll(b) {
  const sh = dataSheet(), m = readData(sh);
  (Array.isArray(b.items) ? b.items : []).forEach(i => {
    if (!i || typeof i.id !== 'string' || !/^[\w.:-]{1,80}$/.test(i.id)) return;
    if (!m[i.id] || (+m[i.id].updated || 0) < (+i.updated || 0)) m[i.id] = i;
  });
  const all = Object.values(m);
  sh.clear();
  sh.appendRow(['id', 'json (do not edit)', 'type', 'date', 'title', 'detail', 'progress / score', 'deleted']);
  if (all.length) sh.getRange(2, 1, all.length, 8).setValues(all.map(i => [
    i.id, JSON.stringify(i), i.kind,
    i.date || i.due || i.start || '',
    i.kind === 'po' ? i.c + ' ' + i.n : i.kind === 'rev' ? 'Review ' + i.mo : (i.title || i.name || i.n || i.qual || (i.kind === 'sit' ? i.c + ' attempt' : '')),
    i.impact || i.next || i.st || i.res || i.co || i.inst || i.type || '',
    i.pct !== undefined ? i.pct : (i.score || i.hrs || i.lvl || ''),
    i.deleted ? 'yes' : '']));
  sh.setFrozenRows(1);
  let cal = '';
  if (b.events && isOwner()) { try { syncCal(b.events); cal = 'ok'; } catch (x) { cal = String((x && x.message) || x); logErr('calendar', x); } }
  let bk = '';
  try { bk = autoBackup(all); } catch (x) { logErr('backup', x); }
  return { items: all, cal: cal, bk: bk, v: VERSION, own: isOwner() };
}

// ---------- Calendar ----------
function syncCal(ev) {
  const cal = CalendarApp.getCalendarsByName(CAL_NAME)[0] || CalendarApp.createCalendar(CAL_NAME);
  const P = PropertiesService.getScriptProperties();
  const map = JSON.parse(P.getProperty('cal') || '{}'), seen = {}, tz = cal.getTimeZone();
  const at = (d, t) => Utilities.parseDate(d + ' ' + t, tz, 'yyyy-MM-dd HH:mm');
  const drop = m => { try { if (m.r) cal.getEventSeriesById(m.id).deleteEventSeries(); else cal.getEventById(m.id).deleteEvent(); } catch (x) {} };
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  (Array.isArray(ev) ? ev : []).forEach(e => {
    if (!e) return;
    const title = String(e.title || '').slice(0, 200), key = String(e.key || '').slice(0, 120);
    if (e.rec) {
      // weekly class: one repeating event per day and time
      const D = /^\d{4}-\d{2}-\d{2}$/, T = /^\d{2}:\d{2}$/;
      if (!(+e.day >= 0 && +e.day <= 6) || !T.test(e.t1) || !T.test(e.t2) || e.t2 <= e.t1) return;
      const from = D.test(e.from) ? e.from : '', until = D.test(e.until) ? e.until : '';
      const loc = String(e.loc || '').slice(0, 200), desc = String(e.desc || '').slice(0, 1000);
      seen[key] = 1;
      const m = map[key], sig = [title, e.day, e.t1, e.t2, from, until, loc, desc].join('|');
      if (m && m.r && m.s === sig) return;
      if (m) drop(m);
      // first date the class meets, from its start date (or the day it was first synced)
      let s = from || (m && m.st) || today;
      for (let i = 0; i < 7; i++) {
        const d = Utilities.parseDate(s, tz, 'yyyy-MM-dd');
        if (+Utilities.formatDate(d, tz, 'u') % 7 === +e.day) break;
        s = Utilities.formatDate(new Date(d.getTime() + 36e5 * 26), tz, 'yyyy-MM-dd');
      }
      if (until && s > until) { delete map[key]; return; }
      const W = [CalendarApp.Weekday.SUNDAY, CalendarApp.Weekday.MONDAY, CalendarApp.Weekday.TUESDAY, CalendarApp.Weekday.WEDNESDAY, CalendarApp.Weekday.THURSDAY, CalendarApp.Weekday.FRIDAY, CalendarApp.Weekday.SATURDAY];
      let rule = CalendarApp.newRecurrence().addWeeklyRule().onlyOnWeekday(W[+e.day]);
      if (until) rule = rule.until(at(until, '23:59'));
      const x = cal.createEventSeries(title, at(s, e.t1), at(s, e.t2), rule, { location: loc, description: (desc ? desc + '\n\n' : '') + 'Added by NextRole' });
      x.removeAllReminders(); x.addPopupReminder(30);
      map[key] = { id: x.getId(), r: 1, s: sig, st: from || (m && m.st) || today };
      return;
    }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(e.date)) return;
    seen[key] = 1;
    const m = map[key];
    if (m && !m.r && m.d === e.date && m.t === title) return;
    if (m) drop(m);
    const x = cal.createAllDayEvent(title, new Date(e.date + 'T00:00:00'), { description: 'Added by NextRole' });
    x.removeAllReminders(); x.addPopupReminder(7 * 24 * 60); x.addPopupReminder(24 * 60);
    map[key] = { id: x.getId(), d: e.date, t: title };
  });
  Object.keys(map).forEach(k => { if (!seen[k]) { drop(map[k]); delete map[k]; } });
  P.setProperty('cal', JSON.stringify(map));
}

// ---------- Daily backups: Drive / Ladder Backups ----------
// Folder and file names keep the old "Ladder" name so existing backups still restore.
function topFolder(name) {
  const it = DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}
// the owner keeps the top folders; each other member gets a subfolder named after their email
function myFolder(name) {
  const t = topFolder(name);
  if (isOwner()) return t;
  const it = t.getFoldersByName(ME);
  return it.hasNext() ? it.next() : t.createFolder(ME);
}
function backupFolder() { return myFolder('Ladder Backups'); }
function pk(k) { return isOwner() ? k : k + ':' + ME; }
function stamp(fmt) { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), fmt); }
// Refreshes today's backup at most every 30 minutes.
function autoBackup(all) {
  const P = PropertiesService.getScriptProperties();
  if (Date.now() - +(P.getProperty(pk('bkAt')) || 0) < 30 * 60 * 1000) return P.getProperty(pk('bkDay')) || '';
  saveBackup(all, '');
  const day = stamp('yyyy-MM-dd');
  P.setProperty(pk('bkAt'), String(Date.now())); P.setProperty(pk('bkDay'), day);
  return day;
}
function saveBackup(all, label) {
  const fo = backupFolder();
  const name = 'ladder-backup-' + stamp('yyyy-MM-dd') + (label ? '-' + label + '-' + stamp('HHmm') : '') + '.json';
  const body = JSON.stringify({ v: 1, app: 'Ladder', saved: new Date().toISOString(), items: all });
  const it = fo.getFilesByName(name);
  if (it.hasNext()) it.next().setContent(body); else fo.createFile(name, body, 'application/json');
  prune(fo);
  return name;
}
// Keeps the 40 newest backups; older ones go to the Drive bin.
function prune(fo) {
  const files = [], it = fo.getFiles();
  while (it.hasNext()) { const f = it.next(); if (/^ladder-backup-.*\.json$/.test(f.getName())) files.push(f); }
  files.sort((a, b) => b.getDateCreated() - a.getDateCreated()).slice(40).forEach(f => f.setTrashed(true));
}
function listBackups() {
  const fo = backupFolder(), it = fo.getFiles(), o = [];
  while (it.hasNext()) {
    const f = it.next();
    if (/^ladder-backup-.*\.json$/.test(f.getName())) o.push({ fid: f.getId(), name: f.getName(), at: f.getLastUpdated().getTime(), size: f.getSize() });
  }
  o.sort((a, b) => b.at - a.at);
  return { backups: o.slice(0, 40) };
}
function getBackup(fid) {
  const f = DriveApp.getFileById(String(fid)), ps = f.getParents();
  if (!ps.hasNext() || ps.next().getId() !== backupFolder().getId()) return { error: 'Not a Ladder backup' };
  return { data: f.getBlob().getDataAsString() };
}

// ---------- Files: Drive / NextRole Results (exam slips) and NextRole Vault (everything else) ----------
function resultsFolder() { return myFolder('NextRole Results'); }
function vaultFolder() { return myFolder('NextRole Vault'); }
function inResults(f) { const ids = [resultsFolder().getId(), vaultFolder().getId()], ps = f.getParents(); while (ps.hasNext()) if (ids.indexOf(ps.next().getId()) >= 0) return true; return false; }
function uploadFile(b) {
  const name = String(b.name || 'result').replace(/[\\/:*?"<>|]/g, ' ').slice(0, 150);
  const mime = /^(application\/pdf|image\/[\w.+-]+)$/.test(String(b.mime)) ? b.mime : 'application/pdf';
  const bytes = Utilities.base64Decode(String(b.data || ''));
  if (!bytes.length) return { error: 'Empty file' };
  if (bytes.length > 10 * 1024 * 1024) return { error: 'File is larger than 10 MB' };
  const f = (b.folder === 'vault' ? vaultFolder() : resultsFolder()).createFile(Utilities.newBlob(bytes, mime, name));
  return { fid: f.getId(), url: f.getUrl() };
}
function getFile(fid) {
  const f = DriveApp.getFileById(String(fid));
  if (!inResults(f)) return { error: 'Not a NextRole file' };
  return { data: Utilities.base64Encode(f.getBlob().getBytes()), mime: f.getMimeType(), name: f.getName() };
}
function delFile(fid) {
  const f = DriveApp.getFileById(String(fid));
  if (!inResults(f)) return { error: 'Not a NextRole file' };
  f.setTrashed(true);
  return { ok: 1 };
}

// ---------- Connection check ----------
function health() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = dataSheet(), P = PropertiesService.getScriptProperties();
  const own = isOwner(), lg = ss.getSheetByName('Log'), n = own && lg ? Math.max(0, lg.getLastRow() - 1) : 0;
  // links only for the owner: other members cannot open the owner's Sheet or Drive
  return {
    v: VERSION, own: own, email: ME,
    sheet: { name: own ? ss.getName() : sh.getName(), url: own ? ss.getUrl() : '', rows: Math.max(0, sh.getLastRow() - 1) },
    backups: P.getProperty(pk('bkDay')) ? { url: own ? backupFolder().getUrl() : '', last: P.getProperty(pk('bkDay')) } : null,
    calendar: own && !!CalendarApp.getCalendarsByName(CAL_NAME)[0],
    errors: n
  };
}

// ---------- Error log: a "Log" tab in this Google Sheet ----------
function logErr(area, msg) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName('Log');
    if (!sh) { sh = ss.insertSheet('Log', ss.getNumSheets()); sh.appendRow(['time', 'area', 'message']); }
    sh.appendRow([new Date(), String(area), String(msg).slice(0, 500)]);
    if (sh.getLastRow() > 600) sh.deleteRows(2, sh.getLastRow() - 500);
  } catch (x) {}
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
