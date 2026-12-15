/**
 * Galita site – connects the website to this Google Sheet.
 * Paste this into Extensions > Apps Script of the sheet "גליתא - ניהול האתר",
 * change the password below, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone).
 */

const ADMIN_PASSWORD = 'CHANGE-ME';   // <-- the password for the admin page on the site

const TABS = {menu: 'תפריט', cats: 'קטגוריות', tx: 'טקסטים והגדרות', sl: 'תמונות', rd: 'חידות'};
const IMAGE_FOLDER = 'Galita site images';
const STATS_TAB = 'סטטיסטיקה';      // visit log (not public: doGet never returns it)
const STAT_VIEWS = ['home','menu','wifi','story','work','kosher','treasure','social','contact','games','memory','trivia','review'];
const TZ = 'Asia/Jerusalem';

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function readAll_() {
  const ss = SpreadsheetApp.getActive();
  const out = {};
  Object.keys(TABS).forEach(function (k) {
    const sh = ss.getSheetByName(TABS[k]);
    out[k] = sh ? sh.getDataRange().getDisplayValues() : [];
  });
  return out;
}

// Public read: the site loads its content from here.
function doGet() {
  return json_(readAll_());
}

// Admin writes: password protected.
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return json_({ok: false, error: 'bad request'}); }
  if (b.action === 'hit') return hit_(b);   // anonymous visit counter, no password
  if (ADMIN_PASSWORD === 'CHANGE-ME' || b.pw !== ADMIN_PASSWORD) {
    Utilities.sleep(1000);
    return json_({ok: false, error: 'wrong password'});
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (b.action === 'check') return json_({ok: true, data: readAll_()});

    if (b.action === 'save') {
      const ss = SpreadsheetApp.getActive();
      Object.keys(b.tabs || {}).forEach(function (k) {
        if (!TABS[k]) return;
        const rows = b.tabs[k] || [];
        const sh = ss.getSheetByName(TABS[k]) || ss.insertSheet(TABS[k]);
        const w = rows.reduce(function (m, r) { return Math.max(m, r.length); }, 1);
        const data = rows.map(function (r) {
          const a = r.map(function (v) {
            v = v == null ? '' : String(v);
            if (/^\d+(\.\d+)?$/.test(v)) return Number(v);
            if (/^[=+\-@]/.test(v)) return "'" + v;   // never run text as a formula
            return v;
          });
          while (a.length < w) a.push('');
          return a;
        });
        sh.clearContents();
        if (data.length) sh.getRange(1, 1, data.length, w).setValues(data);
      });
      return json_({ok: true});
    }

    if (b.action === 'stats') return json_({ok: true, stats: stats_(Number(b.days) || 30)});

    if (b.action === 'upload') {
      const it = DriveApp.getFoldersByName(IMAGE_FOLDER);
      const folder = it.hasNext() ? it.next() : DriveApp.createFolder(IMAGE_FOLDER);
      const blob = Utilities.newBlob(Utilities.base64Decode(b.data), b.mime || 'image/jpeg', b.name || 'image.jpg');
      const f = folder.createFile(blob);
      f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return json_({ok: true, url: 'https://drive.google.com/thumbnail?id=' + f.getId() + '&sz=w1600'});
    }

    return json_({ok: false, error: 'unknown action'});
  } finally {
    lock.releaseLock();
  }
}

// One row per page view: time, page, language, random visit id, new visitor flag.
function hit_(b) {
  if (STAT_VIEWS.indexOf(b.v) < 0) return json_({ok: false});
  const l = ['he', 'en', 'ru', 'ar'].indexOf(b.l) < 0 ? '' : b.l;
  const s = String(b.s || '').replace(/[^\w]/g, '').slice(0, 16);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(4000)) return json_({ok: false});
  try {
    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName(STATS_TAB);
    if (!sh) { sh = ss.insertSheet(STATS_TAB); sh.appendRow(['זמן', 'עמוד', 'שפה', 'מזהה ביקור', 'מבקר חדש']); sh.setFrozenRows(1); }
    sh.appendRow([new Date(), b.v, l, s, b.n ? 1 : '']);
    if (sh.getLastRow() > 80000) sh.deleteRows(2, 20000);   // keep the log small
  } finally { lock.releaseLock(); }
  return json_({ok: true});
}

function stats_(days) {
  days = Math.min(Math.max(days, 1), 90);
  const sh = SpreadsheetApp.getActive().getSheetByName(STATS_TAB);
  const res = {days: days, visits: 0, views: 0, newVisitors: 0, today: 0, byDay: {}, pages: {}, langs: {}, hours: {}};
  if (!sh || sh.getLastRow() < 2) return res;
  const since = Date.now() - days * 864e5;
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
  const seen = {};
  rows.forEach(function (r) {
    const d = r[0] instanceof Date ? r[0] : new Date(r[0]);
    if (isNaN(d) || d.getTime() < since) return;
    res.views++;
    res.pages[r[1]] = (res.pages[r[1]] || 0) + 1;
    const id = r[3] || ('x' + d.getTime());
    if (seen[id]) return;
    seen[id] = 1;
    const day = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
    const hour = Utilities.formatDate(d, TZ, 'H');
    res.visits++;
    if (r[4]) res.newVisitors++;
    if (day === today) res.today++;
    res.byDay[day] = (res.byDay[day] || 0) + 1;
    res.hours[hour] = (res.hours[hour] || 0) + 1;
    const l = r[2] || 'he';
    res.langs[l] = (res.langs[l] || 0) + 1;
  });
  return res;
}
