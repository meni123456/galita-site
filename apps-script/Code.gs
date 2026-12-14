/**
 * Galita site – connects the website to this Google Sheet.
 * Paste this into Extensions > Apps Script of the sheet "גליתא - ניהול האתר",
 * change the password below, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone).
 */

const ADMIN_PASSWORD = 'CHANGE-ME';   // <-- the password for the admin page on the site

const TABS = {menu: 'תפריט', cats: 'קטגוריות', tx: 'טקסטים והגדרות', sl: 'תמונות', rd: 'חידות'};
const IMAGE_FOLDER = 'Galita site images';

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
