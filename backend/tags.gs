// Mirai Tech City photos: self-tagging backend (Google Apps Script bound to the "Gallery tags" sheet).
// Deploy > New deployment > Web app: Execute as Me, Who has access: Anyone.
// Rows: time | photo | name | approved | check | added by. Delete a row to remove a tag.
// APPROVE=true means tags only show after you tick "approved".
const APPROVE = false;
function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const s = ss.getSheetByName('tags') || ss.insertSheet('tags');
  if (s.getLastRow() === 0) s.appendRow(['time', 'photo', 'name', 'approved']);
  return s;
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  const v = sheet_().getDataRange().getValues(), out = {};
  // Removal requests ticked "done" in the requests tab hide that name on that photo.
  const rq = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('requests'), gone = {}, rm = [];
  if (rq && rq.getLastRow() > 1) {
    const w = rq.getDataRange().getValues();
    for (let i = 1; i < w.length; i++) {
      if (w[i][5] !== true) continue;
      const k = String(w[i][1]), n = String(w[i][2]).replace(/^'/, '').trim();
      if (!k || !n) continue;
      gone[k + '\u0001' + n.toLowerCase()] = true; rm.push([k, n]);
    }
  }
  for (let i = 1; i < v.length; i++) {
    const k = String(v[i][1]), n = String(v[i][2]).replace(/^'/, '').trim();
    if (!k || !n) continue;
    if (APPROVE && v[i][3] !== true) continue;
    if (gone[k + '\u0001' + n.toLowerCase()]) continue;
    (out[k] = out[k] || []).push(n);
  }
  if (rm.length) out._rm = rm;
  const u = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('uploads');
  if (u && u.getLastRow() > 1) {
    // Column J "declined": tick it and the photo goes to the Drive bin (restorable for 30 days) and never shows.
    if (u.getRange(1, 10).getValue() !== 'declined') {
      u.getRange(1, 10, 1, 2).setValues([['declined', 'binned']]);
      u.getRange(2, 10, u.getLastRow() - 1, 1).insertCheckboxes();
    }
    const w = u.getRange(1, 1, u.getLastRow(), 11).getValues(), ups = [];
    for (let i = 1; i < w.length; i++) {
      if (w[i][9] === true) {
        if (!w[i][10]) {
          try { DriveApp.getFileById(String(w[i][6])).setTrashed(true); u.getRange(i + 1, 11).setValue(new Date()); }
          catch (err) { console.error('bin failed: ' + err); }
        }
        continue;
      }
      if (w[i][4] !== true) continue;
      const id = String(w[i][6] || ''); if (!/^[\w-]{10,80}$/.test(id)) continue;
      ups.push({id: id, t: String(w[i][2]).replace(/^'/, '').slice(0, 120), by: String(w[i][3]).replace(/^'/, '').replace(/\s*<.*$/, '').slice(0, 80), w: +w[i][7] || 0, h: +w[i][8] || 0});
    }
    out._ups = ups;
  }
  return json_(out);
}
function doPost(e) {
  let d = {};
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ok: false}); }
  const k = String(d.k || ''), n = String(d.n || '').replace(/[\r\n\t]/g, ' ').trim().slice(0, 80);
  const near = String(d.near || '').replace(/[\r\n\t]/g, ' ').slice(0, 200), cap = String(d.c || '').slice(0, 200);
  const by = String(d.by || '').replace(/[\r\n\t]/g, ' ').trim().slice(0, 80), em = String(d.em || '').trim().slice(0, 120);
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em) || by.length < 2) return json_({ok: false});
  if (d.act === 'visit') return visit_(d, by, em);
  if (d.act === 'upload') return upload_(d, by, em);
  if (d.act === 'uploaded') return uploaded_(d, by, em);
  if (!(/^k\d{1,3}_\d{1,5}_\d{1,5}_\d{1,5}_\d{1,5}$/.test(k) || /^u[\w-]{10,80}$/.test(k)) || n.length < 2) return json_({ok: false});
  if (d.act === 'remove') return removeRequest_(k, n, cap, by, em);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const s = sheet_();
    if (s.getLastRow() > 5000) return json_({ok: false});
    s.appendRow([new Date(), k, "'" + n, !APPROVE, near ? "'check: " + near : '', "'" + by + ' <' + em + '>']);
  } finally { lock.releaseLock(); }
  if (near) try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
      'Gallery tag to check: ' + n,
      by + ' (' + em + ') tagged "' + n + '" on the photo "' + cap + '" (' + k + ').\n' +
      'It looks close to: ' + near + '\n\n' +
      'If it is a misspelling, fix the name in the tags sheet (or delete the row):\n' + ss.getUrl());
  } catch (err) { console.error('mail failed: ' + err); }
  return json_({ok: true});
}

// Run once from the editor to grant the email permission.
function authorize() { MailApp.getRemainingDailyQuota(); }

// Someone asked to remove a name: log it in the "requests" tab and email the owner. Nothing is deleted.
function removeRequest_(k, n, cap, by, em) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const r = ss.getSheetByName('requests') || ss.insertSheet('requests');
    if (r.getLastRow() === 0) r.appendRow(['time', 'photo', 'name to remove', 'photo title', 'asked by', 'done']);
    if (r.getLastRow() > 1) r.getRange(2, 6, r.getLastRow() - 1, 1).insertCheckboxes();
    if (r.getLastRow() > 2000) return json_({ok: false});
    r.appendRow([new Date(), k, "'" + n, "'" + cap, "'" + by + ' <' + em + '>', false]);
    r.getRange(r.getLastRow(), 6).insertCheckboxes();
  } finally { lock.releaseLock(); }
  try {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
      'Gallery: please remove "' + n + '"?',
      by + ' (' + em + ') asked to remove "' + n + '" from the photo "' + cap + '" (' + k + ').\n\n' +
      'To remove it, tick "done" on this request in the "requests" tab:\n' + ss.getUrl());
  } catch (err) { console.error('mail failed: ' + err); }
  return json_({ok: true});
}

// Photo uploads from the gallery's own upload box. Visitors never see Drive.
// Only JPEG and PNG are accepted. Files go into the "Share your photos" drop folder.
// The folder ID is kept out of this public file: set it in the Apps Script editor
// (Project settings > Script properties > DROP_FOLDER). The folder itself is private.
const DROP_FOLDER = PropertiesService.getScriptProperties().getProperty('DROP_FOLDER') || '';
function upload_(d, by, em) {
  const type = String(d.type || ''), b64 = String(d.data || '');
  if (type !== 'image/jpeg' && type !== 'image/png') return json_({ok: false});
  if (!b64 || b64.length > 20000000 || !/^[A-Za-z0-9+\/=]+$/.test(b64.slice(0, 200))) return json_({ok: false});
  const bytes = Utilities.base64Decode(b64);
  const jpg = bytes.length > 3 && (bytes[0] & 255) === 0xFF && (bytes[1] & 255) === 0xD8;
  const png = bytes.length > 8 && (bytes[0] & 255) === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4E && bytes[3] === 0x47;
  if (!(type === 'image/jpeg' ? jpg : png)) return json_({ok: false});
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const u = ss.getSheetByName('uploads') || ss.insertSheet('uploads');
    if (u.getLastRow() === 0) { u.appendRow(['time', 'file', 'title', 'uploaded by', 'approved', 'link', 'id', 'w', 'h']); u.setFrozenRows(1); }
    if (u.getLastRow() > 5000) return json_({ok: false});
    const orig = String(d.name || 'photo').replace(/[^\w .()-]/g, '_').slice(0, 80);
    const who = by.replace(/[^\w .-]/g, '_').slice(0, 40);
    const stamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd-HHmmss');
    const fname = stamp + ' ' + who + ' ' + orig.replace(/\.[^.]*$/, '') + (type === 'image/png' ? '.png' : '.jpg');
    const f = DriveApp.getFolderById(DROP_FOLDER).createFile(Utilities.newBlob(bytes, type, fname));
    const title = String(d.title || '').replace(/[\r\n\t]/g, ' ').trim().slice(0, 120);
    f.setDescription((title ? title + '. ' : '') + 'Uploaded via the gallery by ' + by + ' <' + em + '>');
    try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (err) {}
    u.appendRow([new Date(), "'" + fname, "'" + title, "'" + by + ' <' + em + '>', false, f.getUrl(), f.getId(), Math.min(+d.w || 0, 9999), Math.min(+d.h || 0, 9999)]);
    u.getRange(u.getLastRow(), 5).insertCheckboxes(); u.getRange(u.getLastRow(), 10).insertCheckboxes();
  } finally { lock.releaseLock(); }
  return json_({ok: true});
}
// Run once from the editor to grant the Drive permission for uploads.
function authorizeDrive() { DriveApp.getFolderById(DROP_FOLDER).getName(); }

// One email per batch so the owner knows there are photos to approve.
function uploaded_(d, by, em) {
  const n = Math.max(0, Math.min(+d.n || 0, 500));
  if (!n) return json_({ok: true});
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
      'Gallery: ' + n + ' new photo' + (n === 1 ? '' : 's') + ' to approve',
      by + ' (' + em + ') uploaded ' + n + ' photo' + (n === 1 ? '' : 's') + ' to the gallery.\n\n' +
      'Open the "uploads" tab, look at each link, and tick "approved" to show it on the site in "Shared by guests". ' +
      'Tick "declined" to reject it: the photo goes to the Drive bin and never shows.\n' + ss.getUrl());
  } catch (err) { console.error('mail failed: ' + err); }
  return json_({ok: true});
}

// Log each entry through the gallery's name + email screen.
function visit_(d, by, em) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const v = ss.getSheetByName('visits') || ss.insertSheet('visits');
    if (v.getLastRow() === 0) { v.appendRow(['time', 'name', 'email', 'device']); v.setFrozenRows(1); }
    if (v.getLastRow() > 20000) return json_({ok: false});
    v.appendRow([new Date(), "'" + by, "'" + em, "'" + String(d.ua || '').replace(/[\r\n\t]/g, ' ').slice(0, 60)]);
  } finally { lock.releaseLock(); }
  return json_({ok: true});
}
