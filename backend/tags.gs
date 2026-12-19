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
  for (let i = 1; i < v.length; i++) {
    const k = String(v[i][1]), n = String(v[i][2]).replace(/^'/, '').trim();
    if (!k || !n) continue;
    if (APPROVE && v[i][3] !== true) continue;
    (out[k] = out[k] || []).push(n);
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
  if (!/^k\d{1,3}_\d{1,5}_\d{1,5}_\d{1,5}_\d{1,5}$/.test(k) || n.length < 2) return json_({ok: false});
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
    if (r.getLastRow() > 2000) return json_({ok: false});
    r.appendRow([new Date(), k, "'" + n, "'" + cap, "'" + by + ' <' + em + '>', false]);
  } finally { lock.releaseLock(); }
  try {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
      'Gallery: please remove "' + n + '"?',
      by + ' (' + em + ') asked to remove "' + n + '" from the photo "' + cap + '" (' + k + ').\n\n' +
      'To remove it, delete that name\'s row for this photo in the "tags" tab. Requests are logged in the "requests" tab:\n' + ss.getUrl());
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
