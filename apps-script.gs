var HEAD = ['ID', 'الطرف', 'التاريخ', 'البيان', 'مدين', 'دائن', 'محذوف'];

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('Entries') || ss.insertSheet('Entries');
  if (sh.getRange(1, 1).getValue() !== 'ID') {
    sh.getRange(1, 1, 1, 7).setValues([HEAD]);
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange('C:C').setNumberFormat('@');
  }
  return sh;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  var sh = sheet_(), n = sh.getLastRow() - 1, list = [];
  if (n > 0) {
    sh.getRange(2, 1, n, 7).getValues().forEach(function (r) {
      if (r[6] === true || r[6] === 'TRUE' || r[6] === 1) return;
      list.push({ id: String(r[0]), party: r[1], date: String(r[2]), text: r[3], debit: Number(r[4]) || 0, credit: Number(r[5]) || 0 });
    });
  }
  return out_({ ok: true, entries: list });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents);
    var sh = sheet_(), n = sh.getLastRow() - 1;
    var ids = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    var i = ids.indexOf(String(d.id || (d.e && d.e.id)));
    if (d.a === 'del') {
      if (i >= 0) sh.getRange(i + 2, 7).setValue(true); // حذف ناعم، الصف يفضل في الشيت
    } else if (d.a === 'up') {
      var x = d.e, row = [String(x.id), x.party, x.date, x.text, x.debit, x.credit, false];
      if (i >= 0) sh.getRange(i + 2, 1, 1, 7).setValues([row]);
      else sh.appendRow(row);
    }
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false });
  } finally {
    lock.releaseLock();
  }
}

function backupDaily() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var file = DriveApp.getFileById(ss.getId());
  var it = DriveApp.getFoldersByName('Mohamed Abbas Backup');
  var folder = it.hasNext() ? it.next() : DriveApp.createFolder('Mohamed Abbas Backup');
  var name = 'Backup-' + Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd-HHmm');
  file.makeCopy(name, folder);
  var files = [], fi = folder.getFiles();
  while (fi.hasNext()) files.push(fi.next());
  files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  files.slice(30).forEach(function (f) { f.setTrashed(true); });
  var log = ss.getSheetByName('BackupLog') || ss.insertSheet('BackupLog');
  log.appendRow([new Date(), name, files.length > 30 ? 30 : files.length]);
}

// شغّل الدالة دي مرة واحدة بس: بتعمل النسخة اليومية لوحدها وبتاخد نسخة فورًا
function setupBackup() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'backupDaily') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('backupDaily').timeBased().everyDays(1).atHour(3).create();
  backupDaily();
}
