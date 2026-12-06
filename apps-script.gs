// Dragon Community backend. Paste this whole file into Google Apps Script.
// It saves giveaway entries in a sheet tab called "Entries"
// and reads winners from a sheet tab called "Winners".

function sheet(name) {
  var ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var action = e.parameter.action;
  if (action === 'counts') {
    var rows = sheet('Entries').getDataRange().getValues().slice(1), counts = {};
    rows.forEach(function (r) { if (r[1]) counts[r[1]] = (counts[r[1]] || 0) + 1; });
    return out({ counts: counts });
  }
  if (action === 'winners') {
    var w = sheet('Winners').getDataRange().getValues().slice(1)
      .filter(function (r) { return r[0]; })
      .map(function (r) {
        var when = r[4] instanceof Date ? Utilities.formatDate(r[4], 'UTC', 'MMM d, yyyy') : r[4];
        return [r[0], r[1], r[2], r[3], when];
      });
    return out({ winners: w });
  }
  return out({ ok: true });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = JSON.parse(e.postData.contents);
    var s = sheet('Entries');
    if (s.getLastRow() === 0) s.appendRow(['Time', 'Giveaway', 'Roblox username']);
    var user = String(d.username || '').trim(), g = String(d.giveaway || '').trim();
    if (!/^[A-Za-z0-9_]{3,20}$/.test(user) || !g) return out({ ok: false, error: 'invalid' });

    var rows = s.getDataRange().getValues(), i;
    for (i = 1; i < rows.length; i++) {
      if (rows[i][1] === g && String(rows[i][2]).toLowerCase() === user.toLowerCase()) break;
    }
    var found = i < rows.length;

    if (d.action === 'enter') {
      if (found) return out({ ok: false, error: 'already' });
      s.appendRow([new Date(), g, user]);
    } else if (d.action === 'leave') {
      if (found) s.deleteRow(i + 1);
    } else {
      return out({ ok: false, error: 'invalid' });
    }
    var count = s.getDataRange().getValues().slice(1)
      .filter(function (r) { return r[1] === g; }).length;
    return out({ ok: true, count: count });
  } finally {
    lock.releaseLock();
  }
}
