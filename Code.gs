// Only functions WITHOUT a trailing _ can be called from the web page,
// so every one of those checks the admin password.

function doGet(e) {
  var p = e.parameter;
  if (p.key !== undefined) return text_(checkKey_(p.key, p.hwid));
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Key panel')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function checkKey_(key, hwid) {
  if (!key || !/^[\w-]{4,128}$/.test(hwid || '')) return 'BAD_REQUEST';
  return locked_(function (sh) {
    var row = find_(sh, key);
    if (!row) return 'INVALID';
    var v = sh.getRange(row, 1, 1, 4).getValues()[0];
    if (v[3] === 'banned') return 'BANNED';
    if (v[2] && new Date() > new Date(v[2])) return 'EXPIRED';
    if (!v[1]) sh.getRange(row, 2).setValue(hwid);
    else if (String(v[1]) !== hwid) return 'WRONG_DEVICE';
    return 'OK';
  });
}

function listKeys(password) {
  auth_(password);
  return locked_(list_);
}

function createKeys(password, count, days) {
  auth_(password);
  count = Math.min(Math.max(parseInt(count, 10) || 1, 1), 50);
  days = Math.max(parseInt(days, 10) || 0, 0);
  return locked_(function (sh) {
    for (var i = 0; i < count; i++) {
      var expiry = days ? new Date(Date.now() + days * 86400000) : '';
      sh.appendRow([Utilities.getUuid(), '', expiry, 'active']);
    }
    return list_(sh);
  });
}

function changeKey(password, key, action) {
  auth_(password);
  return locked_(function (sh) {
    var row = find_(sh, key);
    if (row) {
      if (action === 'ban') sh.getRange(row, 4).setValue('banned');
      if (action === 'unban') sh.getRange(row, 4).setValue('active');
      if (action === 'reset') sh.getRange(row, 2).setValue('');
      if (action === 'delete') sh.deleteRow(row);
    }
    return list_(sh);
  });
}

function auth_(password) {
  var real = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!real || password !== real) {
    Utilities.sleep(1500); // slows down guessing
    throw new Error('Wrong password');
  }
}

function locked_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActive();
    var sh = ss.getSheetByName('Keys') || ss.insertSheet('Keys');
    var result = fn(sh);
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

function find_(sh, key) {
  var rows = sh.getDataRange().getValues();
  for (var i = 0; i < rows.length; i++) if (rows[i][0] === key) return i + 1;
  return 0;
}

function list_(sh) {
  return sh.getDataRange().getValues()
    .filter(function (r) { return r[0]; })
    .map(function (r) {
      return {
        key: String(r[0]),
        hwid: String(r[1] || ''),
        expiry: r[2] ? new Date(r[2]).toISOString().slice(0, 10) : '',
        banned: r[3] === 'banned'
      };
    });
}

// API for the panel hosted on GitHub Pages
function doPost(e) {
  var out;
  try {
    var b = JSON.parse(e.postData.contents);
    var actions = { listKeys: listKeys, createKeys: createKeys, changeKey: changeKey };
    if (!actions.hasOwnProperty(b.name)) throw new Error('Unknown action');
    out = { keys: actions[b.name].apply(null, b.args) };
  } catch (err) {
    out = { error: err.message };
  }
  return text_(JSON.stringify(out));
}

function text_(t) {
  return ContentService.createTextOutput(t);
}
