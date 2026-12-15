/**
 * JSON API for the externally hosted front end (GitHub Pages).
 * The page POSTs  {action, token?, ...args}  as text/plain (avoids CORS preflight)
 * and gets back   {ok: true, data}  or  {ok: false, error}.
 *
 * Login returns a signed token; every other action derives the user from it,
 * so the client can no longer act as someone else by sending a different name.
 */

var API_TOKEN_DAYS = 30;

function doPost(e) {
  var out;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!isLicensed_()) throw new Error('User not registered with 4 Byte Solutions. Contact: +9194610096522 for support');
    out = { ok: true, data: routeApi_(req) };
  } catch (err) {
    out = { ok: false, error: err && err.message ? err.message : String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function routeApi_(req) {
  switch (req.action) {
    case 'login': {
      var res = checkLogin(String(req.userId || '').trim(), String(req.password || ''));
      if (res.status === 'success') res.token = makeToken_(res.userName);
      return res;
    }
    case 'submitAttendance':
      return submitAttendance(userFromToken_(req.token), req.checkType, req.location, req.imageData);
    case 'submitLeaveApplication':
      return submitLeaveApplication(userFromToken_(req.token), req.fromDate, req.toDate, req.reason);
    case 'getLeaveBalance':
      return getLeaveBalance(userFromToken_(req.token));
    case 'getUserAttendanceData':
      return getUserAttendanceData(userFromToken_(req.token), req.month, req.year);
    default:
      throw new Error('Unknown action');
  }
}

// Same licence check as doGet, cached for 6 hours to keep requests fast
function isLicensed_() {
  var cache = CacheService.getScriptCache();
  if (cache.get('licensed') === '1') return true;
  var ls = SpreadsheetApp.openById("1Pv9tmSugGwznA_V6WFUNGkgktGdnp3XDe1cYLSb7OUs").getSheetByName("Lifetime");
  var ids = ls.getRange(2, 1, ls.getLastRow(), 1).getValues().map(function (r) { return r[0]; });
  var ok = ids.indexOf(ScriptApp.getScriptId()) !== -1;
  if (ok) cache.put('licensed', '1', 21600);
  return ok;
}

function apiSecret_() {
  var props = PropertiesService.getScriptProperties();
  var s = props.getProperty('API_SECRET');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('API_SECRET', s);
  }
  return s;
}

function sign_(text) {
  return Utilities.base64EncodeWebSafe(
    Utilities.computeHmacSha256Signature(text, apiSecret_(), Utilities.Charset.UTF_8));
}

function makeToken_(userName) {
  var payload = Utilities.base64EncodeWebSafe(JSON.stringify({
    u: userName,
    e: Date.now() + API_TOKEN_DAYS * 86400000
  }), Utilities.Charset.UTF_8);
  return payload + '.' + sign_(payload);
}

function userFromToken_(token) {
  var parts = String(token || '').split('.');
  if (parts.length !== 2 || sign_(parts[0]) !== parts[1]) throw new Error('SESSION_EXPIRED');
  var data = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString('UTF-8'));
  if (!data.u || Date.now() > data.e) throw new Error('SESSION_EXPIRED');
  return data.u;
}
