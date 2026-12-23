/**
 * Apps Script TRUNG TÂM – chỉ bạn giữ file này.
 * Deploy 1 lần: Web app → Execute as: Me → Who has access: Anyone
 *
 * Mỗi request phải có sheetId (ID Google Sheet của user).
 * User phải Share sheet cho đúng email Google chạy script này (Editor).
 */

function doGet(e)  { return handle(e); }
function doPost(e) { return handle(e); }

function handle(e) {
  var lock = LockService.getScriptLock();
  lock.tryLock(15000);
  try {
    var p = (e && e.parameter) ? e.parameter : {};
    var body = {};
    if (e && e.postData && e.postData.contents) {
      try { body = JSON.parse(e.postData.contents); } catch (err) {}
    }

    var action  = p.action  || body.action  || 'ping';
    var sheetId = p.sheetId || body.sheetId || '';

    // ping không cần sheetId – kiểm tra script còn sống
    if (action === 'ping') {
      return json_({
        ok: true,
        version: '2.0',
        owner: Session.getEffectiveUser().getEmail(),
        msg: 'OK – dán sheetId của bạn và Share sheet cho email owner ở trên'
      });
    }

    if (!sheetId) {
      return json_({ ok: false, error: 'Thiếu sheetId. Hãy dán link/ID Google Sheet của bạn.' });
    }
    sheetId = extractId_(sheetId);

    var ss;
    try {
      ss = SpreadsheetApp.openById(sheetId);
    } catch (err) {
      return json_({
        ok: false,
        error: 'Không mở được Sheet. Hãy Share sheet cho: ' +
               Session.getEffectiveUser().getEmail() +
               ' (quyền Editor), rồi thử lại.'
      });
    }

    if (action === 'info') {
      return json_({ ok: true, title: ss.getName(), id: sheetId });
    }

    if (action === 'getPlayers') {
      var sh = getOrCreate_(ss, 'Players');
      ensureHeader_(sh, ['Tên', 'Vị trí', 'Nhóm']);
      var data = sh.getDataRange().getValues().slice(1).filter(function(r){ return r[0]; });
      return json_({
        ok: true,
        players: data.map(function(r){
          return { n: String(r[0]), p: String(r[1] || 'Công'), t: Number(r[2]) > 1 ? 2 : 1 };
        })
      });
    }

    if (action === 'savePlayers') {
      var players = body.players || [];
      var sh = getOrCreate_(ss, 'Players');
      sh.clear();
      sh.getRange(1, 1, 1, 3).setValues([['Tên', 'Vị trí', 'Nhóm']]);
      if (players.length) {
        sh.getRange(2, 1, players.length + 1, 3).setValues(
          players.map(function(x){ return [x.n, x.p, x.t]; })
        );
      }
      return json_({ ok: true, count: players.length });
    }

    if (action === 'saveMatch') {
      var day = body.day, result = body.result || '', rows = body.rows || [];
      if (!day) return json_({ ok: false, error: 'Thiếu ngày' });
      var sh = getOrCreate_(ss, 'Matches');
      ensureHeader_(sh, ['Ngày', 'Tên', 'Vị trí', 'Nhóm', 'Đội', 'Kết quả', 'SavedAt']);
      var vals = sh.getDataRange().getValues();
      var existingResult = '';
      for (var i = 1; i < vals.length; i++) {
        if (String(vals[i][0]) === day && vals[i][5]) {
          existingResult = String(vals[i][5]);
          break;
        }
      }
      if (existingResult && result && existingResult !== result) {
        return json_({ ok: false, error: 'Ngày ' + day + ' đã chốt: ' + existingResult });
      }
      if (existingResult && !result) {
        return json_({ ok: false, error: 'Ngày ' + day + ' đã có kết quả, không ghi đè đội hình.' });
      }
      for (var i = vals.length - 1; i >= 1; i--) {
        if (String(vals[i][0]) === day) sh.deleteRow(i + 1);
      }
      if (!rows.length) return json_({ ok: false, error: 'Không có dữ liệu đội hình' });
      var now = new Date().toISOString();
      var out = rows.map(function(r){
        return [day, r[0], r[1], r[2], r[3], result || r[4] || '', now];
      });
      sh.getRange(sh.getLastRow() + 1, 1, sh.getLastRow() + out.length, 7).setValues(out);
      return json_({ ok: true, day: day, result: result, rows: out.length });
    }

    if (action === 'getMatch') {
      var day = p.day || body.day;
      var sh = getOrCreate_(ss, 'Matches');
      var vals = sh.getDataRange().getValues().slice(1);
      var rows = [], result = '';
      vals.forEach(function(r){
        if (String(r[0]) !== day) return;
        if (r[5]) result = String(r[5]);
        rows.push([String(r[1]), String(r[2]), r[3], String(r[4]), String(r[5] || '')]);
      });
      if (!rows.length) return json_({ ok: false, error: 'Chưa có đội hình ngày ' + day });
      return json_({ ok: true, day: day, result: result, rows: rows });
    }

    if (action === 'listMatches') {
      var sh = getOrCreate_(ss, 'Matches');
      var vals = sh.getDataRange().getValues().slice(1);
      var map = {};
      vals.forEach(function(r){
        var d = String(r[0]);
        if (!d) return;
        if (!map[d]) map[d] = { day: d, result: '', rows: [] };
        if (r[5]) map[d].result = String(r[5]);
        map[d].rows.push([String(r[1]), String(r[2]), r[3], String(r[4]), String(r[5] || '')]);
      });
      var list = Object.keys(map).sort().reverse().map(function(k){ return map[k]; });
      return json_({ ok: true, matches: list });
    }

    return json_({ ok: false, error: 'Unknown action: ' + action });
  } finally {
    lock.releaseLock();
  }
}

/** Lấy ID từ URL hoặc chuỗi ID thuần */
function extractId_(raw) {
  var s = String(raw || '').trim();
  var m = s.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (m) return m[1];
  m = s.match(/^[a-zA-Z0-9-_]{20,}$/);
  if (m) return m[0];
  return s;
}

function getOrCreate_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function ensureHeader_(sh, headers) {
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
