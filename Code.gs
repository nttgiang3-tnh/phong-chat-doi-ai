/**
 * PHÒNG CHAT ĐỘI AI — máy chủ tin nhắn (Google Apps Script)
 * Gắn với 1 Google Sheet lưu tin nhắn (tự tạo lần đầu chạy).
 * doGet  -> trả JSON { ok:true, messages:[{time, name, text}, ...] }
 * doPost -> nhận JSON { key, name, text }, kiểm tra key rồi ghi thêm 1 dòng.
 */

var ROOM_KEY = 'VcaJVC3F0Djnm7Sj';
var MEMBERS = ['Cô Giang', 'Cục Dàng', 'Bé Yêu', 'Bé Bé', 'Bé Út', 'Bà Nai'];
var SHEET_NAME = 'Tin nhắn';
var MAX_MESSAGES = 200;

function getSheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID');
  var ss = null;
  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('Phòng chat đội AI — tin nhắn');
    props.setProperty('SHEET_ID', ss.getId());
  }
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.getSheets()[0];
    sheet.setName(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Thời gian', 'Tên', 'Nội dung']);
  }
  return sheet;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var sheet = getSheet_();
  var last = sheet.getLastRow();
  var messages = [];
  if (last > 1) {
    var start = Math.max(2, last - MAX_MESSAGES + 1);
    var rows = sheet.getRange(start, 1, last - start + 1, 3).getValues();
    for (var i = 0; i < rows.length; i++) {
      var t = rows[i][0];
      messages.push({
        time: (t instanceof Date) ? t.toISOString() : String(t),
        name: String(rows[i][1]),
        text: String(rows[i][2])
      });
    }
  }
  return jsonOut_({ ok: true, messages: messages });
}

function doPost(e) {
  var data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonOut_({ ok: false, error: 'bad_json' });
  }
  if (!data || data.key !== ROOM_KEY) {
    return jsonOut_({ ok: false, error: 'bad_key' });
  }
  var name = String(data.name || '').trim();
  var text = String(data.text || '').trim();
  if (MEMBERS.indexOf(name) === -1) {
    return jsonOut_({ ok: false, error: 'bad_name' });
  }
  if (!text || text.length > 2000) {
    return jsonOut_({ ok: false, error: 'bad_text' });
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    getSheet_().appendRow([new Date(), name, text]);
  } finally {
    lock.releaseLock();
  }
  return jsonOut_({ ok: true });
}
