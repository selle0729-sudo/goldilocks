// 골디락스 사건 수사대 - 결과 모으기 (Google Apps Script)
// 처음 실행 시 내 구글 드라이브에 "골디락스 사건 수사대 결과" 시트가 자동으로 만들어져요.

function sheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SID');
  var ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('골디락스 사건 수사대 결과');
    props.setProperty('SID', ss.getId());
    ss.getSheets()[0].appendRow(['제출시각', '반', '수사관', '결과', '남은초(음수=초과)', '오답', '보너스', '별점', '증거', '완료시각(ms)', 'id']);
  }
  return ss.getSheets()[0];
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = JSON.parse(e.postData.contents);
    var sh = sheet_();
    var last = sh.getLastRow();
    var ids = last > 1 ? sh.getRange(2, 11, last - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    if (ids.indexOf(String(d.id)) < 0) {
      sh.appendRow([new Date(), String(d.c).slice(0, 30), (d.n || []).join(', ').slice(0, 60), d.r >= 0 ? '시간 내' : '초과',
        Number(d.r) || 0, Number(d.w) || 0, Number(d.b) || 0, Number(d.st) || 1, Number(d.e) || 0, Number(d.f) || Date.now(), String(d.id).slice(0, 80)]);
    }
    return ContentService.createTextOutput('{"ok":true}').setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  var v = sheet_().getDataRange().getValues();
  v.shift();
  var rows = v.map(function (r) {
    return { c: r[1], n: String(r[2]).split(', '), r: r[4], w: r[5], b: r[6], st: r[7], e: r[8], f: r[9], id: r[10] };
  });
  return ContentService.createTextOutput(JSON.stringify({ ok: true, rows: rows })).setMimeType(ContentService.MimeType.JSON);
}

// 편집기에서 이 함수를 한 번 실행하면 권한 승인 + 시트 생성이 돼요.
function setup() { sheet_(); }
