/**
 * 2027 새해 인사 서버 (Google Apps Script 웹 앱)
 *
 * 하는 일
 *  - 인사 저장: 번호(no), 시간, 이름, 메시지, 카드 키워드(f: 0~7), 카드 수치(v: 4개), 당첨 여부
 *  - 당첨 판정: 7번째, 17번째, 27번째 제출자 (최대 3명). 번호는 서버에서만 매겨요.
 *  - 목록: 최근 인사 100개를 최신순으로 돌려줘요.
 *
 * 설치 방법은 SETUP.md 를 보세요.
 */

var SHEET_NAME = 'messages';
var WIN_NUMBERS = [7, 17, 27];
var MAX_WINNERS = 3;
var LIST_LIMIT = 100;

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(SHEET_NAME);
  if (!s) {
    s = ss.insertSheet(SHEET_NAME);
    s.appendRow(['no', 'time', 'name', 'text', 'f', 'v', 'win']);
    s.setFrozenRows(1);
  }
  return s;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// 스프레드시트 수식으로 읽히지 않게 앞에 작은따옴표를 붙여요.
function safe_(t, max) {
  t = String(t == null ? '' : t).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, max);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

function unsafe_(t) {
  t = String(t == null ? '' : t);
  return t.charAt(0) === "'" && /^'[=+\-@]/.test(t) ? t.slice(1) : t;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) {
    return json_({ ok: false, error: 'busy' });
  }
  try {
    var p = JSON.parse(e.postData.contents);
    if (p.action !== 'submit') return json_({ ok: false, error: 'bad_action' });

    var name = safe_(p.name, 30);
    var text = safe_(p.text, 500);
    if (!name || !text) return json_({ ok: false, error: 'empty' });

    var f = parseInt(p.f, 10);
    if (!(f >= 0 && f <= 7)) f = Math.floor(Math.random() * 8);
    var v = (Array.isArray(p.v) && p.v.length === 4) ? p.v.map(function (x) {
      x = parseInt(x, 10);
      return x >= 0 && x <= 100 ? x : 62 + Math.floor(Math.random() * 38);
    }) : [0, 1, 2, 3].map(function () { return 62 + Math.floor(Math.random() * 38); });

    var props = PropertiesService.getScriptProperties();
    var no = (parseInt(props.getProperty('count'), 10) || 0) + 1;
    var wins = parseInt(props.getProperty('wins'), 10) || 0;
    var win = WIN_NUMBERS.indexOf(no) >= 0 && wins < MAX_WINNERS;

    sheet_().appendRow([no, new Date(), name, text, f, JSON.stringify(v), win ? 1 : 0]);
    props.setProperty('count', String(no));
    if (win) props.setProperty('wins', String(wins + 1));

    return json_({ ok: true, no: no, win: win });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  var action = e && e.parameter && e.parameter.action;
  if (action !== 'list') return json_({ ok: true });
  var s = sheet_();
  var last = s.getLastRow();
  if (last < 2) return json_({ ok: true, rows: [] });
  var n = Math.min(LIST_LIMIT, last - 1);
  var values = s.getRange(last - n + 1, 1, n, 7).getValues();
  var rows = values.reverse().map(function (r) {
    var v = null;
    try { v = JSON.parse(r[5]); } catch (err) { }
    return { no: r[0], name: unsafe_(r[2]), text: unsafe_(r[3]), f: r[4], v: v, win: r[6] === 1 || r[6] === '1' };
  });
  return json_({ ok: true, rows: rows });
}

// 테스트용: 번호와 당첨 횟수를 처음으로 되돌려요. (시트의 기록은 지우지 않아요)
function resetCounters() {
  var props = PropertiesService.getScriptProperties();
  props.deleteProperty('count');
  props.deleteProperty('wins');
}
