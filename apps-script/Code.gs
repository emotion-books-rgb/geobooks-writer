/**
 * 지오북스 출판관리 - 구글시트 연동 (Google Apps Script)
 *
 * 설치 순서
 * 1) 시트에서 [확장 프로그램] > [Apps Script] 를 열고 이 코드를 전부 붙여 넣은 뒤 저장
 * 2) 왼쪽 [프로젝트 설정(톱니바퀴)] > [스크립트 속성] 에 두 개 추가
 *      ADMIN_ID = 관리자 아이디
 *      ADMIN_PW = 관리자 비밀번호
 * 3) [배포] > [새 배포] > 유형 [웹 앱]
 *      다음 사용자로 실행: 나
 *      액세스 권한이 있는 사용자: 모든 사용자
 *    배포 후 나오는 "웹 앱 URL"을 복사해서 전달
 *
 * 아이디/비밀번호는 이 스크립트 속성에만 저장되며 공개 저장소에는 올라가지 않습니다.
 * 맞는 아이디/비밀번호로 로그인한 경우에만 시트 데이터를 내려줍니다.
 */

var SHEETS = {
  authors: {
    name: '저자',
    cols: [['저자ID', 'id'], ['이름', 'name'], ['필명', 'pen'], ['이메일', 'email'], ['전화번호', 'phone'],
           ['장르', 'genre'], ['상태', 'status'], ['계약일', 'contractDate'], ['인세율', 'royalty'], ['메모', 'memo']]
  },
  books: {
    name: '도서',
    cols: [['도서ID', 'id'], ['도서명', 'title'], ['저자ID', 'authorIds'], ['편집담당자', 'editor'],
           ['진행단계', 'stage'], ['진행률', 'progress'], ['출간일', 'pubDate'], ['메모', 'memo']]
  },
  meetings: {
    name: '일정',
    cols: [['일정ID', 'id'], ['제목', 'title'], ['날짜', 'date'], ['시간', 'time'], ['담당', 'owner'],
           ['종류', 'type'], ['저자ID', 'authorId'], ['장소링크', 'location'], ['메모', 'memo']]
  }
};
var OWNER = { kim: '김', shin: '신' };
var TYPE = { meeting: '미팅', call: '통화', deadline: '마감', other: '기타' };
var DATE_FIELDS = { contractDate: 1, pubDate: 1, date: 1 };
var NUMBER_FIELDS = { progress: 1, royalty: 1 };
var TOKEN_SECONDS = 21600; // 6시간

function doGet() {
  return ContentService.createTextOutput('geobooks api ok');
}

function doPost(e) {
  var out;
  try {
    out = handle(JSON.parse(e.postData.contents));
  } catch (err) {
    out = { ok: false, error: 'server' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function handle(req) {
  var cache = CacheService.getScriptCache();

  if (req.action === 'login') {
    if (cache.get('locked')) return { ok: false, error: 'locked' };
    var props = PropertiesService.getScriptProperties();
    var id = props.getProperty('ADMIN_ID');
    var pw = props.getProperty('ADMIN_PW');
    if (!id || !pw) return { ok: false, error: 'not_configured' };
    if (safeEq(req.id, id) && safeEq(req.pw, pw)) {
      var token = Utilities.getUuid() + Utilities.getUuid();
      cache.put('t_' + token, '1', TOKEN_SECONDS);
      cache.remove('fails');
      return { ok: true, token: token, data: readAll() };
    }
    var fails = Number(cache.get('fails') || 0) + 1;
    if (fails >= 5) { cache.put('locked', '1', 600); cache.remove('fails'); }
    else cache.put('fails', String(fails), 600);
    Utilities.sleep(1000);
    return { ok: false, error: 'bad_login' };
  }

  if (!req.token || !cache.get('t_' + req.token)) return { ok: false, error: 'auth' };

  if (req.action === 'load') return { ok: true, data: readAll() };
  if (req.action === 'save') { writeAll(req.data || {}); return { ok: true }; }
  if (req.action === 'logout') { cache.remove('t_' + req.token); return { ok: true }; }
  return { ok: false, error: 'bad_request' };
}

function safeEq(a, b) {
  a = String(a == null ? '' : a); b = String(b == null ? '' : b);
  if (a.length !== b.length) return false;
  var r = 0;
  for (var i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return r === 0;
}

function invert(o) { var r = {}; Object.keys(o).forEach(function (k) { r[o[k]] = k; }); return r; }

function readAll() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone();
  var ownerInv = invert(OWNER), typeInv = invert(TYPE);
  var out = {};
  Object.keys(SHEETS).forEach(function (key) {
    var def = SHEETS[key];
    var sh = ss.getSheetByName(def.name);
    out[key] = [];
    if (!sh || sh.getLastRow() < 2 || sh.getLastColumn() < 1) return;
    var vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
    var head = vals[0].map(function (h) { return String(h).trim(); });
    var idx = {};
    def.cols.forEach(function (c) { idx[c[1]] = head.indexOf(c[0]); });
    for (var r = 1; r < vals.length; r++) {
      var row = vals[r];
      if (!row.some(function (v) { return v !== '' && v !== null; })) continue;
      var o = {};
      def.cols.forEach(function (c) {
        var i = idx[c[1]];
        o[c[1]] = i >= 0 ? cellOut(row[i], c[1], tz) : '';
      });
      if (!o.id) o.id = Utilities.getUuid().slice(0, 8); // 시트에서 직접 추가한 행은 ID 자동 부여
      if (key === 'books') {
        o.authorIds = String(o.authorIds || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean);
        o.authorId = o.authorIds[0] || '';
        o.progress = Number(o.progress) || 0;
      }
      if (key === 'meetings') {
        o.owner = ownerInv[o.owner] || '';
        o.type = typeInv[o.type] || 'meeting';
      }
      out[key].push(o);
    }
  });
  return out;
}

function cellOut(v, field, tz) {
  if (v === '' || v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, tz, field === 'time' ? 'HH:mm' : 'yyyy-MM-dd');
  }
  return String(v).trim();
}

function cellIn(key, field, o) {
  if (key === 'books' && field === 'authorIds') {
    var ids = (o.authorIds && o.authorIds.length) ? o.authorIds : (o.authorId ? [o.authorId] : []);
    return ids.join(',');
  }
  if (key === 'meetings' && field === 'owner') return OWNER[o.owner] || '';
  if (key === 'meetings' && field === 'type') return TYPE[o.type] || '기타';
  var v = o[field];
  if (v === null || v === undefined || v === '') return '';
  if (NUMBER_FIELDS[field]) { var n = Number(v); return isNaN(n) ? String(v) : n; }
  return String(v);
}

function writeAll(data) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    Object.keys(SHEETS).forEach(function (key) {
      if (!Array.isArray(data[key])) return; // 보내지 않은 탭은 건드리지 않음
      var def = SHEETS[key];
      var sh = ss.getSheetByName(def.name) || ss.insertSheet(def.name);
      var n = def.cols.length;
      var rows = data[key].map(function (o) {
        return def.cols.map(function (c) { return cellIn(key, c[1], o); });
      });
      sh.getRange(1, 1, 1, n).setValues([def.cols.map(function (c) { return c[0]; })]);
      var last = sh.getLastRow();
      if (last >= 2) sh.getRange(2, 1, last - 1, n).clearContent();
      if (rows.length) {
        // 날짜/전화번호 등이 자동 변환되지 않도록 숫자 열 외에는 일반 텍스트로 저장
        var fmt = def.cols.map(function (c) { return NUMBER_FIELDS[c[1]] ? 'General' : '@'; });
        sh.getRange(2, 1, rows.length, n).setNumberFormats(rows.map(function () { return fmt; }));
        sh.getRange(2, 1, rows.length, n).setValues(rows);
      }
    });
  } finally {
    lock.releaseLock();
  }
}
