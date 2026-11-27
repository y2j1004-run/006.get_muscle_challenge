/**
 * TCRC 불스스 & 코어 챌린지 - Google Apps Script 백엔드
 * 데이터는 구글 시트의 'participants', 'logs' 탭에 저장됩니다.
 *  - 시트에서 연 스크립트(확장 프로그램 → Apps Script): 그 시트에 저장
 *  - script.google.com 에서 만든 단독 스크립트: 첫 사용 때 내 드라이브에
 *    'TCRC 득근 챌린지 기록' 시트를 자동으로 만들어 저장
 * 배포 방법은 저장소의 apps-script/README.md 를 참고하세요.
 */

// ===== 챌린지 설정 (필요하면 여기만 바꾸세요) =====
var CONFIG = {
  title: 'TCRC 불스스 & 코어 챌린지',
  startDate: '2026-11-30', // 1주차 시작일 (월요일 권장)
  weeks: 10,
  perWeek: 2,
};
CONFIG.totalGoal = CONFIG.weeks * CONFIG.perWeek;

var SHEETS = {
  participants: ['id', 'name', 'goals', 'days', 'createdAt', 'salt', 'pinHash'],
  logs: ['id', 'participantId', 'date', 'results', 'note', 'createdAt', 'cheers'],
};
var JSON_COLS = { goals: 1, days: 1, results: 1, cheers: 1 };

function doGet() {
  // AllInOne.gs(한 파일 버전)는 화면 HTML이 PAGE_HTML 변수에 들어 있음
  var out = typeof PAGE_HTML !== 'undefined'
    ? HtmlService.createHtmlOutput(PAGE_HTML)
    : HtmlService.createHtmlOutputFromFile('Index');
  return out
    .setTitle(CONFIG.title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ===== 시트 저장소 =====
var ss_cache_ = null;
function ss_() {
  if (ss_cache_) return ss_cache_;
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return (ss_cache_ = active);
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID');
  if (!id) {
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      id = props.getProperty('SHEET_ID');
      if (!id) {
        id = SpreadsheetApp.create('TCRC 득근 챌린지 기록').getId();
        props.setProperty('SHEET_ID', id);
      }
    } finally {
      lock.releaseLock();
    }
  }
  return (ss_cache_ = SpreadsheetApp.openById(id));
}
// 기록 시트 주소 확인용: 편집기에서 이 함수를 실행하면 로그에 주소가 나와요
function showSheetUrl() {
  Logger.log(ss_().getUrl());
}
function sheet_(name) {
  var ss = ss_();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:Z').setNumberFormat('@'); // 날짜 문자열이 자동 변환되지 않도록 텍스트 서식
  }
  return sh;
}
function cellToValue_(col, v) {
  if (v instanceof Date) v = Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  if (JSON_COLS[col]) {
    try { return v === '' ? [] : JSON.parse(v); } catch (e) { return []; }
  }
  return String(v);
}
function readAll_(name) {
  var sh = sheet_(name);
  var cols = SHEETS[name];
  var n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 1, n, cols.length).getValues().map(function (row, i) {
    var o = { _row: i + 2 };
    cols.forEach(function (c, j) { o[c] = cellToValue_(c, row[j]); });
    return o;
  }).filter(function (o) { return o.id; });
}
function toRow_(name, o) {
  return SHEETS[name].map(function (c) {
    var v = o[c];
    return JSON_COLS[c] ? JSON.stringify(v || []) : (v == null ? '' : String(v));
  });
}
function append_(name, o) {
  var sh = sheet_(name);
  var row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, SHEETS[name].length).setNumberFormat('@').setValues([toRow_(name, o)]);
}
function write_(name, o) {
  sheet_(name).getRange(o._row, 1, 1, SHEETS[name].length).setValues([toRow_(name, o)]);
}

// ===== 유틸 =====
function newId_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 16); }
function hashPin_(pin, salt) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pin, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}
function str_(v, max) { return typeof v === 'string' ? v.trim().slice(0, max) : ''; }
function isDate_(v) { return typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v); }
function checkPin_(p, pin) { return !!p && typeof pin === 'string' && hashPin_(pin, p.salt) === p.pinHash; }
function publicP_(p) { return { id: p.id, name: p.name, goals: p.goals, days: p.days, createdAt: p.createdAt }; }
function publicLog_(l) {
  return { id: l.id, participantId: l.participantId, date: l.date, results: l.results, note: l.note, createdAt: l.createdAt, cheers: l.cheers };
}
function cleanGoals_(goals) {
  if (!Array.isArray(goals)) return [];
  return goals.map(function (g) { return { name: str_(g && g.name, 40), target: str_(g && g.target, 120) }; })
    .filter(function (g) { return g.name; }).slice(0, 12);
}
function cleanDays_(days) {
  if (!Array.isArray(days)) return [];
  var out = [];
  days.forEach(function (d) { d = Number(d); if (d >= 0 && d <= 6 && d % 1 === 0 && out.indexOf(d) < 0) out.push(d); });
  return out.sort();
}
function cleanResults_(results) {
  if (!Array.isArray(results)) return [];
  return results.map(function (r) { return { name: str_(r && r.name, 40), target: str_(r && r.target, 120), achieved: !!(r && r.achieved) }; })
    .filter(function (r) { return r.name; }).slice(0, 20);
}
function find_(list, id) { for (var i = 0; i < list.length; i++) if (list[i].id === id) return list[i]; return null; }
function ok_(data, status) { return { status: status || 200, data: data }; }
function err_(status, msg) { return { status: status, data: { error: msg } }; }

// ===== API (프런트엔드에서 google.script.run.api(method, path, body) 로 호출) =====
function api(method, path, body) {
  body = body || {};
  var parts = String(path).split('/').filter(String);

  if (method === 'GET' && parts[0] === 'state') {
    return ok_({
      config: CONFIG,
      participants: readAll_('participants').map(publicP_),
      logs: readAll_('logs').map(publicLog_),
    });
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return mutate_(method, parts, body);
  } finally {
    lock.releaseLock();
  }
}

function mutate_(method, parts, body) {
  var participants = readAll_('participants');

  if (method === 'POST' && parts[0] === 'participants' && !parts[1]) {
    var name = str_(body.name, 20), pin = str_(body.pin, 20);
    if (!name) return err_(400, '이름을 입력해 주세요.');
    if (!/^\d{4}$/.test(pin)) return err_(400, 'PIN은 숫자 4자리로 입력해 주세요.');
    if (participants.some(function (p) { return p.name === name; })) return err_(409, '이미 등록된 이름이에요. 다른 이름(예: 이름+숫자)을 써 주세요.');
    var salt = newId_();
    var p = { id: newId_(), name: name, goals: cleanGoals_(body.goals), days: cleanDays_(body.days), createdAt: new Date().toISOString(), salt: salt, pinHash: hashPin_(pin, salt) };
    append_('participants', p);
    return ok_(publicP_(p), 201);
  }

  if (method === 'POST' && parts[0] === 'participants' && parts[2] === 'verify') {
    if (!checkPin_(find_(participants, parts[1]), body.pin)) return err_(403, 'PIN이 맞지 않아요.');
    return ok_({ ok: true });
  }

  if (method === 'PUT' && parts[0] === 'participants' && parts[1]) {
    var pp = find_(participants, parts[1]);
    if (!checkPin_(pp, body.pin)) return err_(403, 'PIN이 맞지 않아요.');
    pp.goals = cleanGoals_(body.goals);
    pp.days = cleanDays_(body.days);
    write_('participants', pp);
    return ok_(publicP_(pp));
  }

  if (method === 'POST' && parts[0] === 'logs' && !parts[1]) {
    var owner = find_(participants, body.participantId);
    if (!checkPin_(owner, body.pin)) return err_(403, 'PIN이 맞지 않아요.');
    if (!isDate_(body.date)) return err_(400, '날짜를 확인해 주세요.');
    var results = cleanResults_(body.results), note = str_(body.note, 500);
    if (!results.some(function (r) { return r.achieved; }) && !note) return err_(400, '달성한 운동을 체크하거나 메모를 남겨 주세요.');
    var log = { id: newId_(), participantId: owner.id, date: body.date, results: results, note: note, createdAt: new Date().toISOString(), cheers: [] };
    append_('logs', log);
    return ok_(log, 201);
  }

  var logs = readAll_('logs');

  if (method === 'DELETE' && parts[0] === 'logs' && parts[1]) {
    var l = find_(logs, parts[1]);
    if (!l) return err_(404, '기록을 찾을 수 없어요.');
    if (!checkPin_(find_(participants, l.participantId), body.pin)) return err_(403, 'PIN이 맞지 않아요.');
    sheet_('logs').deleteRow(l._row);
    return ok_({ ok: true });
  }

  if (method === 'POST' && parts[0] === 'logs' && parts[2] === 'cheer') {
    var c = find_(logs, parts[1]);
    if (!c) return err_(404, '기록을 찾을 수 없어요.');
    var who = str_(body.name, 20) || '익명';
    var i = c.cheers.indexOf(who);
    if (i >= 0) c.cheers.splice(i, 1); else c.cheers.push(who);
    write_('logs', c);
    return ok_(publicLog_(c));
  }

  return err_(404, 'Not found');
}
