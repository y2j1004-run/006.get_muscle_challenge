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

// ===== 화면 (자동 생성: npm run build:gas) =====
var PAGE_HTML = "<!doctype html>\n<html lang=\"ko\">\n<head>\n  <meta charset=\"utf-8\" />\n  <title>TCRC 불스스 &amp; 코어 챌린지</title><text y='.9em' font-size='90'>💪</text></svg>\" />\n  <style>\n:root {\n  --bg: #fff8f2;\n  --card: #ffffff;\n  --text: #2a1d14;\n  --muted: #8a7566;\n  --line: #f0e2d6;\n  --accent: #ff5a1f;\n  --accent-2: #ffb020;\n  --accent-soft: #ffe7da;\n  --ok: #17a35a;\n  --danger: #d9363e;\n  --shadow: 0 2px 10px rgba(80, 40, 10, 0.07);\n}\n@media (prefers-color-scheme: dark) {\n  :root {\n    --bg: #17110d;\n    --card: #221913;\n    --text: #f6ebe2;\n    --muted: #b09a8a;\n    --line: #3a2b20;\n    --accent: #ff6d35;\n    --accent-2: #ffb84a;\n    --accent-soft: #3b2216;\n    --shadow: none;\n  }\n}\n* { box-sizing: border-box; }\nbody {\n  margin: 0;\n  font-family: -apple-system, BlinkMacSystemFont, \"Apple SD Gothic Neo\", \"Pretendard\", \"Noto Sans KR\", \"Malgun Gothic\", sans-serif;\n  background: var(--bg);\n  color: var(--text);\n  line-height: 1.5;\n  -webkit-text-size-adjust: 100%;\n}\n.wrap { max-width: 760px; margin: 0 auto; padding: 0 16px; }\n\n.hero {\n  background: linear-gradient(135deg, var(--accent), var(--accent-2));\n  color: #fff;\n  padding: 28px 0 22px;\n}\n.hero h1 { margin: 4px 0 2px; font-size: 1.6rem; letter-spacing: -0.02em; }\n.hero .eyebrow { margin: 0; font-size: .9rem; opacity: .95; }\n.hero .sub { margin: 0; opacity: .95; }\n.meta { margin-top: 14px; display: flex; flex-wrap: wrap; gap: 8px; }\n.chip { background: rgba(255,255,255,.22); border-radius: 999px; padding: 4px 12px; font-size: .85rem; font-weight: 600; }\n\n.tabs { display: flex; gap: 6px; margin-top: -1px; padding-top: 14px; padding-bottom: 10px; position: sticky; top: 0; background: var(--bg); z-index: 5; overflow-x: auto; }\n.tab { flex: 1; min-width: 74px; border: 1px solid var(--line); background: var(--card); color: var(--text); padding: 10px 4px; border-radius: 12px; font-size: .88rem; font-weight: 600; cursor: pointer; white-space: nowrap; }\n.tab.active { background: var(--accent); border-color: var(--accent); color: #fff; }\n\n.panel { display: none; padding-bottom: 24px; }\n.panel.active { display: block; }\n\n.card { background: var(--card); border: 1px solid var(--line); border-radius: 16px; padding: 16px; margin-bottom: 12px; box-shadow: var(--shadow); }\n.card h2, .card h3 { margin: 0 0 8px; }\n.muted { color: var(--muted); font-size: .9rem; }\n.row { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }\n.spacer { flex: 1; }\n\n.summary { display: grid; grid-template-columns: repeat(3, 1fr); gap: 8px; margin-bottom: 12px; }\n.stat { background: var(--card); border: 1px solid var(--line); border-radius: 14px; padding: 12px; text-align: center; }\n.stat b { display: block; font-size: 1.4rem; color: var(--accent); }\n.stat span { font-size: .8rem; color: var(--muted); }\n\n.person .top { display: flex; align-items: baseline; gap: 8px; }\n.person .name { font-weight: 800; font-size: 1.1rem; }\n.rank { font-size: 1.2rem; width: 1.8em; }\n.count { margin-left: auto; font-weight: 800; color: var(--accent); }\n.bar { height: 10px; background: var(--accent-soft); border-radius: 999px; overflow: hidden; margin: 8px 0; }\n.bar > i { display: block; height: 100%; background: linear-gradient(90deg, var(--accent), var(--accent-2)); border-radius: 999px; }\n.weeks { display: grid; grid-template-columns: repeat(10, 1fr); gap: 4px; margin-top: 6px; }\n.week { text-align: center; font-size: .7rem; color: var(--muted); }\n.week .dots { display: flex; justify-content: center; gap: 2px; margin-bottom: 2px; }\n.dot { width: 10px; height: 10px; border-radius: 50%; background: var(--line); }\n.dot.on { background: var(--accent); }\n.week.current { color: var(--accent); font-weight: 800; }\n.badge { display: inline-block; font-size: .75rem; padding: 2px 8px; border-radius: 999px; background: var(--accent-soft); color: var(--accent); font-weight: 700; }\n.badge.ok { background: rgba(23,163,90,.15); color: var(--ok); }\n.goals-mini { margin: 8px 0 0; padding-left: 18px; font-size: .85rem; color: var(--muted); }\n\nlabel { font-weight: 600; font-size: .9rem; }\ninput[type=text], input[type=password], input[type=date], input[type=tel], select, textarea {\n  width: 100%; padding: 11px 12px; border-radius: 10px; border: 1px solid var(--line);\n  background: var(--bg); color: var(--text); font-size: 1rem; font-family: inherit;\n}\ntextarea { min-height: 80px; resize: vertical; }\n.field { margin-bottom: 12px; }\n.field > label { display: block; margin-bottom: 4px; }\n.filter select { width: auto; flex: 1; }\n\n.btn { border: 0; border-radius: 12px; padding: 12px 16px; font-size: 1rem; font-weight: 700; cursor: pointer; background: var(--accent); color: #fff; font-family: inherit; }\n.btn.block { width: 100%; }\n.btn.ghost { background: transparent; color: var(--text); border: 1px solid var(--line); }\n.btn.small { padding: 6px 10px; font-size: .85rem; border-radius: 9px; }\n.btn.danger { background: transparent; color: var(--danger); border: 1px solid var(--line); }\n.btn:disabled { opacity: .5; cursor: default; }\n\n.check { display: flex; gap: 10px; align-items: flex-start; padding: 12px; border: 1px solid var(--line); border-radius: 12px; margin-bottom: 8px; cursor: pointer; background: var(--bg); }\n.check input { width: 20px; height: 20px; margin-top: 2px; accent-color: var(--accent); flex: none; }\n.check b { display: block; }\n.check:has(input:checked) { border-color: var(--accent); background: var(--accent-soft); }\n\n.goal-row { display: grid; grid-template-columns: 1fr 1.6fr auto; gap: 6px; margin-bottom: 6px; }\n@media (max-width: 520px) {\n  .goal-row { grid-template-columns: 1fr auto; }\n  .goal-row .g-target { grid-column: 1 / 2; grid-row: 2; }\n  .goal-row { padding-bottom: 8px; border-bottom: 1px dashed var(--line); }\n}\n\n.log-item .head { display: flex; gap: 8px; align-items: baseline; }\n.log-item .who { font-weight: 800; }\n.log-item ul { margin: 8px 0; padding-left: 0; list-style: none; display: flex; flex-wrap: wrap; gap: 6px; }\n.log-item li { background: var(--accent-soft); color: var(--accent); border-radius: 999px; padding: 3px 10px; font-size: .85rem; font-weight: 600; }\n.log-item .note { white-space: pre-wrap; margin: 6px 0; }\n.cheer.on { background: var(--accent-soft); border-color: var(--accent); }\n\n.empty { text-align: center; color: var(--muted); padding: 32px 0; }\n\n.rules { margin-bottom: 40px; background: var(--card); border: 1px solid var(--line); border-radius: 16px; padding: 12px 16px; max-width: 728px; }\n.rules summary { font-weight: 700; cursor: pointer; }\n.rules ul { padding-left: 18px; }\n\n.toast { position: fixed; left: 50%; bottom: 24px; transform: translateX(-50%); background: var(--text); color: var(--bg); padding: 10px 18px; border-radius: 999px; font-weight: 600; z-index: 20; max-width: calc(100% - 32px); text-align: center; }\n\n/* 요일표 */\n.table-wrap { overflow-x: auto; margin-top: 10px; }\n.wtable { width: 100%; border-collapse: separate; border-spacing: 3px; text-align: center; font-size: .95rem; }\n.wtable th { font-size: .8rem; color: var(--muted); font-weight: 600; line-height: 1.2; }\n.wtable th.today { color: var(--accent); font-weight: 800; }\n.wtable th.who { text-align: left; color: var(--text); font-weight: 700; white-space: nowrap; padding-right: 4px; font-size: .9rem; }\n.wtable td { height: 36px; min-width: 32px; border-radius: 8px; background: var(--bg); border: 1px solid var(--line); }\n.wtable td.planned, .planned-key { border: 2px dashed var(--accent); }\n.wtable td.missed { background: rgba(217,54,62,.08); }\n.planned-key { display: inline-block; width: 14px; height: 14px; border-radius: 4px; vertical-align: -2px; }\n.legend { margin: 8px 0 0; font-size: .8rem; }\n\n/* 요일 선택 */\n.days { display: flex; gap: 6px; flex-wrap: wrap; }\n.day input { position: absolute; opacity: 0; pointer-events: none; }\n.day span { display: inline-flex; align-items: center; justify-content: center; width: 42px; height: 42px; border-radius: 50%; border: 1px solid var(--line); background: var(--bg); font-weight: 700; cursor: pointer; }\n.day input:checked + span { background: var(--accent); border-color: var(--accent); color: #fff; }\n.day input:focus-visible + span { outline: 2px solid var(--accent); outline-offset: 2px; }\n\n/* 달성 체크 */\n.check .state::after { content: '미달성'; font-size: .8rem; font-weight: 700; color: var(--muted); white-space: nowrap; }\n.check:has(input:checked) .state::after { content: '달성 ✅'; color: var(--ok); }\n.log-item li.miss { background: var(--line); color: var(--muted); text-decoration: line-through; }\n.field > label.check { display: flex; align-items: center; }\n.check > span:nth-of-type(1) { flex: 1; min-width: 0; }\n.check .muted { display: block; font-weight: 400; }\n.check .spacer { display: none; }\n</style>\n</head>\n<body>\n  <header class=\"hero\">\n    <div class=\"wrap\">\n      <p class=\"eyebrow\">🔥 겨울에는 근력 UP! 봄에는 PB! 🔥</p>\n      <h1>TCRC 불스스 &amp; 코어 챌린지</h1>\n      <p class=\"sub\">혼자서는 미루기 쉬운 보강운동, 함께해요!</p>\n      <div class=\"meta\" id=\"meta\"></div>\n    </div>\n  </header>\n\n  <nav class=\"tabs wrap\" role=\"tablist\">\n    <button class=\"tab active\" data-tab=\"board\">🏆 현황</button>\n    <button class=\"tab\" data-tab=\"log\">✍️ 기록하기</button>\n    <button class=\"tab\" data-tab=\"feed\">📰 피드</button>\n    <button class=\"tab\" data-tab=\"me\">👤 내 목표</button>\n  </nav>\n\n  <main class=\"wrap\">\n    <!-- 현황 -->\n    <section id=\"tab-board\" class=\"panel active\">\n      <div class=\"summary\" id=\"summary\"></div>\n      <div id=\"board\"></div>\n    </section>\n\n    <!-- 기록하기 -->\n    <section id=\"tab-log\" class=\"panel\">\n      <div id=\"log-area\"></div>\n    </section>\n\n    <!-- 피드 -->\n    <section id=\"tab-feed\" class=\"panel\">\n      <div class=\"row filter\">\n        <label for=\"feed-filter\">보기</label>\n        <select id=\"feed-filter\"><option value=\"\">전체 참가자</option></select>\n      </div>\n      <div id=\"feed\"></div>\n    </section>\n\n    <!-- 내 목표 -->\n    <section id=\"tab-me\" class=\"panel\">\n      <div id=\"me-area\"></div>\n    </section>\n  </main>\n\n  <details class=\"wrap rules\">\n    <summary>📅 챌린지 방법</summary>\n    <ul>\n      <li>기간 : 10주 (주 2회, 총 20회)</li>\n      <li>개인별 운동 목표 자율 설정</li>\n      <li>한 주에 2회까지 인정돼요 (주차는 월요일 시작).</li>\n    </ul>\n    <p><b>🏋️ 개인별 목표 예시 (율은, 주 2회)</b></p>\n    <ul>\n      <li>불스스 : 덤벨 ○kg / 좌우 각 20회 × 5세트 (약 15분)</li>\n      <li>카프레이즈 : 좌우 각 20회 × 3세트 (약 5분)</li>\n      <li>플랭크 &amp; 사이드 플랭크(좌우) : 각 1분 20초 × 2세트 (약 10분)</li>\n      <li>매달리기 : 1분 × 3세트 (약 5분)</li>\n    </ul>\n    <p>⏱️ 예상 소요시간 : 35~40분 (세트 간 휴식 포함)</p>\n  </details>\n\n  <div id=\"toast\" class=\"toast\" hidden></div>\n  <script>\n// TCRC 불스스 & 코어 챌린지 - 프런트엔드\nconst $ = (s, el = document) => el.querySelector(s);\nconst esc = (s) => String(s ?? '').replace(/[&<>\"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '\"': '&quot;', \"'\": '&#39;' }[c]));\n\nconst EXAMPLE_GOALS = [\n  { name: '불스스', target: '덤벨 ○kg / 좌우 각 20회 × 5세트 (약 15분)' },\n  { name: '카프레이즈', target: '좌우 각 20회 × 3세트 (약 5분)' },\n  { name: '플랭크 & 사이드 플랭크', target: '각 1분 20초 × 2세트 (약 10분)' },\n  { name: '매달리기', target: '1분 × 3세트 (약 5분)' },\n];\n\nconst WEEKDAYS = '일월화수목금토';\nconst DAY_ORDER = [1, 2, 3, 4, 5, 6, 0]; // 월~일\nlet state = { config: null, participants: [], logs: [] };\n\nconst resultsOf = (l) => l.results || (l.done || []).map((name) => ({ name, achieved: true }));\n// 'all' = 모든 목표 달성, 'part' = 일부 달성, 'none' = 기록은 했지만 달성 없음\nfunction levelOf(l) {\n  const r = resultsOf(l);\n  const a = r.filter((x) => x.achieved).length;\n  if (r.length && a === r.length) return 'all';\n  return a ? 'part' : 'none';\n}\nconst daysLabel = (days) => (days && days.length ? DAY_ORDER.filter((d) => days.includes(d)).map((d) => WEEKDAYS[d]).join('·') : '');\n\n// ---------- 기기 로그인 (localStorage) ----------\nconst store = {\n  get() { try { return JSON.parse(localStorage.getItem('tcrc-me') || 'null'); } catch { return null; } },\n  set(v) { try { localStorage.setItem('tcrc-me', JSON.stringify(v)); } catch {} },\n  clear() { try { localStorage.removeItem('tcrc-me'); } catch {} },\n};\nfunction me() {\n  const m = store.get();\n  if (!m) return null;\n  const p = state.participants.find((x) => x.id === m.id);\n  return p ? { ...p, pin: m.pin } : null;\n}\n\n// ---------- API ----------\n// 구글 Apps Script로 배포된 경우 google.script.run, 아니면 Node 서버(/api)로 요청\nasync function api(method, url, body) {\n  if (window.google && google.script && google.script.run) {\n    const res = await new Promise((resolve, reject) =>\n      google.script.run.withSuccessHandler(resolve).withFailureHandler(reject).api(method, url, body || {}));\n    if (res.status >= 400) throw new Error(res.data.error || '오류가 발생했어요.');\n    return res.data;\n  }\n  const res = await fetch('/api' + url, {\n    method,\n    headers: body ? { 'Content-Type': 'application/json' } : {},\n    body: body ? JSON.stringify(body) : undefined,\n  });\n  const data = await res.json().catch(() => ({}));\n  if (!res.ok) throw new Error(data.error || '오류가 발생했어요.');\n  return data;\n}\nasync function refresh() {\n  state = await api('GET', '/state');\n  render();\n}\n\nfunction toast(msg) {\n  const t = $('#toast');\n  t.textContent = msg;\n  t.hidden = false;\n  clearTimeout(toast.timer);\n  toast.timer = setTimeout(() => (t.hidden = true), 2200);\n}\n\n// ---------- 날짜/주차 계산 ----------\nconst DAY = 86400000;\nconst parseDate = (s) => { const [y, m, d] = s.split('-').map(Number); return Date.UTC(y, m - 1, d); };\nfunction todayStr() {\n  const d = new Date();\n  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;\n}\nfunction weekOf(dateStr) {\n  const diff = Math.floor((parseDate(dateStr) - parseDate(state.config.startDate)) / DAY);\n  if (diff < 0) return 0;\n  const w = Math.floor(diff / 7) + 1;\n  return w > state.config.weeks ? state.config.weeks + 1 : w;\n}\nfunction fmtDate(s) {\n  const d = new Date(parseDate(s));\n  return `${d.getUTCMonth() + 1}/${d.getUTCDate()}(${'일월화수목금토'[d.getUTCDay()]})`;\n}\nfunction endDate() {\n  const d = new Date(parseDate(state.config.startDate) + (state.config.weeks * 7 - 1) * DAY);\n  return d.toISOString().slice(0, 10);\n}\n\n// 참가자별 통계: 주차별 운동일수(같은 날 여러 기록은 1회), 인정 횟수(주당 최대 perWeek)\nfunction statsFor(pid) {\n  const { weeks, perWeek } = state.config;\n  const perWeekDays = Array.from({ length: weeks + 1 }, () => new Set());\n  const allDays = new Set();\n  for (const l of state.logs) {\n    if (l.participantId !== pid) continue;\n    allDays.add(l.date);\n    const w = weekOf(l.date);\n    if (w >= 1 && w <= weeks) perWeekDays[w].add(l.date);\n  }\n  const weekCounts = perWeekDays.map((s) => s.size);\n  const credited = weekCounts.slice(1).reduce((a, c) => a + Math.min(c, perWeek), 0);\n  return { weekCounts, credited, totalDays: allDays.size };\n}\n\n// ---------- 렌더 ----------\nfunction render() {\n  renderMeta();\n  renderBoard();\n  renderLog();\n  renderFeed();\n  renderMe();\n}\n\nfunction renderMeta() {\n  const { startDate, weeks, perWeek, totalGoal } = state.config;\n  const today = todayStr();\n  const w = weekOf(today);\n  let status;\n  if (w === 0) status = `시작까지 D-${Math.round((parseDate(startDate) - parseDate(today)) / DAY)}`;\n  else if (w > weeks) status = '챌린지 종료 🎉';\n  else status = `${w}주차 진행 중`;\n  $('#meta').innerHTML = [\n    status,\n    `${fmtDate(startDate)} ~ ${fmtDate(endDate())}`,\n    `${weeks}주 · 주 ${perWeek}회 · 총 ${totalGoal}회`,\n  ].map((t) => `<span class=\"chip\">${esc(t)}</span>`).join('');\n}\n\nfunction renderBoard() {\n  const { weeks, perWeek, totalGoal } = state.config;\n  const curWeek = weekOf(todayStr());\n  const rows = state.participants.map((p) => ({ p, s: statsFor(p.id) }))\n    .sort((a, b) => b.s.credited - a.s.credited || b.s.totalDays - a.s.totalDays || a.p.name.localeCompare(b.p.name));\n\n  const doneThisWeek = curWeek >= 1 && curWeek <= weeks ? rows.filter((r) => r.s.weekCounts[curWeek] >= perWeek).length : 0;\n  const totalSessions = rows.reduce((a, r) => a + r.s.credited, 0);\n  $('#summary').innerHTML = `\n    <div class=\"stat\"><b>${rows.length}</b><span>참가자</span></div>\n    <div class=\"stat\"><b>${totalSessions}</b><span>누적 인정 횟수</span></div>\n    <div class=\"stat\"><b>${doneThisWeek}/${rows.length}</b><span>이번 주 목표 달성</span></div>`;\n\n  if (!rows.length) {\n    $('#board').innerHTML = `<div class=\"card empty\">아직 참가자가 없어요.<br/>👤 <b>내 목표</b> 탭에서 첫 번째로 등록해 보세요!</div>`;\n    return;\n  }\n  const medals = ['🥇', '🥈', '🥉'];\n  const weekTable = renderWeekTable(rows.map((r) => r.p));\n  $('#board').innerHTML = weekTable + rows.map(({ p, s }, i) => {\n    const pct = Math.min(100, (s.credited / totalGoal) * 100);\n    const thisWeek = curWeek >= 1 && curWeek <= weeks ? s.weekCounts[curWeek] : null;\n    const badge = thisWeek === null ? '' : thisWeek >= perWeek\n      ? `<span class=\"badge ok\">이번 주 완료 ✅</span>`\n      : `<span class=\"badge\">이번 주 ${thisWeek}/${perWeek}</span>`;\n    const weekCells = Array.from({ length: weeks }, (_, k) => {\n      const w = k + 1;\n      const c = s.weekCounts[w];\n      const dots = Array.from({ length: perWeek }, (_, j) => `<i class=\"dot ${j < c ? 'on' : ''}\"></i>`).join('');\n      return `<div class=\"week ${w === curWeek ? 'current' : ''}\" title=\"${w}주차: ${c}회\"><div class=\"dots\">${dots}</div>${w}</div>`;\n    }).join('');\n    const goals = p.goals.length\n      ? `<details><summary class=\"muted\">목표 보기 (${p.goals.length}개)</summary><ul class=\"goals-mini\">${p.goals.map((g) => `<li><b>${esc(g.name)}</b> ${esc(g.target)}</li>`).join('')}</ul></details>`\n      : '';\n    return `<div class=\"card person\">\n      <div class=\"top\"><span class=\"rank\">${medals[i] || i + 1}</span><span class=\"name\">${esc(p.name)}</span>${badge}\n        ${daysLabel(p.days) ? `<span class=\"muted\">${daysLabel(p.days)}</span>` : ''}\n        <span class=\"count\">${s.credited}<small class=\"muted\">/${totalGoal}</small></span></div>\n      <div class=\"bar\"><i style=\"width:${pct}%\"></i></div>\n      <div class=\"weeks\">${weekCells}</div>\n      ${goals}\n    </div>`;\n  }).join('');\n}\n\n// 이번 주(또는 선택 주) 요일별 표: 계획한 요일 / 기록 / 달성 여부를 한눈에\nlet tableWeekOffset = 0;\nfunction renderWeekTable(people) {\n  const today = parseDate(todayStr());\n  const dow = (new Date(today).getUTCDay() + 6) % 7; // 월=0\n  const monday = today - dow * DAY + tableWeekOffset * 7 * DAY;\n  const dates = Array.from({ length: 7 }, (_, i) => new Date(monday + i * DAY).toISOString().slice(0, 10));\n  const w = weekOf(dates[0]);\n  const title = w >= 1 && w <= state.config.weeks ? `${w}주차` : w === 0 ? '챌린지 시작 전' : '챌린지 종료 후';\n  const icon = { all: '✅', part: '🟡', none: '⚪' };\n  const head = dates.map((d) => {\n    const isToday = parseDate(d) === today;\n    return `<th class=\"${isToday ? 'today' : ''}\">${WEEKDAYS[new Date(parseDate(d)).getUTCDay()]}<br/><small>${Number(d.slice(8))}</small></th>`;\n  }).join('');\n  const body = people.map((p) => {\n    const cells = dates.map((d) => {\n      const logs = state.logs.filter((l) => l.participantId === p.id && l.date === d);\n      const planned = (p.days || []).includes(new Date(parseDate(d)).getUTCDay());\n      const past = parseDate(d) < today;\n      let mark = '';\n      let cls = planned ? 'planned' : '';\n      if (logs.length) {\n        const lv = logs.some((l) => levelOf(l) === 'all') ? 'all' : logs.some((l) => levelOf(l) === 'part') ? 'part' : 'none';\n        mark = icon[lv];\n      } else if (planned) {\n        mark = past ? '❌' : '·';\n        if (past) cls += ' missed';\n      }\n      return `<td class=\"${cls}\">${mark}</td>`;\n    }).join('');\n    return `<tr><th class=\"who\">${esc(p.name)}</th>${cells}</tr>`;\n  }).join('');\n  return `<div class=\"card\">\n    <div class=\"row\"><h3 style=\"margin:0\">📆 ${title} 요일표</h3><span class=\"spacer\"></span>\n      <button class=\"btn ghost small\" data-week=\"-1\" aria-label=\"이전 주\">◀</button>\n      <button class=\"btn ghost small\" data-week=\"0\">이번 주</button>\n      <button class=\"btn ghost small\" data-week=\"1\" aria-label=\"다음 주\">▶</button></div>\n    <div class=\"table-wrap\"><table class=\"wtable\"><thead><tr><th></th>${head}</tr></thead><tbody>${body}</tbody></table></div>\n    <p class=\"muted legend\">✅ 목표 전부 달성 · 🟡 일부 달성 · ⚪ 기록만 · <span class=\"planned-key\"></span> 계획한 요일 · ❌ 계획했지만 기록 없음</p>\n  </div>`;\n}\n\n// 로그인(이 기기에서 나를 선택) 폼\nfunction loginForm(targetId) {\n  if (!state.participants.length) {\n    return `<div class=\"card empty\">먼저 👤 <b>내 목표</b> 탭에서 참가 등록을 해 주세요.</div>`;\n  }\n  return `<div class=\"card\">\n    <h3>나는 누구인가요?</h3>\n    <p class=\"muted\">처음 한 번만 선택하면 이 기기에 기억돼요.</p>\n    <form data-login=\"${targetId}\">\n      <div class=\"field\"><label>이름</label>\n        <select name=\"id\" required>${state.participants.map((p) => `<option value=\"${p.id}\">${esc(p.name)}</option>`).join('')}</select></div>\n      <div class=\"field\"><label>PIN (숫자 4자리)</label><input type=\"password\" inputmode=\"numeric\" name=\"pin\" maxlength=\"4\" required /></div>\n      <button class=\"btn block\">확인</button>\n    </form>\n    <p class=\"muted\" style=\"margin-top:10px\">처음이라면 👤 <b>내 목표</b> 탭에서 등록하세요.</p>\n  </div>`;\n}\n\nfunction renderLog() {\n  const m = me();\n  const area = $('#log-area');\n  // 입력 중인 내용이 있으면 자동 새로고침으로 덮어쓰지 않음\n  if (area.contains(document.activeElement) && area.dataset.for === (m ? m.id : '')) return;\n  area.dataset.for = m ? m.id : '';\n  if (!m) { area.innerHTML = loginForm('log'); return; }\n\n  const goals = m.goals.length ? m.goals : [];\n  area.innerHTML = `<div class=\"card\">\n    <div class=\"row\"><h3 style=\"margin:0\">${esc(m.name)}님, 오늘도 득근! 💪</h3></div>\n    <form id=\"log-form\" style=\"margin-top:12px\">\n      <div class=\"field\"><label>운동한 날짜</label><input type=\"date\" name=\"date\" value=\"${todayStr()}\" required />\n        <p class=\"muted\" id=\"day-hint\" style=\"margin:4px 0 0\">${dayHint(m, todayStr())}</p></div>\n      <div class=\"field\"><label>목표 달성 체크</label>\n        <p class=\"muted\" style=\"margin:0 0 6px\">목표만큼 해냈으면 체크! 못 채운 항목은 체크를 풀면 '미달성'으로 기록돼요.</p>\n        ${goals.length ? goals.map((g, i) => `<label class=\"check\"><input type=\"checkbox\" data-goal=\"${i}\" checked />\n          <span><b>${esc(g.name)}</b><span class=\"muted\">${esc(g.target)}</span></span><span class=\"spacer\"></span><span class=\"state\"></span></label>`).join('')\n          : `<p class=\"muted\">등록된 목표가 없어요. 👤 내 목표 탭에서 추가하거나, 아래에 직접 적어 주세요.</p>`}\n        <input type=\"text\" name=\"extra\" placeholder=\"추가로 한 운동 (선택, 쉼표로 구분)\" />\n      </div>\n      <div class=\"field\"><label>메모 (무게, 컨디션, 한마디 등)</label>\n        <textarea name=\"note\" maxlength=\"500\" placeholder=\"예) 덤벨 8kg으로 올렸다! 마지막 세트 후들후들 🦵\"></textarea></div>\n      <button class=\"btn block\">기록 저장</button>\n    </form>\n  </div>\n  <h3>내 최근 기록</h3>\n  <div>${logItems(state.logs.filter((l) => l.participantId === m.id).slice(-5).reverse()) || '<p class=\"empty\">아직 기록이 없어요.</p>'}</div>`;\n}\n\nfunction dayHint(m, date) {\n  if (!date || !m.days || !m.days.length) return '';\n  const d = new Date(parseDate(date)).getUTCDay();\n  return m.days.includes(d) ? `📌 계획한 운동 요일(${WEEKDAYS[d]})이에요!` : `계획 요일(${daysLabel(m.days)})은 아니지만 기록할 수 있어요.`;\n}\n\nfunction logItems(logs) {\n  const m = me();\n  const byId = Object.fromEntries(state.participants.map((p) => [p.id, p]));\n  return logs.map((l) => {\n    const p = byId[l.participantId];\n    const w = weekOf(l.date);\n    const wLabel = w >= 1 && w <= state.config.weeks ? `${w}주차` : w === 0 ? '사전' : '종료 후';\n    const cheered = m && (l.cheers || []).includes(m.name);\n    return `<div class=\"card log-item\">\n      <div class=\"head\"><span class=\"who\">${esc(p ? p.name : '알 수 없음')}</span>\n        <span class=\"muted\">${fmtDate(l.date)} · ${wLabel}</span><span class=\"spacer\"></span>\n        ${m && m.id === l.participantId ? `<button class=\"btn danger small\" data-del=\"${l.id}\">삭제</button>` : ''}</div>\n      ${resultsHtml(l)}\n      ${l.note ? `<p class=\"note\">${esc(l.note)}</p>` : ''}\n      <div class=\"row\"><button class=\"btn ghost small cheer ${cheered ? 'on' : ''}\" data-cheer=\"${l.id}\">👏 응원 ${(l.cheers || []).length || ''}</button>\n        ${(l.cheers || []).length ? `<span class=\"muted\">${esc(l.cheers.join(', '))}</span>` : ''}</div>\n    </div>`;\n  }).join('');\n}\n\nfunction resultsHtml(l) {\n  const r = resultsOf(l);\n  if (!r.length) return '';\n  const a = r.filter((x) => x.achieved).length;\n  const lv = levelOf(l);\n  const badge = lv === 'all' ? `<span class=\"badge ok\">🎯 목표 전부 달성</span>` : `<span class=\"badge\">${a}/${r.length} 달성</span>`;\n  return `<div style=\"margin-top:6px\">${badge}</div><ul>${r.map((x) =>\n    `<li class=\"${x.achieved ? '' : 'miss'}\" title=\"${esc(x.target || '')}\">${x.achieved ? '✅' : '❌'} ${esc(x.name)}</li>`).join('')}</ul>`;\n}\n\nfunction renderFeed() {\n  const sel = $('#feed-filter');\n  const cur = sel.value;\n  sel.innerHTML = `<option value=\"\">전체 참가자</option>` + state.participants.map((p) => `<option value=\"${p.id}\">${esc(p.name)}</option>`).join('');\n  sel.value = state.participants.some((p) => p.id === cur) ? cur : '';\n  const logs = state.logs.filter((l) => !sel.value || l.participantId === sel.value)\n    .sort((a, b) => b.date.localeCompare(a.date) || b.createdAt.localeCompare(a.createdAt));\n  $('#feed').innerHTML = logItems(logs) || `<div class=\"card empty\">아직 기록이 없어요. 첫 기록의 주인공이 되어 보세요! 🔥</div>`;\n}\n\nfunction daysPicker(days = []) {\n  return `<div class=\"days\">${DAY_ORDER.map((d) => `<label class=\"day\"><input type=\"checkbox\" name=\"days\" value=\"${d}\" ${days.includes(d) ? 'checked' : ''}/><span>${WEEKDAYS[d]}</span></label>`).join('')}</div>`;\n}\nconst readDays = (form) => [...form.querySelectorAll('input[name=days]:checked')].map((i) => Number(i.value));\n\nfunction goalEditor(goals) {\n  return `<div id=\"goal-rows\">${goals.map(goalRow).join('')}</div>\n    <div class=\"row\"><button type=\"button\" class=\"btn ghost small\" data-add-goal>+ 운동 추가</button>\n    <button type=\"button\" class=\"btn ghost small\" data-example>예시로 채우기</button></div>`;\n}\nfunction goalRow(g = { name: '', target: '' }) {\n  return `<div class=\"goal-row\">\n    <input type=\"text\" class=\"g-name\" placeholder=\"운동 (예: 불스스)\" value=\"${esc(g.name)}\" maxlength=\"40\" />\n    <input type=\"text\" class=\"g-target\" placeholder=\"목표 (예: 덤벨 6kg / 좌우 20회 × 5세트)\" value=\"${esc(g.target)}\" maxlength=\"120\" />\n    <button type=\"button\" class=\"btn ghost small\" data-remove-goal aria-label=\"삭제\">✕</button>\n  </div>`;\n}\nfunction readGoals(form) {\n  return [...form.querySelectorAll('.goal-row')].map((r) => ({ name: $('.g-name', r).value.trim(), target: $('.g-target', r).value.trim() })).filter((g) => g.name);\n}\n\nfunction renderMe() {\n  const area = $('#me-area');\n  const m = me();\n  if (area.contains(document.activeElement) && area.dataset.for === (m ? m.id : '')) return;\n  area.dataset.for = m ? m.id : '';\n  if (m) {\n    const s = statsFor(m.id);\n    area.innerHTML = `<div class=\"card\">\n      <div class=\"row\"><h3 style=\"margin:0\">${esc(m.name)}님의 목표</h3><span class=\"spacer\"></span>\n        <span class=\"badge\">${s.credited}/${state.config.totalGoal}회</span></div>\n      <form id=\"goal-form\" style=\"margin-top:12px\">\n        <div class=\"field\"><label>운동 요일 (주 ${state.config.perWeek}회 추천)</label>${daysPicker(m.days || [])}</div>\n        <div class=\"field\"><label>운동 목표</label>${goalEditor(m.goals.length ? m.goals : [{ name: '', target: '' }])}</div>\n        <button class=\"btn block\" style=\"margin-top:12px\">목표 저장</button></form>\n    </div>\n    <button class=\"btn ghost block\" data-logout>이 기기에서 로그아웃</button>`;\n    return;\n  }\n  area.innerHTML = `<div class=\"card\">\n    <h3>참가 등록</h3>\n    <p class=\"muted\">이름과 PIN을 정하고, 나만의 운동 목표를 세워 보세요. PIN은 내 기록을 지키는 비밀번호예요.</p>\n    <form id=\"join-form\">\n      <div class=\"field\"><label>이름 (닉네임)</label><input type=\"text\" name=\"name\" maxlength=\"20\" required placeholder=\"예) 율은\" /></div>\n      <div class=\"field\"><label>PIN (숫자 4자리)</label><input type=\"password\" inputmode=\"numeric\" name=\"pin\" maxlength=\"4\" pattern=\"\\\\d{4}\" required /></div>\n      <div class=\"field\"><label>운동 요일 (주 ${state.config.perWeek}회 추천)</label>${daysPicker([2, 4])}</div>\n      <div class=\"field\"><label>나의 운동 목표</label>${goalEditor(EXAMPLE_GOALS)}</div>\n      <button class=\"btn block\">등록하고 시작하기 🔥</button>\n    </form>\n  </div>\n  ${state.participants.length ? `<p class=\"muted\" style=\"text-align:center\">이미 등록했다면 ✍️ 기록하기 탭에서 이름을 선택하세요.</p>` : ''}`;\n}\n\n// ---------- 이벤트 ----------\ndocument.addEventListener('click', async (e) => {\n  const t = e.target.closest('button');\n  if (!t) return;\n  if (t.classList.contains('tab')) {\n    document.querySelectorAll('.tab').forEach((b) => b.classList.toggle('active', b === t));\n    document.querySelectorAll('.panel').forEach((p) => p.classList.toggle('active', p.id === 'tab-' + t.dataset.tab));\n    return;\n  }\n  if (t.hasAttribute('data-add-goal')) { $('#goal-rows').insertAdjacentHTML('beforeend', goalRow()); return; }\n  if (t.hasAttribute('data-remove-goal')) { t.closest('.goal-row').remove(); return; }\n  if (t.hasAttribute('data-example')) { $('#goal-rows').innerHTML = EXAMPLE_GOALS.map(goalRow).join(''); return; }\n  if (t.dataset.week !== undefined) {\n    tableWeekOffset = t.dataset.week === '0' ? 0 : tableWeekOffset + Number(t.dataset.week);\n    renderBoard();\n    return;\n  }\n  if (t.hasAttribute('data-logout')) { store.clear(); render(); toast('로그아웃했어요.'); return; }\n\n  try {\n    if (t.dataset.del) {\n      // 실수 방지: 한 번 더 눌러야 삭제 (confirm 창은 Apps Script에서 막힐 수 있음)\n      if (t.dataset.armed !== '1') {\n        t.dataset.armed = '1';\n        t.textContent = '정말 삭제?';\n        setTimeout(() => { if (t.isConnected) { t.dataset.armed = ''; t.textContent = '삭제'; } }, 3000);\n        return;\n      }\n      await api('DELETE', '/logs/' + t.dataset.del, { pin: me().pin });\n      toast('삭제했어요.');\n      await refresh();\n    } else if (t.dataset.cheer) {\n      const m = me();\n      if (!m) { toast('응원하려면 먼저 ✍️ 기록하기 탭에서 이름을 선택해 주세요.'); return; }\n      await api('POST', `/logs/${t.dataset.cheer}/cheer`, { name: m.name });\n      await refresh();\n    }\n  } catch (err) { toast(err.message); }\n});\n\ndocument.addEventListener('submit', async (e) => {\n  const f = e.target;\n  e.preventDefault();\n  const btn = f.querySelector('button:not([type=button])');\n  if (btn) btn.disabled = true;\n  try {\n    if (f.dataset.login) {\n      const id = f.elements.id.value;\n      const pin = f.elements.pin.value;\n      await api('POST', `/participants/${id}/verify`, { pin });\n      store.set({ id, pin });\n      document.activeElement.blur();\n      render();\n      toast('반가워요! 💪');\n    } else if (f.id === 'join-form') {\n      const pin = f.elements.pin.value;\n      const p = await api('POST', '/participants', { name: f.elements.name.value, pin, goals: readGoals(f), days: readDays(f) });\n      store.set({ id: p.id, pin });\n      document.activeElement.blur();\n      await refresh();\n      toast('등록 완료! 함께 득근해요 🔥');\n    } else if (f.id === 'goal-form') {\n      const m = me();\n      await api('PUT', '/participants/' + m.id, { pin: m.pin, goals: readGoals(f), days: readDays(f) });\n      document.activeElement.blur();\n      await refresh();\n      toast('목표를 저장했어요.');\n    } else if (f.id === 'log-form') {\n      const m = me();\n      const results = [...f.querySelectorAll('input[data-goal]')].map((i) => ({ ...m.goals[Number(i.dataset.goal)], achieved: i.checked }));\n      results.push(...f.elements.extra.value.split(',').map((s) => s.trim()).filter(Boolean).map((name) => ({ name, target: '추가 운동', achieved: true })));\n      await api('POST', '/logs', { participantId: m.id, pin: m.pin, date: f.elements.date.value, results, note: f.elements.note.value });\n      document.activeElement.blur();\n      f.reset();\n      await refresh();\n      toast('기록 완료! 오늘도 득근 💪');\n    }\n  } catch (err) {\n    toast(err.message);\n  } finally {\n    if (btn) btn.disabled = false;\n  }\n});\n\n$('#feed-filter').addEventListener('change', renderFeed);\ndocument.addEventListener('change', (e) => {\n  if (e.target.matches('#log-form [name=date]')) { const m = me(); if (m) $('#day-hint').textContent = dayHint(m, e.target.value); }\n});\n\nrefresh().catch(() => toast('서버에 연결하지 못했어요.'));\n// 다른 사람들의 기록을 주기적으로 반영\nsetInterval(() => { if (!document.hidden) refresh().catch(() => {}); }, 30000);\n</script>\n</body>\n</html>\n";
