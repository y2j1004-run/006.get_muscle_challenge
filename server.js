// TCRC 불스스 & 코어 챌린지 - 의존성 없는 Node.js 서버
// 실행: node server.js  (PORT, CHALLENGE_START, DATA_FILE 환경변수로 설정 가능)
const http = require('http');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const PORT = Number(process.env.PORT) || 3000;
const DATA_FILE = process.env.DATA_FILE || path.join(__dirname, 'data', 'db.json');
const PUBLIC_DIR = path.join(__dirname, 'public');

const CONFIG = {
  title: 'TCRC 불스스 & 코어 챌린지',
  startDate: process.env.CHALLENGE_START || '2026-11-30', // 1주차 월요일
  weeks: Number(process.env.CHALLENGE_WEEKS) || 10,
  perWeek: Number(process.env.CHALLENGE_PER_WEEK) || 2,
};
CONFIG.totalGoal = CONFIG.weeks * CONFIG.perWeek;

// ---------- 저장소 ----------
function load() {
  try {
    return JSON.parse(fs.readFileSync(DATA_FILE, 'utf8'));
  } catch {
    return { participants: [], logs: [] };
  }
}
let db = load();
function save() {
  fs.mkdirSync(path.dirname(DATA_FILE), { recursive: true });
  const tmp = DATA_FILE + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(db, null, 2));
  fs.renameSync(tmp, DATA_FILE);
}

const id = () => crypto.randomBytes(8).toString('hex');
const hashPin = (pin, salt) => crypto.createHash('sha256').update(salt + ':' + pin).digest('hex');
const str = (v, max) => (typeof v === 'string' ? v.trim().slice(0, max) : '');
const isDate = (v) => typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v) && !isNaN(Date.parse(v));

function publicParticipant(p) {
  const { pinHash, salt, ...rest } = p;
  return rest;
}
function checkPin(p, pin) {
  return p && typeof pin === 'string' && hashPin(pin, p.salt) === p.pinHash;
}
function cleanDays(days) {
  if (!Array.isArray(days)) return [];
  return [...new Set(days.map(Number).filter((d) => Number.isInteger(d) && d >= 0 && d <= 6))].sort();
}
function cleanResults(results) {
  if (!Array.isArray(results)) return [];
  return results
    .map((r) => ({ name: str(r && r.name, 40), target: str(r && r.target, 120), achieved: !!(r && r.achieved) }))
    .filter((r) => r.name)
    .slice(0, 20);
}
function cleanGoals(goals) {
  if (!Array.isArray(goals)) return [];
  return goals
    .map((g) => ({ name: str(g && g.name, 40), target: str(g && g.target, 120) }))
    .filter((g) => g.name)
    .slice(0, 12);
}

// ---------- HTTP 유틸 ----------
function send(res, status, body) {
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' });
  res.end(JSON.stringify(body));
}
function readBody(req) {
  return new Promise((resolve, reject) => {
    let data = '';
    req.on('data', (c) => {
      data += c;
      if (data.length > 100_000) { reject(new Error('too large')); req.destroy(); }
    });
    req.on('end', () => {
      try { resolve(data ? JSON.parse(data) : {}); } catch { reject(new Error('bad json')); }
    });
  });
}
const MIME = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.svg': 'image/svg+xml', '.png': 'image/png', '.ico': 'image/x-icon' };
function serveStatic(req, res) {
  const urlPath = decodeURIComponent(new URL(req.url, 'http://x').pathname);
  let file = path.normalize(path.join(PUBLIC_DIR, urlPath === '/' ? 'index.html' : urlPath));
  if (!file.startsWith(PUBLIC_DIR)) { res.writeHead(403); return res.end(); }
  fs.readFile(file, (err, buf) => {
    if (err) {
      // SPA 폴백
      return fs.readFile(path.join(PUBLIC_DIR, 'index.html'), (e2, html) => {
        if (e2) { res.writeHead(404); return res.end('Not found'); }
        res.writeHead(200, { 'Content-Type': MIME['.html'] });
        res.end(html);
      });
    }
    res.writeHead(200, { 'Content-Type': MIME[path.extname(file)] || 'application/octet-stream' });
    res.end(buf);
  });
}

// ---------- API ----------
async function api(req, res, parts) {
  const method = req.method;

  // GET /api/state : 설정 + 참가자 + 기록 전체
  if (method === 'GET' && parts[0] === 'state') {
    return send(res, 200, {
      config: CONFIG,
      participants: db.participants.map(publicParticipant),
      logs: db.logs,
    });
  }

  const body = method === 'GET' ? {} : await readBody(req);

  // POST /api/participants : 참가 등록 {name, pin, goals}
  if (method === 'POST' && parts[0] === 'participants' && !parts[1]) {
    const name = str(body.name, 20);
    const pin = str(body.pin, 20);
    if (!name) return send(res, 400, { error: '이름을 입력해 주세요.' });
    if (!/^\d{4}$/.test(pin)) return send(res, 400, { error: 'PIN은 숫자 4자리로 입력해 주세요.' });
    if (db.participants.some((p) => p.name === name)) return send(res, 409, { error: '이미 등록된 이름이에요. 다른 이름(예: 이름+숫자)을 써 주세요.' });
    const salt = id();
    const p = { id: id(), name, goals: cleanGoals(body.goals), days: cleanDays(body.days), createdAt: new Date().toISOString(), salt, pinHash: hashPin(pin, salt) };
    db.participants.push(p);
    save();
    return send(res, 201, publicParticipant(p));
  }

  // POST /api/participants/:id/verify : PIN 확인 (기기 로그인)
  if (method === 'POST' && parts[0] === 'participants' && parts[2] === 'verify') {
    const p = db.participants.find((x) => x.id === parts[1]);
    if (!checkPin(p, body.pin)) return send(res, 403, { error: 'PIN이 맞지 않아요.' });
    return send(res, 200, { ok: true });
  }

  // PUT /api/participants/:id : 목표 수정 {pin, goals}
  if (method === 'PUT' && parts[0] === 'participants' && parts[1]) {
    const p = db.participants.find((x) => x.id === parts[1]);
    if (!checkPin(p, body.pin)) return send(res, 403, { error: 'PIN이 맞지 않아요.' });
    p.goals = cleanGoals(body.goals);
    p.days = cleanDays(body.days);
    save();
    return send(res, 200, publicParticipant(p));
  }

  // POST /api/logs : 운동 기록 {participantId, pin, date, results[{name,target,achieved}], note}
  if (method === 'POST' && parts[0] === 'logs' && !parts[1]) {
    const p = db.participants.find((x) => x.id === body.participantId);
    if (!checkPin(p, body.pin)) return send(res, 403, { error: 'PIN이 맞지 않아요.' });
    if (!isDate(body.date)) return send(res, 400, { error: '날짜를 확인해 주세요.' });
    const results = cleanResults(body.results);
    const note = str(body.note, 500);
    if (!results.some((r) => r.achieved) && !note) return send(res, 400, { error: '달성한 운동을 체크하거나 메모를 남겨 주세요.' });
    const log = { id: id(), participantId: p.id, date: body.date, results, note, createdAt: new Date().toISOString(), cheers: [] };
    db.logs.push(log);
    save();
    return send(res, 201, log);
  }

  // DELETE /api/logs/:id : 기록 삭제 {pin}
  if (method === 'DELETE' && parts[0] === 'logs' && parts[1]) {
    const log = db.logs.find((l) => l.id === parts[1]);
    if (!log) return send(res, 404, { error: '기록을 찾을 수 없어요.' });
    const p = db.participants.find((x) => x.id === log.participantId);
    if (!checkPin(p, body.pin)) return send(res, 403, { error: 'PIN이 맞지 않아요.' });
    db.logs = db.logs.filter((l) => l.id !== log.id);
    save();
    return send(res, 200, { ok: true });
  }

  // POST /api/logs/:id/cheer : 응원 👏 {name}
  if (method === 'POST' && parts[0] === 'logs' && parts[2] === 'cheer') {
    const log = db.logs.find((l) => l.id === parts[1]);
    if (!log) return send(res, 404, { error: '기록을 찾을 수 없어요.' });
    const name = str(body.name, 20) || '익명';
    log.cheers = log.cheers || [];
    const i = log.cheers.indexOf(name);
    if (i >= 0) log.cheers.splice(i, 1); else log.cheers.push(name);
    save();
    return send(res, 200, log);
  }

  return send(res, 404, { error: 'Not found' });
}

http
  .createServer(async (req, res) => {
    const { pathname } = new URL(req.url, 'http://x');
    if (pathname.startsWith('/api/')) {
      try {
        await api(req, res, pathname.slice(5).split('/').filter(Boolean));
      } catch (e) {
        send(res, 400, { error: '요청을 처리하지 못했어요.' });
      }
      return;
    }
    serveStatic(req, res);
  })
  .listen(PORT, () => console.log(`💪 ${CONFIG.title} → http://localhost:${PORT}`));
