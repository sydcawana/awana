/**
 * 성경퀴즈 매일 도전 — 구글 시트 연결용 앱스 스크립트
 *
 * 쓰는 법
 * 1. 새 구글 시트를 만들고 [확장 프로그램] → [Apps Script]를 엽니다.
 * 2. 이 파일 내용을 모두 붙여 넣고 저장합니다.
 * 3. 위쪽 함수 목록에서 setup 을 고르고 [실행] → 권한 허용 (시트에 '회원', '기록' 탭이 생김)
 * 4. [배포] → [새 배포] → 유형: 웹 앱
 *      - 다음 사용자로 실행: 나
 *      - 액세스 권한이 있는 사용자: 모든 사용자
 *    → 나온 웹 앱 URL(…/exec)을 daily.html 맨 위 API_URL 에 붙여 넣습니다.
 * 5. 코드를 고친 뒤에는 [배포] → [배포 관리] → 연필 → 버전: 새 버전 으로 다시 배포해야 반영됩니다.
 *
 * [낭독 챌린지를 추가한 뒤] setup 을 한 번 더 실행해 드라이브 권한을 허용하고,
 *    [배포 관리] → 연필 → 버전: 새 버전 으로 다시 배포하세요. (URL은 그대로)
 *    녹음 파일은 내 드라이브 '어와나 낭독 챌린지' 폴더 › 아이 실명 폴더에 쌓입니다.
 *
 * 비밀번호를 잊은 아이: '회원' 탭에서 그 줄을 지우면 같은 별명으로 다시 가입할 수 있습니다.
 */

var START_DATE = '2026-12-09';
var END_DATE = '2027-01-16';
var SALT = 'awana-daily-2026';
var BOOKS = ['adventure1', 'adventure2', 'challenge1', 'challenge2', 'hangglider', 'wingrunner', 'skystormer'];

var READ_ROOT = '어와나 낭독 챌린지';

function setup() {
  var ss = SpreadsheetApp.getActive();
  var mem = ensureSheet_(ss, '회원', ['별명', '비밀번호(암호화)', '핸드북', '가입 시각', '실명']);
  if (mem.getRange(1, 5).getValue() === '') mem.getRange(1, 5).setValue('실명').setFontWeight('bold');
  ensureSheet_(ss, '기록', ['날짜', '별명', '핸드북', '점수', '맞힌 수', '걸린 시간(초)', '제출 시각']);
  ensureSheet_(ss, '낭독', ['날짜', '별명', '실명', '핸드북', '범위', '파일 이름', '파일 링크', '길이(초)', '제출 시각']);
  readRoot_(); // 드라이브 권한 요청 + 폴더 만들기
}

function readRoot_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('READ_ROOT_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var it = DriveApp.getFoldersByName(READ_ROOT);
  var f = it.hasNext() ? it.next() : DriveApp.createFolder(READ_ROOT);
  props.setProperty('READ_ROOT_ID', f.getId());
  return f;
}

function childFolder_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function ensureSheet_(ss, name, head) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(head);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
  }
  // 날짜·별명이 숫자/날짜로 바뀌지 않게 글자 형식으로
  sh.getRange('A:C').setNumberFormat('@');
  return sh;
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  return handle_(p);
}

function doPost(e) {
  var p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: '요청 형식 오류' }); }
  return handle_(p);
}

function handle_(p) {
  try {
    switch (p.action) {
      case 'signup': return out_(signup_(p));
      case 'login': return out_(login_(p));
      case 'setBook': return out_(setBook_(p));
      case 'submit': return out_(submit_(p));
      case 'rank': return out_(rank_(p));
      case 'setName': return out_(setName_(p));
      case 'read': return out_(read_(p));
      case 'status': return out_(status_(p));
      default: return out_({ ok: true, today: today_() });
    }
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function today_() {
  return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
}

function hash_(nick, pin) {
  var raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, SALT + '|' + nick + '|' + pin, Utilities.Charset.UTF_8);
  return raw.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

function cleanNick_(s) { return String(s || '').replace(/\s+/g, ' ').trim(); }

function members_() {
  var sh = SpreadsheetApp.getActive().getSheetByName('회원');
  var v = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < v.length; i++) if (v[i][0] !== '') list.push({ row: i + 1, nick: String(v[i][0]), hash: String(v[i][1]), book: String(v[i][2]), name: String(v[i][4] || '') });
  return list;
}

function findMember_(nick) {
  var key = nick.toLowerCase();
  var m = members_();
  for (var i = 0; i < m.length; i++) if (m[i].nick.toLowerCase() === key) return m[i];
  return null;
}

function auth_(p) {
  var nick = cleanNick_(p.nick);
  var m = findMember_(nick);
  if (!m) throw new Error('없는 별명이에요.');
  if (m.hash !== hash_(m.nick, String(p.pin))) throw new Error('비밀번호가 맞지 않아요.');
  return m;
}

function signup_(p) {
  var nick = cleanNick_(p.nick), pin = String(p.pin || '');
  if (nick.length < 1 || nick.length > 10) throw new Error('별명은 1~10글자로 해 주세요.');
  if (!/^\d{4}$/.test(pin)) throw new Error('비밀번호는 숫자 4자리예요.');
  if (BOOKS.indexOf(p.book) < 0) throw new Error('핸드북을 골라 주세요.');
  if (!cleanName_(p.name)) throw new Error('이름을 적어 주세요.');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (findMember_(nick)) throw new Error('이미 있는 별명이에요. 다른 별명을 써 주세요.');
    SpreadsheetApp.getActive().getSheetByName('회원').appendRow([nick, hash_(nick, pin), p.book, new Date(), cleanName_(p.name)]);
  } finally { lock.releaseLock(); }
  return { ok: true, nick: nick, book: p.book, name: cleanName_(p.name) };
}

function login_(p) {
  var m = auth_(p);
  return { ok: true, nick: m.nick, book: m.book, name: m.name, today: today_() };
}

function setBook_(p) {
  var m = auth_(p);
  if (BOOKS.indexOf(p.book) < 0) throw new Error('핸드북을 골라 주세요.');
  SpreadsheetApp.getActive().getSheetByName('회원').getRange(m.row, 3).setValue(p.book);
  return { ok: true, book: p.book };
}

function records_() {
  var sh = SpreadsheetApp.getActive().getSheetByName('기록');
  var v = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < v.length; i++) {
    if (v[i][0] === '') continue;
    var d = v[i][0] instanceof Date ? Utilities.formatDate(v[i][0], 'Asia/Seoul', 'yyyy-MM-dd') : String(v[i][0]);
    list.push({ date: d, nick: String(v[i][1]), book: String(v[i][2]), score: Number(v[i][3]), correct: Number(v[i][4]), sec: Number(v[i][5]) });
  }
  return list;
}

function submit_(p) {
  var m = auth_(p);
  var today = today_();
  if (p.date !== today) throw new Error('오늘 문제만 기록돼요.');
  if (today < START_DATE || today > END_DATE) throw new Error('대회 준비 기간이 아니에요.');
  var correct = Math.round(Number(p.correct));
  if (!(correct >= 0 && correct <= 10)) throw new Error('점수 오류');
  var sec = Math.max(1, Math.round(Number(p.ms) / 1000));
  SpreadsheetApp.getActive().getSheetByName('기록').appendRow([today, m.nick, p.book || m.book, correct * 10, correct, sec, new Date()]);
  return status_(p, m);
}

/* 하루에 여러 번 풀면 가장 좋은 기록(점수 높고, 같으면 빠른 것)만 */
function bestByDay_(recs) {
  var best = {};
  recs.forEach(function (r) {
    var k = r.date + '|' + r.nick, b = best[k];
    if (!b || r.score > b.score || (r.score === b.score && r.sec < b.sec)) best[k] = r;
  });
  return Object.keys(best).map(function (k) { return best[k]; });
}

function addDays_(d, n) {
  var t = new Date(d + 'T00:00:00Z').getTime() + n * 86400000;
  return new Date(t).toISOString().slice(0, 10);
}

function weekRange_(d) {
  var dow = new Date(d + 'T00:00:00Z').getUTCDay();
  var s = addDays_(d, -dow), e = addDays_(s, 6);
  if (s < START_DATE) s = START_DATE;
  if (e > END_DATE) e = END_DATE;
  return [s, e];
}

function rank_(p) {
  var date = p.date || today_();
  var recs = bestByDay_(records_());
  var daily = recs.filter(function (r) { return r.date === date; })
    .map(function (r) { return { nick: r.nick, score: r.score, sec: r.sec }; })
    .sort(function (a, b) { return b.score - a.score || a.sec - b.sec; });
  var wk = weekRange_(date);
  var agg = {};
  recs.forEach(function (r) {
    if (r.date < wk[0] || r.date > wk[1] || r.date > date) return;
    var a = agg[r.nick] || (agg[r.nick] = { nick: r.nick, score: 0, sec: 0, days: 0 });
    a.score += r.score; a.sec += r.sec; a.days++;
  });
  var weekly = Object.keys(agg).map(function (k) { return agg[k]; })
    .sort(function (a, b) { return b.score - a.score || a.sec - b.sec; });
  return { ok: true, date: date, today: today_(), week: wk, daily: daily, weekly: weekly };
}

/* ---------- 낭독 챌린지 ---------- */
function cleanName_(s) { return String(s || '').replace(/[\\\/:*?"<>|]/g, '').replace(/\s+/g, ' ').trim().slice(0, 20); }

function setName_(p) {
  var m = auth_(p);
  var name = cleanName_(p.name);
  if (!name) throw new Error('이름을 적어 주세요.');
  SpreadsheetApp.getActive().getSheetByName('회원').getRange(m.row, 5).setValue(name);
  return { ok: true, name: name };
}

function readRecords_(nick) {
  var sh = SpreadsheetApp.getActive().getSheetByName('낭독');
  var v = sh.getDataRange().getValues(), list = [];
  for (var i = 1; i < v.length; i++) {
    if (v[i][0] === '' || String(v[i][1]) !== nick) continue;
    var d = v[i][0] instanceof Date ? Utilities.formatDate(v[i][0], 'Asia/Seoul', 'yyyy-MM-dd') : String(v[i][0]);
    list.push({ date: d, scope: String(v[i][4]), file: String(v[i][5]) });
  }
  return list;
}

function read_(p) {
  var m = auth_(p);
  if (!m.name) throw new Error('먼저 이름을 적어 주세요.');
  if (!p.data) throw new Error('녹음 파일이 없어요.');
  var today = today_();
  if (today > END_DATE) throw new Error('낭독 챌린지 기간이 끝났어요.');
  var ext = String(p.ext || 'webm').replace(/[^a-z0-9]/gi, '').slice(0, 5) || 'webm';
  var bytes = Utilities.base64Decode(p.data);
  if (bytes.length > 30 * 1024 * 1024) throw new Error('파일이 너무 커요 (30MB까지).');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var folder = childFolder_(readRoot_(), m.name);
    var base = m.name + '_낭독_' + today, name = base + '.' + ext, n = 2;
    while (folder.getFilesByName(name).hasNext()) name = base + '_' + (n++) + '.' + ext;
    var file = folder.createFile(Utilities.newBlob(bytes, p.mime || 'audio/' + ext, name));
    SpreadsheetApp.getActive().getSheetByName('낭독').appendRow([
      today, m.nick, m.name, p.book || m.book, String(p.scope || ''), name, file.getUrl(), Math.round(Number(p.sec) || 0), new Date()
    ]);
  } finally { lock.releaseLock(); }
  return status_(p, m);
}

function status_(p, m) {
  m = m || auth_(p);
  var read = {}, quiz = {};
  readRecords_(m.nick).forEach(function (r) { read[r.date] = (read[r.date] || 0) + 1; });
  records_().forEach(function (r) {
    if (r.nick !== m.nick) return;
    var q = quiz[r.date] || (quiz[r.date] = { best: 0, tries: 0 });
    q.tries++; if (r.score > q.best) q.best = r.score;
  });
  return { ok: true, today: today_(), name: m.name, read: read, quiz: quiz };
}
