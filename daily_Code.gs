/**
 * 성경퀴즈 매일 도전 — 구글 시트 연결용 앱스 스크립트
 *
 * 쓰는 법
 * 1. 새 구글 시트를 만들고 [확장 프로그램] → [Apps Script]를 엽니다.
 * 2. 이 파일 내용을 모두 붙여 넣고 저장합니다.
 * 3. 위쪽 함수 목록에서 setup 을 고르고 [실행] → 권한 허용 (시트에 '회원', '기록', '낭독' 탭이 생김)
 *    (setup 은 각 탭의 첫 줄 제목만 다시 씀. 기록은 지우지 않음)
 * 4. [배포] → [새 배포] → 유형: 웹 앱
 *      - 다음 사용자로 실행: 나
 *      - 액세스 권한이 있는 사용자: 모든 사용자
 *    → 나온 웹 앱 URL(…/exec)을 daily.html 맨 위 API_URL 에 붙여 넣습니다.
 * 5. 코드를 고친 뒤에는 [배포] → [배포 관리] → 연필 → 버전: 새 버전 으로 다시 배포해야 반영됩니다.
 *
 * [낭독 챌린지를 추가한 뒤] setup 을 한 번 더 실행해 드라이브 권한을 허용하고,
 *    [배포 관리] → 연필 → 버전: 새 버전 으로 다시 배포하세요. (URL은 그대로)
 *    녹음 파일은 READ_ROOT_ID 폴더 › 아이 이름 폴더(없으면 새로 만듦)에 쌓입니다.
 *
 * 비밀번호를 잊은 아이: '회원' 탭에서 그 줄을 지우면 같은 이름으로 다시 가입할 수 있습니다.
 */

var START_DATE = '2026-12-09';
var END_DATE = '2027-01-16';
var SALT = 'awana-daily-2026';
var BOOKS = ['adventure1', 'adventure2', 'challenge1', 'challenge2', 'hangglider', 'wingrunner', 'skystormer'];

/* 낭독 녹음을 모으는 드라이브 폴더 (이 안에 아이 이름 폴더가 생김) */
var READ_ROOT_ID = '1ZqvC5oj8dT8ZXJ-6zNU509RjpVGRDTBv';

function setup() {
  var ss = SpreadsheetApp.getActive();
  setHead_(ensureSheet_(ss, '회원', []), ['이름', '비밀번호(암호화)', '핸드북', '가입 시각']);
  setHead_(ensureSheet_(ss, '기록', []), ['날짜', '이름', '핸드북', '점수', '맞힌 수', '걸린 시간(초)', '제출 시각']);
  setHead_(ensureSheet_(ss, '낭독', []), ['날짜', '이름', '핸드북', '범위', '파일 이름', '파일 링크', '길이(초)', '제출 시각']);
  setHead_(ensureSheet_(ss, '복습', []), ['이름', '핸드북', '문제 날짜', '문항 번호', '복습 횟수', '상태', '마지막 복습', '추가 시각']);
  // 드라이브 쓰기 권한 요청 + 폴더에 만들 수 있는지 확인 (확인용 폴더는 바로 휴지통으로)
  var t = readRoot_().createFolder('권한 확인용');
  t.setTrashed(true);
  Logger.log('드라이브 폴더 쓰기 확인 완료: ' + readRoot_().getName());
}

function setHead_(sh, head) {
  var w = Math.max(head.length, sh.getLastColumn ? sh.getLastColumn() : head.length);
  var row = head.slice(); while (row.length < w) row.push('');
  sh.getRange(1, 1, 1, w).setValues([row]).setFontWeight('bold');
  sh.setFrozenRows(1);
}

function readRoot_() {
  return DriveApp.getFolderById(READ_ROOT_ID);
}

function childFolder_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function ensureSheet_(ss, name, head) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  // 날짜·이름이 숫자/날짜로 바뀌지 않게 글자 형식으로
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
      case 'board': return out_(board_(p));
      case 'read': return out_(read_(p));
      case 'status': return out_(status_(p));
      case 'reviewDone': return out_(reviewDone_(p));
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

function cleanNick_(s) { return String(s || '').replace(/[\\\/:*?"<>|]/g, '').replace(/\s+/g, ' ').trim(); }

function members_() {
  var sh = SpreadsheetApp.getActive().getSheetByName('회원');
  var v = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < v.length; i++) if (v[i][0] !== '') list.push({ row: i + 1, nick: String(v[i][0]), hash: String(v[i][1]), book: String(v[i][2]) });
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
  if (!m) throw new Error('가입하지 않은 이름이에요. 처음이면 \'처음이에요\'에서 가입해 주세요.');
  if (m.hash !== hash_(m.nick, String(p.pin))) throw new Error('비밀번호가 맞지 않아요.');
  return m;
}

function signup_(p) {
  var nick = cleanNick_(p.nick), pin = String(p.pin || '');
  if (nick.length < 1 || nick.length > 10) throw new Error('이름은 1~10글자로 적어 주세요.');
  if (!/^\d{4}$/.test(pin)) throw new Error('비밀번호는 숫자 4자리예요.');
  if (BOOKS.indexOf(p.book) < 0) throw new Error('핸드북을 골라 주세요.');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (findMember_(nick)) throw new Error('이미 가입한 이름이에요. \'가입했어요\'에서 들어가 주세요. 같은 이름의 친구가 있으면 홍길동2처럼 적어 주세요.');
    SpreadsheetApp.getActive().getSheetByName('회원').appendRow([nick, hash_(nick, pin), p.book, new Date()]);
  } finally { lock.releaseLock(); }
  return { ok: true, nick: nick, book: p.book };
}

function login_(p) {
  var m = auth_(p);
  return { ok: true, nick: m.nick, book: m.book, today: today_() };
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
  addReview_(m, p.book || m.book, today, p.wrong);
  return status_(p, m);
}




/* 오늘 제출 명단: 그날 퀴즈를 풀었거나 낭독을 올린 사람 */
function board_(p) {
  var date = p.date || today_(), who = {};
  var get = function (n) { return who[n] || (who[n] = { nick: n, quiz: null, read: 0 }); };
  records_().forEach(function (r) {
    if (r.date !== date) return;
    var w = get(r.nick); if (w.quiz === null || r.score > w.quiz) w.quiz = r.score;
  });
  var sh = SpreadsheetApp.getActive().getSheetByName('낭독');
  if (sh) sh.getDataRange().getValues().slice(1).forEach(function (v) {
    var d = v[0] instanceof Date ? Utilities.formatDate(v[0], 'Asia/Seoul', 'yyyy-MM-dd') : String(v[0]);
    if (d === date && v[1] !== '') get(String(v[1])).read++;
  });
  var list = Object.keys(who).map(function (k) { return who[k]; })
    .sort(function (a, b) { return a.nick < b.nick ? -1 : a.nick > b.nick ? 1 : 0; });
  return { ok: true, date: date, today: today_(), list: list };
}

/* ---------- 낭독 챌린지 ---------- */
function readRecords_(nick) {
  var sh = SpreadsheetApp.getActive().getSheetByName('낭독');
  var v = sh.getDataRange().getValues(), list = [];
  for (var i = 1; i < v.length; i++) {
    if (v[i][0] === '' || String(v[i][1]) !== nick) continue;
    var d = v[i][0] instanceof Date ? Utilities.formatDate(v[i][0], 'Asia/Seoul', 'yyyy-MM-dd') : String(v[i][0]);
    list.push({ date: d, scope: String(v[i][3]), file: String(v[i][4]) });
  }
  return list;
}

function read_(p) {
  var m = auth_(p);
  if (!p.data) throw new Error('녹음 파일이 없어요.');
  var today = today_();
  if (today > END_DATE) throw new Error('낭독 챌린지 기간이 끝났어요.');
  var ext = String(p.ext || 'webm').replace(/[^a-z0-9]/gi, '').slice(0, 5) || 'webm';
  var bytes = Utilities.base64Decode(p.data);
  if (bytes.length > 30 * 1024 * 1024) throw new Error('파일이 너무 커요 (30MB까지).');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var folder = childFolder_(readRoot_(), m.nick);
    var sc = String(p.scope || '').replace(/\(모르는 것만\)/, '-모르는것만').replace(/·/g, '_').replace(/[\\\/:*?"<>|()\s]/g, '').slice(0, 30);
    var base = m.nick + '_낭독_' + (sc ? sc + '_' : '') + today, name = base + '.' + ext, n = 2;
    while (folder.getFilesByName(name).hasNext()) name = base + '_' + (n++) + '.' + ext;
    var file = folder.createFile(Utilities.newBlob(bytes, p.mime || 'audio/' + ext, name));
    SpreadsheetApp.getActive().getSheetByName('낭독').appendRow([
      today, m.nick, p.book || m.book, String(p.scope || ''), name, file.getUrl(), Math.round(Number(p.sec) || 0), new Date()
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
  return { ok: true, today: today_(), read: read, quiz: quiz, review: reviewRows_(m.nick).map(function (r) { return r.item; }) };
}

/* ---------- 틀린 문제 복습 ---------- */
var REVIEW_MAX = 3, REVIEW_TRIES = 3;

function reviewRows_(nick) {
  var sh = SpreadsheetApp.getActive().getSheetByName('복습');
  if (!sh) return [];
  var v = sh.getDataRange().getValues(), list = [];
  for (var i = 1; i < v.length; i++) {
    if (v[i][0] === '' || String(v[i][0]) !== nick) continue;
    var d = v[i][2] instanceof Date ? Utilities.formatDate(v[i][2], 'Asia/Seoul', 'yyyy-MM-dd') : String(v[i][2]);
    var last = v[i][6] instanceof Date ? Utilities.formatDate(v[i][6], 'Asia/Seoul', 'yyyy-MM-dd') : String(v[i][6] || '');
    list.push({ row: i + 1, item: { book: String(v[i][1]), date: d, k: Number(v[i][3]), tries: Number(v[i][4]) || 0, state: String(v[i][5]), last: last } });
  }
  return list;
}

/* 첫 풀이에서 틀린 문항 번호를 하루 최대 3개까지 남김 */
function addReview_(m, book, date, wrong) {
  if (!wrong || !wrong.length) return;
  var sh = SpreadsheetApp.getActive().getSheetByName('복습');
  if (!sh) return;
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var have = reviewRows_(m.nick).filter(function (r) { return r.item.book === book && r.item.date === date; });
    var room = REVIEW_MAX - have.length;
    wrong.map(Number).filter(function (k) { return k >= 0 && k <= 9 && Math.floor(k) === k; })
      .filter(function (k) { return !have.some(function (r) { return r.item.k === k; }); })
      .slice(0, Math.max(0, room))
      .forEach(function (k) { sh.appendRow([m.nick, book, date, k, 0, '남음', '', new Date()]); });
  } finally { lock.releaseLock(); }
}

/* 복습 결과: 맞히거나 3번 나오면 '통과' */
function reviewDone_(p) {
  var m = auth_(p), today = today_();
  var sh = SpreadsheetApp.getActive().getSheetByName('복습');
  var rows = reviewRows_(m.nick);
  (p.items || []).forEach(function (it) {
    var r = rows.filter(function (x) { return x.item.state === '남음' && x.item.book === it.book && x.item.date === it.date && x.item.k === Number(it.k); })[0];
    if (!r) return;
    var tries = r.item.tries + 1;
    sh.getRange(r.row, 5).setValue(tries);
    sh.getRange(r.row, 6).setValue(it.ok || tries >= REVIEW_TRIES ? '통과' : '남음');
    sh.getRange(r.row, 7).setValue(today);
    r.item.state = '';
  });
  return status_(p, m);
}
