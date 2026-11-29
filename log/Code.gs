/**
 * 하나둘 기록장 — Google Apps Script (학교 구글 계정의 스프레드시트에 붙여 넣어 사용)
 *
 * 1) 아래 두 값을 원하는 값으로 바꾸세요.
 *    - TEACHER_PIN : 선생님만 아는 비밀번호 (숫자 4~8자리 권장)
 *    - INPUT_CODE  : 지원인력이 입력할 때 쓰는 코드 (기록장 주소에 함께 들어가요)
 * 2) 메뉴의 [실행] ▶ setup 을 한 번 실행해 시트를 만드세요.
 * 3) [배포] → [새 배포] → 유형: 웹 앱, 실행 사용자: 나, 액세스 권한: 모든 사용자 → 배포 주소를 복사하세요.
 *
 * 학생은 실명 대신 별명으로만 등록하세요. 이 시트는 선생님 학교 계정에만 저장돼요.
 * 하나둘 수학 앱은 결과를 태블릿에만 남기고, 같은 태블릿에서 이 기록장을 열어 학생을 고를 때만 함께 보내요.
 * 예전 버전을 쓰던 시트라면 코드를 바꾼 뒤 setup 을 한 번 더 실행하고, [배포 관리]에서 새 버전으로 배포하세요.
 */
const TEACHER_PIN = '여기에_교사_비밀번호';
const INPUT_CODE = '여기에_입력_코드';

const SH = {
  students: ['반', '별명', '등록일'],
  checks: ['ID', '시각', '반', '별명', '단계', '영역', '탭', '놀이', '수준', '점수', '끝까지', '상태', '확인일', '교사 메모',
           '앱 문항', '앱 혼자 정답', '앱 도움 문항', '앱 틀린 횟수', '앱 걸린 시간(초)', '앱 도움 방식', '앱 기록 시각', '성취기준',
           '놀이 번호', '앱 정답 안내(관찰)'],
  memos: ['시각', '반', '별명', '메모'],
  feedback: ['시각', '종류', '작성자', '내용', '단계', '기기']
};

/**
 * 기록을 저장할 스프레드시트를 찾아요.
 * - 스프레드시트의 [확장 프로그램] → [Apps Script]로 만든 경우: 그 스프레드시트를 써요.
 * - script.google.com 에서 따로 만든 경우: setup 이 '하나둘 기록장 데이터' 스프레드시트를 새로 만들어 기억해요.
 */
function ss_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const active = SpreadsheetApp.getActive();
  if (active) return active;
  throw new Error('setup 을 먼저 실행해 주세요');
}

function setup() {
  const props = PropertiesService.getScriptProperties();
  let ss = null;
  if (props.getProperty('SHEET_ID')) ss = SpreadsheetApp.openById(props.getProperty('SHEET_ID'));
  if (!ss) ss = SpreadsheetApp.getActive();
  if (!ss) {
    ss = SpreadsheetApp.create('하나둘 기록장 데이터');
    props.setProperty('SHEET_ID', ss.getId());
  }
  Object.keys(SH).forEach(function (name) {
    let s = ss.getSheetByName(name);
    if (!s) s = ss.insertSheet(name);
    // 처음이면 머리줄을 만들고, 예전 시트면 새로 생긴 열 이름을 덧붙여요 (기존 기록은 그대로)
    if (s.getLastRow() === 0 || s.getLastColumn() < SH[name].length) {
      s.getRange(1, 1, 1, SH[name].length).setValues([SH[name]]);
      s.setFrozenRows(1);
      s.getRange(1, 1, 1, SH[name].length).setFontWeight('bold').setBackground('#FFF3C4');
    }
  });
  const blank = ss.getSheetByName('Sheet1') || ss.getSheetByName('시트1');
  if (blank && ss.getSheets().length > 1 && blank.getLastRow() === 0) ss.deleteSheet(blank);
  MailApp.getRemainingDailyQuota(); // 피드백 메일 보내기 권한을 이때 허락받아요
  Logger.log('기록이 저장되는 스프레드시트: ' + ss.getUrl());
}

function doGet() {
  return out_({ ok: true, app: '하나둘 기록장' });
}

function doPost(e) {
  let req = {};
  try { req = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, error: '요청 형식 오류' }); }
  const a = req.action;
  // 하나둘 수학 첫 화면의 피드백: 입력 코드 없이 받아서 메일로 보내요 (학생 정보는 받지 않음)
  if (a === 'feedback') { try { return out_(withLock_(function () { return feedback_(req); })); } catch (err) { return out_({ ok: false, error: String(err).replace(/^Error: /, '') }); } }
  const isTeacher = String(req.pin || '') === String(TEACHER_PIN);
  const isInput = isTeacher || String(req.code || '') === String(INPUT_CODE);
  if (!isInput) return out_({ ok: false, error: '입력 코드가 맞지 않아요' });
  try {
    if (a === 'roster') return out_({ ok: true, students: rows_('students') });
    if (a === 'add') return out_(withLock_(function () { return addCheck_(req.entry); }));
    if (!isTeacher) return out_({ ok: false, error: '선생님 비밀번호가 필요해요' });
    if (a === 'login') return out_({ ok: true });
    if (a === 'all') return out_({ ok: true, url: ss_().getUrl() + '#gid=' + sheet_('students').getSheetId(), students: rows_('students'), checks: rows_('checks'), memos: rows_('memos') });
    if (a === 'review') return out_(withLock_(function () { return review_(req.ids, req.status, req.note); }));
    if (a === 'memo') return out_(withLock_(function () { return memo_(req.cls, req.alias, req.text); }));
    if (a === 'addStudent') return out_(withLock_(function () { return addStudent_(req.cls, req.alias); }));
    if (a === 'removeStudent') return out_(withLock_(function () { return removeStudent_(req.cls, req.alias); }));
    return out_({ ok: false, error: '알 수 없는 요청' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

const FEEDBACK_TO = 'mrssam@naver.com';
function feedback_(x) {
  const TYPES = ['오류', '수정보완', '기타'];
  const type = TYPES.indexOf(x.type) >= 0 ? x.type : '';
  const author = clean_(x.author, 40);
  const text = String(x.text == null ? '' : x.text).replace(/\r/g, '').slice(0, 2000).trim();
  if (!type) throw new Error('글의 종류를 골라 주세요');
  if (!author) throw new Error('작성자를 적어 주세요');
  if (text.length < 2) throw new Error('내용을 적어 주세요');
  // 너무 많이 들어오면 잠시 막아요 (10분에 20건)
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get('fb') || 0);
  if (n >= 20) throw new Error('잠시 뒤에 다시 보내 주세요');
  cache.put('fb', String(n + 1), 600);
  const m = x.meta || {};
  const meta = '단계: ' + clean_(m.stage, 20) + ' / 화면: ' + clean_(m.screen, 60) + ' / 주소: ' + clean_(m.url, 120) + '\n기기: ' + clean_(m.ua, 300);
  sheet_('feedback').appendRow([new Date(), type, author, text, clean_(m.stage, 20), clean_(m.ua, 300)]);
  MailApp.sendEmail({
    to: FEEDBACK_TO,
    subject: '[하나둘 수학 피드백] ' + type + ' - ' + author,
    body: '종류: ' + type + '\n작성자: ' + author + '\n\n' + text + '\n\n----\n' + meta + '\n보낸 시각: ' + new Date().toLocaleString('ko-KR', { timeZone: 'Asia/Seoul' }),
    name: '하나둘 수학 피드백'
  });
  return { ok: true };
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function sheet_(name) {
  const ss = ss_();
  let s = ss.getSheetByName(name);
  if (!s && SH[name]) { s = ss.insertSheet(name); s.appendRow(SH[name]); s.setFrozenRows(1); s.getRange(1, 1, 1, SH[name].length).setFontWeight('bold').setBackground('#FFF3C4'); }
  if (!s) throw new Error('setup 을 먼저 실행해 주세요');
  return s;
}
function rows_(name) {
  const rng = sheet_(name).getDataRange();
  // 학생 명단은 화면에 보이는 글자 그대로 읽어요 (2-1 이 날짜로 바뀌어도 '2-1'로 읽음)
  const v = name === 'students' ? rng.getDisplayValues() : rng.getValues();
  const h = SH[name];
  let lastCls = '';
  return v.slice(1).filter(function (r) { return r.join('') !== ''; }).map(function (r) {
    const o = {};
    h.forEach(function (k, i) { o[k] = r[i] instanceof Date ? r[i].toISOString() : (name === 'students' ? String(r[i]).trim() : r[i]); });
    // 반 칸이 비어 있으면 바로 위 학생의 반으로 봐요 (같은 반을 한 번만 적은 경우)
    if (name === 'students') { if (o['반']) lastCls = o['반']; else o['반'] = lastCls; }
    return o;
  }).filter(function (o) { return name !== 'students' || (o['반'] && o['별명']); });
}
function clean_(s, n) { return String(s == null ? '' : s).replace(/[\r\n\t]/g, ' ').slice(0, n || 60); }

function addCheck_(x) {
  if (!x) throw new Error('기록이 비었어요');
  const r = x.app || null;
  const SPECIAL = ['확인 못함', '수행 못함'];
  const score = SPECIAL.indexOf(x.score) >= 0 ? x.score : Number(x.score || 0);
  if (!(score >= 1 && score <= 5) && SPECIAL.indexOf(score) < 0 && !(score === 0 && r)) throw new Error('도움 단계를 골라 주세요');
  const DONE = ['O', 'X', '시작 못함', '확인 못함'];
  const done = DONE.indexOf(x.done) >= 0 ? x.done : (x.done === true ? 'O' : 'X');
  const AH = ['안내 없음', '다시 듣기', '반짝임·손가락', '그 밖의 안내', '확인 못함'];
  const ah = AH.indexOf(x.apphelp) >= 0 ? x.apphelp : '';
  const aid = /^[12]-\d{3}$/.test(String(x.aid || '')) ? x.aid : '';
  const ok = rows_('students').some(function (s) { return s['반'] === clean_(x.cls) && s['별명'] === clean_(x.alias); });
  if (!ok) throw new Error('등록되지 않은 학생이에요');
  const n = function (v) { v = Number(v); return isFinite(v) && v >= 0 ? Math.min(v, 9999) : ''; };
  const id = 'c' + Utilities.getUuid().slice(0, 8);
  const app = r ? [n(r.n), n(r.indep), n(r.helped), n(r.miss), n(r.sec), clean_(r.prompt, 10), r.t ? new Date(Number(r.t)) : '', clean_(r.code, 40)] : ['', '', '', '', '', '', '', clean_(x.code, 40)];
  sheet_('checks').appendRow([id, new Date(), clean_(x.cls), clean_(x.alias), clean_(x.stage, 10), clean_(x.dom, 20), clean_(x.tab, 30), clean_(x.act, 40), clean_(x.lv, 4), score || '', done, '대기', '', ''].concat(app, [aid, ah]));
  return { ok: true, id: id };
}
function review_(ids, status, note) {
  if (['반영', '보류', '대기'].indexOf(status) < 0) throw new Error('상태 오류');
  const s = sheet_('checks');
  const v = s.getDataRange().getValues();
  let n = 0;
  for (let i = 1; i < v.length; i++) {
    if ((ids || []).indexOf(String(v[i][0])) >= 0) {
      s.getRange(i + 1, 12, 1, 2).setValues([[status, new Date()]]);
      if (note != null) s.getRange(i + 1, 14).setValue(clean_(note, 200));
      n++;
    }
  }
  return { ok: true, n: n };
}
function memo_(cls, alias, text) {
  sheet_('memos').appendRow([new Date(), clean_(cls), clean_(alias), clean_(text, 1000)]);
  return { ok: true };
}
function addStudent_(cls, alias) {
  cls = clean_(cls); alias = clean_(alias, 20);
  if (!cls || !alias) throw new Error('반과 별명을 입력해 주세요');
  const ex = rows_('students').some(function (r) { return r['반'] === cls && r['별명'] === alias; });
  if (ex) throw new Error('이미 있는 별명이에요');
  sheet_('students').appendRow([cls, alias, new Date()]);
  return { ok: true };
}
/** 학생(별명)과 그 학생의 모든 체크·메모를 지워요 (열람·삭제 요청 대응) */
function removeStudent_(cls, alias) {
  let n = 0;
  [['students', 0, 1], ['checks', 2, 3], ['memos', 1, 2]].forEach(function (t) {
    const s = sheet_(t[0]);
    const v = s.getDataRange().getDisplayValues();
    if (t[0] === 'students') { let last = ''; for (let i = 1; i < v.length; i++) { if (String(v[i][0]).trim()) last = String(v[i][0]).trim(); else v[i][0] = last; } }
    for (let i = v.length - 1; i >= 1; i--) {
      if (String(v[i][t[1]]).trim() === cls && String(v[i][t[2]]).trim() === alias) { s.deleteRow(i + 1); n++; }
    }
  });
  return { ok: true, n: n };
}
