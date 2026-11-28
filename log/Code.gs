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
 */
const TEACHER_PIN = '1234';
const INPUT_CODE = 'hanadul';

const SH = {
  students: ['반', '별명', '등록일'],
  checks: ['ID', '시각', '반', '별명', '단계', '영역', '탭', '놀이', '수준', '점수', '끝까지', '상태', '확인일', '교사 메모'],
  memos: ['시각', '반', '별명', '메모']
};

function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(SH).forEach(function (name) {
    let s = ss.getSheetByName(name);
    if (!s) s = ss.insertSheet(name);
    if (s.getLastRow() === 0) {
      s.appendRow(SH[name]);
      s.setFrozenRows(1);
      s.getRange(1, 1, 1, SH[name].length).setFontWeight('bold').setBackground('#FFF3C4');
    }
  });
}

function doGet() {
  return out_({ ok: true, app: '하나둘 기록장' });
}

function doPost(e) {
  let req = {};
  try { req = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, error: '요청 형식 오류' }); }
  const a = req.action;
  const isTeacher = String(req.pin || '') === String(TEACHER_PIN);
  const isInput = isTeacher || String(req.code || '') === String(INPUT_CODE);
  if (!isInput) return out_({ ok: false, error: '입력 코드가 맞지 않아요' });
  try {
    if (a === 'roster') return out_({ ok: true, students: rows_('students') });
    if (a === 'add') return out_(withLock_(function () { return addCheck_(req.entry); }));
    if (!isTeacher) return out_({ ok: false, error: '선생님 비밀번호가 필요해요' });
    if (a === 'login') return out_({ ok: true });
    if (a === 'all') return out_({ ok: true, students: rows_('students'), checks: rows_('checks'), memos: rows_('memos') });
    if (a === 'review') return out_(withLock_(function () { return review_(req.ids, req.status, req.note); }));
    if (a === 'memo') return out_(withLock_(function () { return memo_(req.cls, req.alias, req.text); }));
    if (a === 'addStudent') return out_(withLock_(function () { return addStudent_(req.cls, req.alias); }));
    if (a === 'removeStudent') return out_(withLock_(function () { return removeStudent_(req.cls, req.alias); }));
    return out_({ ok: false, error: '알 수 없는 요청' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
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
  const s = SpreadsheetApp.getActive().getSheetByName(name);
  if (!s) throw new Error('setup 을 먼저 실행해 주세요');
  return s;
}
function rows_(name) {
  const v = sheet_(name).getDataRange().getValues();
  const h = SH[name];
  return v.slice(1).filter(function (r) { return r.join('') !== ''; }).map(function (r) {
    const o = {};
    h.forEach(function (k, i) { o[k] = r[i] instanceof Date ? r[i].toISOString() : r[i]; });
    return o;
  });
}
function clean_(s, n) { return String(s == null ? '' : s).replace(/[\r\n\t]/g, ' ').slice(0, n || 60); }

function addCheck_(x) {
  if (!x) throw new Error('기록이 비었어요');
  const score = Number(x.score);
  if (!(score >= 1 && score <= 5)) throw new Error('점수는 1~5');
  const id = 'c' + Utilities.getUuid().slice(0, 8);
  sheet_('checks').appendRow([id, new Date(), clean_(x.cls), clean_(x.alias), clean_(x.stage, 10), clean_(x.dom, 20), clean_(x.tab, 30), clean_(x.act, 40), clean_(x.lv, 4), score, x.done ? 'O' : 'X', '대기', '', '']);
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
    const v = s.getDataRange().getValues();
    for (let i = v.length - 1; i >= 1; i--) {
      if (String(v[i][t[1]]) === cls && String(v[i][t[2]]) === alias) { s.deleteRow(i + 1); n++; }
    }
  });
  return { ok: true, n: n };
}
