/**
 * 하나둘 수학 피드백 전용 Apps Script
 *
 * - 하나둘 수학 첫 화면의 [피드백]에서 보낸 글을 선생님 메일로 전달해요.
 * - 시트나 드라이브에 저장하지 않아요. 메일만 보내요.
 * - 받는 메일 주소는 아래 FEEDBACK_TO 예요. 스크립트 속성 FEEDBACK_TO 를 넣으면 그 주소가 먼저 쓰여요.
 *
 * 설정 방법
 * 1. script.google.com 에서 새 프로젝트를 만들고 이 코드를 붙여 넣어요.
 * 2. (받는 주소를 바꿀 때만) [프로젝트 설정] → [스크립트 속성]에 FEEDBACK_TO 를 넣어요.
 * 3. 함수 목록에서 authorize 를 골라 한 번 실행하고, 메일 보내기 권한을 허용해요.
 * 4. [배포] → [새 배포] → 유형: 웹 앱, 실행: 나, 액세스: 모든 사용자 로 배포해요.
 * 5. 나온 웹 앱 주소(…/exec)를 하나둘 수학 index.html 의 FB_API 에 넣어요.
 *    코드를 고칠 때는 [배포 관리] → 연필 → 버전: 새 버전 으로 배포하면 주소가 그대로예요.
 */

const FEEDBACK_TO = 'mrssam@naver.com';   // 피드백을 받을 메일 주소
const TYPES = ['오류', '수정보완', '기타'];
const MAX_TEXT = 2000;     // 내용 글자 수 제한
const MAX_AUTHOR = 40;     // 작성자 글자 수 제한
const LIMIT = 20;          // 10분에 받을 수 있는 최대 건수
const WINDOW_SEC = 600;

function doPost(e) {
  let req = {};
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return out_({ ok: false, error: '요청 형식 오류' }); }
  if (req.action !== 'feedback') return out_({ ok: false, error: '알 수 없는 요청' });
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    return out_(send_(req));
  } catch (err) {
    return out_({ ok: false, error: String(err).replace(/^Error: /, '') });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function doGet() {
  return out_({ ok: true, service: '하나둘 수학 피드백' });
}

function send_(x) {
  const to = PropertiesService.getScriptProperties().getProperty('FEEDBACK_TO') || FEEDBACK_TO;
  const type = TYPES.indexOf(x.type) >= 0 ? x.type : '';
  const author = line_(x.author, MAX_AUTHOR);
  const text = String(x.text == null ? '' : x.text).replace(/\r/g, '').slice(0, MAX_TEXT).trim();
  if (!type) throw new Error('글의 종류를 골라 주세요');
  if (!author) throw new Error('작성자를 적어 주세요');
  if (text.length < 2) throw new Error('내용을 적어 주세요');

  // 너무 많이 들어오면 잠시 막아요 (10분에 20건)
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get('fb') || 0);
  if (n >= LIMIT) throw new Error('잠시 뒤에 다시 보내 주세요');
  cache.put('fb', String(n + 1), WINDOW_SEC);

  const m = x.meta || {};
  const meta = '단계: ' + line_(m.stage, 20) + ' / 화면: ' + line_(m.screen, 60) + '\n기기: ' + line_(m.ua, 300);
  MailApp.sendEmail({
    to: to,
    subject: '[하나둘 수학 피드백] ' + type + ' - ' + author,
    body: '종류: ' + type + '\n작성자: ' + author + '\n\n' + text + '\n\n----\n' + meta +
      '\n보낸 시각: ' + new Date().toLocaleString('ko-KR', { timeZone: 'Asia/Seoul' }),
    name: '하나둘 수학 피드백'
  });
  return { ok: true };
}

/** 처음 한 번 실행해서 메일 보내기 권한을 허용해요 */
function authorize() {
  Logger.log('오늘 보낼 수 있는 메일: ' + MailApp.getRemainingDailyQuota() + '건');
  Logger.log('받는 메일 주소: ' + (PropertiesService.getScriptProperties().getProperty('FEEDBACK_TO') || FEEDBACK_TO));
}

function line_(s, n) { return String(s == null ? '' : s).replace(/[\r\n\t]/g, ' ').slice(0, n).trim(); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
