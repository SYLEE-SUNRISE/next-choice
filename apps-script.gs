/**
 * The Next CHOIce 초대장 – 응답 저장용 Google Apps Script
 * 구글 시트 > 확장 프로그램 > Apps Script 에 이 내용을 그대로 붙여넣고 '웹 앱'으로 배포하세요.
 * - '참석회신' 탭: 참석 응답 (연락처 포함, 외부에 공개되지 않음)
 * - '한마디' 탭: 교수님께 한마디 (사이트에 표시됨). '표시' 칸을 N으로 바꾸면 사이트에서 숨겨집니다.
 */
const RSVP = { name: '참석회신', header: ['시각', '성함', '졸업 구분·연도', '참석 여부', '동반 인원', '연락처'] };
const NOTE = { name: '한마디', header: ['시각', '이름', '메시지', '표시'] };

function sheet_(t) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(t.name);
  if (!sh) { sh = ss.insertSheet(t.name); sh.appendRow(t.header); sh.setFrozenRows(1); }
  return sh;
}

// 수식으로 해석되지 않게 하고 길이 제한
function clean_(v, n) {
  let s = String(v == null ? '' : v).slice(0, n);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.type === 'rsvp') {
      sheet_(RSVP).appendRow([new Date(), clean_(d.name, 50), clean_(d.grad, 50), clean_(d.attend, 10), clean_(d.with, 10), clean_(d.phone, 30)]);
    } else if (d.type === 'note') {
      sheet_(NOTE).appendRow([new Date(), clean_(d.name, 50), clean_(d.text, 500), 'Y']);
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false });
  } finally {
    lock.releaseLock();
  }
}

// 사이트에는 '한마디'만 보냅니다 (참석회신·연락처는 보내지 않음)
function doGet() {
  const rows = sheet_(NOTE).getDataRange().getValues().slice(1)
    .filter(r => r[2] && String(r[3]).toUpperCase() !== 'N')
    .map(r => ({ name: String(r[1]), text: String(r[2]) }))
    .reverse();
  return json_({ notes: rows });
}

// 처음 한 번: 탭 두 개를 만들어 둡니다 (실행 ▶ 버튼으로 돌려도 되고, 안 돌려도 첫 응답 때 자동 생성)
function setup() { sheet_(RSVP); sheet_(NOTE); }
