/**
 * The Next CHOIce 초대장 – 응답 저장용 Google Apps Script
 * 구글 시트 > 확장 프로그램 > Apps Script 에 이 내용을 그대로 붙여넣고 '웹 앱'으로 배포하세요.
 * - '참석회신' 탭: 참석 응답 (연락처 포함, 외부에 공개되지 않음)
 * - '한마디' 탭: 교수님께 한마디 (사이트에 표시됨). '표시' 칸을 N으로 바꾸면 사이트에서 숨겨집니다.
 * - '증명사진' 탭: 보내 주신 사진 목록과 링크. 사진 파일은 구글 드라이브의 '졸업생 증명사진' 폴더에 저장되며 사이트에는 표시되지 않습니다.
 * 처음 한 번 setup 을 실행해 권한을 허용한 뒤, '배포 관리 > 수정 > 새 버전'으로 다시 배포하세요.
 */
const RSVP = { name: '참석회신', header: ['시각', '성함', '졸업 구분·연도', '참석 여부', '동반 인원', '연락처'] };
const NOTE = { name: '한마디', header: ['시각', '이름', '메시지', '표시'] };
const PHOTO = { name: '증명사진', header: ['시각', '이름', '졸업 구분, 연도', '파일명', '사진 링크'] };
const PHOTO_FOLDER = '졸업생 증명사진';
const PHOTO_MAX_BYTES = 12 * 1024 * 1024; // 한 장 최대 12MB
const PHOTO_MAX_COUNT = 1000;             // 장난 업로드 방지용 전체 한도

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

function folder_() {
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('PHOTO_FOLDER_ID');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (err) {} }
  const f = DriveApp.createFolder(PHOTO_FOLDER);
  p.setProperty('PHOTO_FOLDER_ID', f.getId());
  return f;
}

// 증명사진 저장: JPG, PNG 만 받습니다
function savePhoto_(d) {
  const name = String(d.name || '').trim().slice(0, 50), data = String(d.data || '');
  if (!name || !data || data.length > PHOTO_MAX_BYTES * 1.4) return { ok: false };
  const b = Utilities.base64Decode(data), at = i => b[i] & 0xff;
  const jpg = at(0) === 0xff && at(1) === 0xd8, png = at(0) === 0x89 && at(1) === 0x50 && at(2) === 0x4e;
  if (b.length > PHOTO_MAX_BYTES || !(jpg || png)) return { ok: false };
  const sh = sheet_(PHOTO);
  if (sh.getLastRow() > PHOTO_MAX_COUNT) return { ok: false };
  const grad = String(d.grad || '').trim().slice(0, 50);
  const stamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'MMdd-HHmmss');
  const file = [name, grad, stamp].filter(String).join('_').replace(/[\\/:*?"<>|\r\n]/g, ' ') + (jpg ? '.jpg' : '.png');
  const f = folder_().createFile(Utilities.newBlob(b, jpg ? 'image/jpeg' : 'image/png', file));
  sh.appendRow([new Date(), clean_(name, 50), clean_(grad, 50), clean_(file, 150), f.getUrl()]);
  return { ok: true, saved: 'photo' };
}

function doPost(e) {
  let p = null;
  try { p = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false }); }
  if (p.type === 'photo') {
    try { return json_(savePhoto_(p)); } catch (err) { return json_({ ok: false }); }
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = p;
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
  return json_({ notes: rows, photo: true });
}

// 처음 한 번 실행하세요 (위쪽에서 setup 선택 후 '실행'): 탭과 드라이브 폴더를 만들고 권한을 허용합니다
function setup() { sheet_(RSVP); sheet_(NOTE); sheet_(PHOTO); Logger.log('사진 폴더: ' + folder_().getUrl()); }
