/**
 * 모바일 청첩장 참석 여부 → 구글 시트 기록용 Apps Script
 *
 * 사용법 (한 번만 하면 됩니다)
 * 1. 구글 드라이브의 '청첩장 참석여부' 시트를 열고, 메뉴 [확장 프로그램] → [Apps Script] 를 엽니다.
 * 2. 열린 편집기의 내용을 모두 지우고, 이 파일 내용을 통째로 붙여 넣은 뒤 저장(Ctrl+S)합니다.
 * 3. 오른쪽 위 [배포] → [새 배포] → 톱니바퀴에서 [웹 앱] 선택
 *      - 다음 사용자 인증 정보로 실행: 나
 *      - 액세스 권한이 있는 사용자: 모든 사용자
 *    → [배포] → 권한 승인(내 구글 계정) → 나오는 '웹 앱 URL'(https://script.google.com/macros/s/.../exec)을 복사합니다.
 * 4. 그 URL을 Claude에게 알려 주면 청첩장에 연결해 줍니다.
 *
 * 응답은 이 시트의 첫 번째 탭에 한 줄씩 쌓입니다.
 * 코드를 고친 뒤에는 [배포] → [배포 관리] → 연필 → 버전 '새 버전' → [배포] 를 해야 반영됩니다.
 */

var SHEET_NAME = '참석여부';
var HEADERS = ['보낸 시각', '성함', '참석 여부', '구분', '인원', '식사'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = JSON.parse(e.postData.contents || '{}');
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    // '참석여부' 탭이 없으면 첫 번째 탭에 기록합니다
    var sh = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    }
    var count = Math.max(1, Math.min(10, parseInt(d.count, 10) || 1));
    sh.appendRow([
      new Date(),
      clean(d.name, 20),
      pick(d.attend, ['참석', '불참']),
      pick(d.side, ['신랑측', '신부측']),
      count,
      pick(d.meal, ['예정', '안 함', '미정'])
    ]);
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false });
  } finally {
    lock.releaseLock();
  }
}

// 주소창으로 열었을 때 연결 확인용
function doGet() {
  return json({ ok: true, msg: 'RSVP endpoint is running' });
}

// 수식으로 해석되지 않게 막고, 길이 제한
function clean(v, max) {
  var s = String(v == null ? '' : v).replace(/[\r\n\t]/g, ' ').trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function pick(v, allowed) {
  return allowed.indexOf(v) >= 0 ? v : '';
}
function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
