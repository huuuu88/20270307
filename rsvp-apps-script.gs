/**
 * 모바일 청첩장 참석 여부 + 방명록 → 구글 시트 기록용 Apps Script
 *
 * 사용법
 * 1. 구글 드라이브의 '청첩장 참석여부' 시트를 열고, 메뉴 [확장 프로그램] → [Apps Script] 를 엽니다.
 * 2. 열린 편집기의 내용을 모두 지우고, 이 파일 내용을 통째로 붙여 넣은 뒤 저장(Ctrl+S)합니다.
 * 3. 이미 배포해 둔 상태라면:
 *      오른쪽 위 [배포] → [배포 관리] → 연필(수정) → 버전 '새 버전' 선택 → [배포]
 *    (처음 배포라면 [배포] → [새 배포] → 웹 앱 → 실행: 나 / 액세스: 모든 사용자 → [배포])
 *
 * - 참석 여부 응답은 '참석여부' 탭에 쌓입니다.
 * - 방명록 글은 '방명록' 탭에 자동으로 만들어져 쌓이며, 청첩장 접속 시 모든 하객에게 공유됩니다.
 */

var SHEET_NAME = '참석여부';
var HEADERS = ['보낸 시각', '성함', '참석 여부', '구분', '인원', '식사'];

var GB_SHEET = '방명록';
var GB_HEADERS = ['보낸 시각', '닉네임', '메시지'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = JSON.parse(e.postData.contents || '{}');
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // 방명록 저장
    if (d.type === 'guestbook') {
      var name = clean(d.name, 20);
      var msg = cleanMsg(d.message, 200);
      if (!name || !msg) return json({ ok: false });
      var gsh = ss.getSheetByName(GB_SHEET) || ss.insertSheet(GB_SHEET);
      if (gsh.getLastRow() === 0) {
        gsh.appendRow(GB_HEADERS);
        gsh.setFrozenRows(1);
        gsh.getRange(1, 1, 1, GB_HEADERS.length).setFontWeight('bold');
      }
      gsh.appendRow([new Date(), name, msg]);
      return json({ ok: true });
    }

    // 참석 여부(RSVP) 저장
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

// 방명록 목록 조회 (?type=guestbook) 및 연결 확인용
function doGet(e) {
  if (e && e.parameter && e.parameter.type === 'guestbook') {
    try {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var gsh = ss.getSheetByName(GB_SHEET);
      if (!gsh || gsh.getLastRow() <= 1) return json({ ok: true, list: [] });
      var rows = gsh.getRange(2, 1, gsh.getLastRow() - 1, 3).getValues();
      var list = [];
      for (var i = rows.length - 1; i >= 0; i--) {
        var r = rows[i];
        if (!r[1] && !r[2]) continue;
        var dt = r[0] instanceof Date
          ? Utilities.formatDate(r[0], 'Asia/Seoul', 'yyyy.MM.dd')
          : String(r[0] || '').slice(0, 10);
        list.push({ date: dt, name: String(r[1] || ''), message: String(r[2] || '') });
      }
      return json({ ok: true, list: list });
    } catch (err) {
      return json({ ok: false, list: [] });
    }
  }
  return json({ ok: true, msg: 'RSVP & Guestbook endpoint is running' });
}

// 수식으로 해석되지 않게 막고, 길이 제한
function clean(v, max) {
  var s = String(v == null ? '' : v).replace(/[\r\n\t]/g, ' ').trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function cleanMsg(v, max) {
  var s = String(v == null ? '' : v).replace(/\t/g, ' ').replace(/\r\n?/g, '\n').trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function pick(v, allowed) {
  return allowed.indexOf(v) >= 0 ? v : '';
}
function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
