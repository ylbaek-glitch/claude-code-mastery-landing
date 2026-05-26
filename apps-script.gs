/**
 * 클로드 코드 완전 정복 — 수강 신청 Apps Script
 *
 * 설치 방법:
 *  1) 새 Google 스프레드시트 생성
 *  2) 메뉴: 확장 프로그램(Extensions) → Apps Script
 *  3) 기본 Code.gs 내용을 모두 지우고 이 파일 전체를 붙여넣기
 *  4) 저장 후 메뉴: 배포(Deploy) → 새 배포(New deployment)
 *  5) 톱니바퀴 > "웹 앱(Web app)" 선택
 *  6) 설명: "수강신청 수신용"
 *     - 다음 사용자로 실행: "나(소유자)"
 *     - 액세스 권한: "모든 사용자(Anyone)"
 *  7) [배포] 클릭 → 권한 승인
 *  8) 발급된 "웹 앱 URL"을 복사하여
 *     index.html 의 const APPLY_ENDPOINT 에 붙여넣기
 *
 * 컬럼이 자동 생성됩니다(시트가 비어있을 때만):
 *   신청일시 | 강의명 | 이름 | 이메일 | 연락처 | 마케팅수신동의 | 신청번호 | UserAgent
 */

const SHEET_NAME = '수강신청';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const data = JSON.parse(e.postData.contents || '{}');

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow([
        '신청일시', '강의명', '이름', '이메일',
        '연락처', '마케팅수신동의', '신청번호', 'UserAgent'
      ]);
      sheet.getRange('A1:H1')
        .setFontWeight('bold')
        .setBackground('#1a1d23')
        .setFontColor('#ee6e3d');
      sheet.setFrozenRows(1);
      sheet.setColumnWidths(1, 8, 140);
    }

    const now = new Date();
    const applyId = 'JB' +
      Utilities.formatDate(now, 'GMT+9', 'yyMMdd') + '-' +
      Utilities.formatDate(now, 'GMT+9', 'HHmm') +
      Math.floor(Math.random() * 90 + 10);

    sheet.appendRow([
      Utilities.formatDate(now, 'GMT+9', 'yyyy-MM-dd HH:mm:ss'),
      data.course || '',
      data.name   || '',
      data.email  || '',
      data.phone  || '',
      data.consent ? 'Y' : 'N',
      applyId,
      data.userAgent || ''
    ]);

    return jsonOut({ ok: true, id: applyId });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// 헬스 체크 — 브라우저에서 직접 URL 열어 OK 가 보이면 배포 정상.
function doGet() {
  return ContentService
    .createTextOutput('OK · 수강신청 수신용 엔드포인트')
    .setMimeType(ContentService.MimeType.TEXT);
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
