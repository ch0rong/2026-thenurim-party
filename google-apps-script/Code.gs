/**
 * 2026 네트워킹 파티 <응답하라 더 누림> 참석 여부 회신 수집 스크립트
 * 기록 순서: [제출일시, 기관/단체명, 인원수, 참석 구분, 식사 여부]
 * 구글 스프레드시트: 확장 프로그램 > Apps Script 에 붙여넣고 웹 앱으로 배포하세요.
 */

// 비워두면 스프레드시트의 첫 번째 시트에 자동 저장됩니다.
// 특정 시트 탭에만 저장하려면 시트 이름을 입력하세요. (예: '참석회신')
const SHEET_NAME = '';
const HEADERS = ['제출일시', '기관/단체명', '인원수', '참석 구분', '식사 여부'];
const ALLOWED_ATTENDANCE_TYPES = ['1부만 참석', '1·2부 모두 참석', '불참'];

/**
 * 배포 상태 확인용 GET 엔드포인트 (브라우저에서 웹 앱 URL 접속 시 확인 가능)
 */
function doGet() {
  return createJsonResponse({
    result: 'ok',
    message: '2026 응답하라 더 누림 참석 회신 API가 정상 작동 중입니다.'
  });
}

/**
 * 프론트엔드 fetch(POST) 요청을 받아 스프레드시트에 한 줄씩 자동 기록합니다.
 */
function doPost(e) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const data = parseRequestData(e);
    const organization = String(data.organization || '').trim();
    const rawAttendance = String(data.attendanceType || '').trim();
    const attendanceType = rawAttendance === '12부 모두 참석' ? '1·2부 모두 참석' : rawAttendance;
    const isAbsent = attendanceType === '불참';

    if (!organization) {
      return createJsonResponse({
        result: 'error',
        message: '기관/단체명을 입력해 주세요.'
      });
    }

    if (ALLOWED_ATTENDANCE_TYPES.indexOf(attendanceType) === -1) {
      return createJsonResponse({
        result: 'error',
        message: '참석 구분을 올바르게 선택해 주세요.'
      });
    }

    const headcount = isAbsent ? 0 : Number(data.headcount);
    if (!isAbsent && (!Number.isInteger(headcount) || headcount < 1)) {
      return createJsonResponse({
        result: 'error',
        message: '인원수는 1명 이상의 숫자여야 합니다.'
      });
    }

    const meal = isAbsent ? '미참석' : normalizeMealValue(data.meal);

    const sheet = getTargetSheet();
    ensureHeaderRow(sheet);

    // 기록 시점의 한국 시간(KST) 기준 YYYY-MM-DD HH:mm:ss 자동 생성
    const submittedAt = Utilities.formatDate(
      new Date(),
      'Asia/Seoul',
      'yyyy-MM-dd HH:mm:ss'
    );

    // [제출일시, 기관/단체명, 인원수, 참석 구분, 식사 여부] 순서로 기록
    sheet.appendRow([
      submittedAt,
      sanitizeCellValue(organization),
      headcount,
      attendanceType,
      meal
    ]);

    return createJsonResponse({
      result: 'success',
      data: {
        submittedAt: submittedAt,
        organization: organization,
        headcount: headcount,
        attendanceType: attendanceType,
        meal: meal
      }
    });
  } catch (err) {
    return createJsonResponse({
      result: 'error',
      message: err && err.message ? err.message : '데이터 저장 중 오류가 발생했습니다.'
    });
  } finally {
    lock.releaseLock();
  }
}

/**
 * 요청 본문(JSON 문자열 또는 form parameter) 파싱
 */
function parseRequestData(e) {
  if (e && e.postData && e.postData.contents) {
    try {
      return JSON.parse(e.postData.contents);
    } catch (parseErr) {
      // JSON이 아닌 경우 form parameter로 폴백
    }
  }
  return (e && e.parameter) ? e.parameter : {};
}

/**
 * 식사 여부 값 정규화 ('참석' / '미참석')
 */
function normalizeMealValue(value) {
  if (value === true || value === 'true' || value === '참석' || value === 'O' || value === 'Y') {
    return '참석';
  }
  return '미참석';
}

/**
 * 스프레드시트 수식 인젝션 방지
 */
function sanitizeCellValue(value) {
  if (/^[=+\-@\t\r]/.test(value)) {
    return "'" + value;
  }
  return value;
}

/**
 * 저장 대상 시트 가져오기
 */
function getTargetSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (SHEET_NAME) {
    return ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  }
  return ss.getSheets()[0];
}

/**
 * 첫 행이 비어 있으면 헤더 자동 생성 및 서식 적용
 */
function ensureHeaderRow(sheet) {
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange
      .setFontWeight('bold')
      .setBackground('#e3f2f7')
      .setFontColor('#1d3557')
      .setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 165); // 제출일시
    sheet.setColumnWidth(2, 220); // 기관/단체명
    sheet.setColumnWidth(3, 90);  // 인원수
    sheet.setColumnWidth(4, 130); // 참석 구분
    sheet.setColumnWidth(5, 95);  // 식사 여부
  }
}

/**
 * JSON 응답 생성
 */
function createJsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
