/**
 * 학생 상담 신청 — Google Apps Script
 *
 * 하는 일
 *  학생이 웹페이지에서 보낸 상담 신청을 '학생상담' 스프레드시트의
 *  '상담신청' 시트에 한 줄씩 저장합니다.
 *
 * 사용법은 Apps-2/README.md 를 참고하세요.
 */

// 선생님 구글 드라이브에 만들어 둔 '학생상담' 스프레드시트 ID
// (주소 https://docs.google.com/spreadsheets/d/<여기>/edit 부분)
const SPREADSHEET_ID = '1voYpgAcWTv9agG4F29vqy_CYApAj_Q0jfSjRQwTxwwU';
const SHEET_NAME = '상담신청';
const HEADERS = ['제출일시', '학년', '반', '번호', '이름', '상담희망날짜', '희망교시', '상담내용', '처리상태'];

/** 처음 한 번 직접 실행: 권한을 승인하고 시트 머리글을 꾸밉니다. */
function setup() {
  const sheet = getSheet_();
  formatSheet_(sheet);
  Logger.log('학생상담 스프레드시트: ' + sheet.getParent().getUrl());
}

/** 학생 페이지에서 보낸 신청을 받습니다. */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000); // 여러 학생이 동시에 보내도 줄이 섞이지 않도록

    const p = (e && e.parameter) || {};
    const grade = toInt_(p.grade, 1, 3);
    const klass = toInt_(p['class'], 1, 7);
    const number = toInt_(p.number, 1, 32);
    const period = toInt_(p.period, 1, 9);
    const name = clean_(p.name, 20);
    const date = String(p.date || '').trim();
    const content = clean_(p.content, 1000);

    if (!grade || !klass || !number || !period || !name || !content ||
        !/^\d{4}-\d{2}-\d{2}$/.test(date)) {
      return json_({ ok: false, error: '입력값이 올바르지 않습니다.' });
    }

    const sheet = getSheet_();
    const tz = Session.getScriptTimeZone() || 'Asia/Seoul';
    const now = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

    sheet.appendRow([now, grade, klass, number, name, date, period + '교시', content, '대기']);
    const row = sheet.getLastRow();
    sheet.getRange(row, 6).setNumberFormat('@').setValue(date); // 날짜를 글자 그대로 보관
    sheet.getRange(row, 8).setWrap(true);
    sheet.getRange(row, 9).setBackground('#FFF1D6');

    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/** 웹앱 주소를 브라우저로 열었을 때 상태 확인용 */
function doGet() {
  return json_({ ok: true, message: '학생 상담 신청 서버가 동작 중입니다.' });
}

// ---------- 내부 함수 ----------

function getSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    // 처음에는 첫 번째 시트의 이름을 바꿔 사용합니다.
    sheet = ss.getSheets()[0];
    sheet.setName(SHEET_NAME);
    formatSheet_(sheet);
  }
  return sheet;
}

function formatSheet_(sheet) {
  sheet.getRange(1, 1, 1, HEADERS.length)
    .setValues([HEADERS])
    .setFontWeight('bold')
    .setBackground('#E07A5F')
    .setFontColor('#FFFFFF')
    .setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
  const widths = [150, 50, 50, 50, 90, 110, 80, 420, 80];
  widths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  sheet.getRange(2, 2, sheet.getMaxRows() - 1, 3).setHorizontalAlignment('center');
  sheet.getRange(2, 6, sheet.getMaxRows() - 1, 2).setHorizontalAlignment('center');
  sheet.getRange(2, 9, sheet.getMaxRows() - 1, 1)
    .setHorizontalAlignment('center')
    .setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(['대기', '일정확정', '상담완료', '취소'], true).build());
}

function toInt_(v, min, max) {
  const n = parseInt(v, 10);
  return n >= min && n <= max ? n : null;
}

function clean_(v, maxLen) {
  let s = String(v || '').trim().slice(0, maxLen);
  // 시트 수식으로 해석되지 않도록 방지
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
