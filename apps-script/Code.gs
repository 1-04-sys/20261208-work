/**
 * 마음챙김 · 오늘의 기분 — Google Apps Script
 *
 * 하는 일
 *  1) 선생님 구글 드라이브에 '마음챙김' 스프레드시트를 (없으면) 자동으로 만듭니다.
 *  2) 학생이 웹페이지에서 보낸 기분 데이터를 '기분기록' 시트에 한 줄씩 저장합니다.
 *
 * 사용법은 저장소의 README.md 를 참고하세요.
 */

const SPREADSHEET_NAME = '마음챙김';
const SHEET_NAME = '기분기록';
const HEADERS = ['제출 시각', '날짜', '학년', '반', '번호', '이름', '기분', '이유'];

// 기분별 셀 색상
const MOOD_COLORS = {
  '행복해요': '#FFF7D6',
  '신나요':   '#FFE9E3',
  '편안해요': '#E8F5EA',
  '피곤해요': '#EEF0FA',
  '속상해요': '#E6F1FB',
  '불안해요': '#F3EAF8',
};

/** 처음 한 번 직접 실행: 스프레드시트를 만들고 권한을 승인합니다. */
function setup() {
  const ss = getSpreadsheet_();
  Logger.log('마음챙김 스프레드시트 주소: ' + ss.getUrl());
}

/** 학생 페이지에서 보낸 데이터를 받습니다. */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000); // 여러 학생이 동시에 보내도 줄이 섞이지 않도록

    const p = (e && e.parameter) || {};
    const grade = toInt_(p.grade, 1, 3);
    const klass = toInt_(p['class'], 1, 7);
    const number = toInt_(p.number, 1, 32);
    const name = clean_(p.name, 20);
    const mood = clean_(p.mood, 10);
    const reason = clean_(p.reason, 500);

    if (!grade || !klass || !number || !name || !MOOD_COLORS[mood] || !reason) {
      return json_({ ok: false, error: '입력값이 올바르지 않습니다.' });
    }

    const sheet = getSheet_();
    const now = new Date();
    const tz = Session.getScriptTimeZone() || 'Asia/Seoul';

    sheet.appendRow([
      Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss'),
      Utilities.formatDate(now, tz, 'yyyy-MM-dd'),
      grade, klass, number, name, mood, reason,
    ]);

    const row = sheet.getLastRow();
    sheet.getRange(row, 7).setBackground(MOOD_COLORS[mood]);
    sheet.getRange(row, 8).setWrap(true);

    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/** 웹앱 주소를 브라우저로 열었을 때 상태 확인용 */
function doGet() {
  return json_({ ok: true, message: '마음챙김 수집 서버가 동작 중입니다.' });
}

// ---------- 내부 함수 ----------

function getSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SPREADSHEET_ID');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) { /* 삭제된 경우 새로 만듭니다 */ }
  }
  const ss = SpreadsheetApp.create(SPREADSHEET_NAME);
  props.setProperty('SPREADSHEET_ID', ss.getId());
  ss.setSpreadsheetTimeZone('Asia/Seoul');

  const first = ss.getSheets()[0];
  first.setName(SHEET_NAME);
  formatSheet_(first);
  return ss;
}

function getSheet_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    formatSheet_(sheet);
  }
  return sheet;
}

function formatSheet_(sheet) {
  sheet.getRange(1, 1, 1, HEADERS.length)
    .setValues([HEADERS])
    .setFontWeight('bold')
    .setBackground('#F2895B')
    .setFontColor('#FFFFFF')
    .setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
  const widths = [150, 100, 50, 50, 50, 90, 90, 420];
  widths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  sheet.getRange(2, 3, sheet.getMaxRows() - 1, 3).setHorizontalAlignment('center');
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
