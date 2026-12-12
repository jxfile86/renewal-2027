// 2027 내게 주신 분량대로: 성도 목표 응답을 이 구글 시트에 모읍니다.
// 같은 성도가 다시 제출하면 (예: 7월 하반기 목표) 새 줄을 만들지 않고 그 줄을 새 내용으로 바꿉니다.

const SHEET = '응답';
const HEAD = ['제출 시각', '이름', '기도 동역자', '상반기 목표 (1~6월)', '하반기 목표 (7~12월)',
  '7월 점검: 지켜진 것', '7월 점검: 어려웠던 것', '7월 점검: 하반기 분량', '응답 ID'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const clean = v => {
      v = String(v == null ? '' : v).slice(0, 5000);
      return /^[=+\-@]/.test(v) ? "'" + v : v;
    };
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEAD);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold');
    }
    const row = [new Date(), clean(d.name), clean(d.partner), clean(d.h1), clean(d.h2),
      clean(d.q1), clean(d.q2), clean(d.q3), clean(d.id)];
    const n = sh.getLastRow() - 1;
    const ids = n > 0 ? sh.getRange(2, HEAD.length, n, 1).getValues().map(r => r[0]) : [];
    const i = ids.indexOf(row[8]);
    if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    sh.getRange(2, 4, sh.getLastRow() - 1, 5).setWrap(true);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('2027 목표 응답 수집기가 작동 중입니다.');
}
