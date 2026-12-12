// 2027 내게 주신 분량대로: 성도 목표와 매일 체크 기록을 이 구글 시트에 모읍니다.
// 관리자 현황 화면은 이 시트 안의 메뉴 '2027 관리자'에서만 열립니다.
// 그래서 이 시트를 공유받은 사람(목사님과 목사님이 초대한 관리자)만 볼 수 있습니다.

const GOALS = '응답';
const CHECKS = '매일 체크';
const GOAL_HEAD = ['제출 시각', '이름', '팀 이름', '중보기도자', '중보기도자 전화번호', '상반기 목표 (1~6월)', '하반기 목표 (7~12월)',
  '7월 점검: 지켜진 것', '7월 점검: 어려웠던 것', '7월 점검: 하반기 분량', '응답 ID'];
const CHECK_HEAD = ['날짜', '이름', '팀 이름', '지킨 항목', '지킨 수', '전체 수', '기록 시각', '응답 ID'];

function clean_(v) {
  v = String(v == null ? '' : v).slice(0, 5000);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function sheet_(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  const top = sh.getLastRow() ? sh.getRange(1, 1, 1, head.length).getValues()[0].join('|') : '';
  if (top !== head.join('|')) {
    if (sh.getLastRow() === 0) sh.appendRow(head);
    else sh.getRange(1, 1, 1, head.length).setValues([head]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
  }
  return sh;
}

// 같은 키가 있으면 그 줄을 바꾸고, 없으면 새 줄을 붙입니다.
function upsert_(sh, row, match) {
  const n = sh.getLastRow() - 1;
  const vals = n > 0 ? sh.getRange(2, 1, n, row.length).getValues() : [];
  const i = vals.findIndex(match);
  if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.type === 'check') {
      const sh = sheet_(CHECKS, CHECK_HEAD);
      const date = clean_(d.date).replace(/[^0-9-]/g, '');
      const row = [date, clean_(d.name), clean_(d.team), clean_(d.done), Number(d.n) || 0, Number(d.total) || 0, new Date(), clean_(d.id)];
      upsert_(sh, row, r => String(r[7]) === row[7] && fmt_(r[0]) === date);
      sh.getRange(2, 1, sh.getLastRow() - 1, 1).setNumberFormat('@');
    } else {
      const sh = sheet_(GOALS, GOAL_HEAD);
      const row = [new Date(), clean_(d.name), clean_(d.team), clean_(d.partner), clean_(d.phone), clean_(d.h1), clean_(d.h2),
        clean_(d.q1), clean_(d.q2), clean_(d.q3), clean_(d.id)];
      upsert_(sh, row, r => String(r[10]) === row[10]);
      sh.getRange(2, 6, sh.getLastRow() - 1, 5).setWrap(true);
    }
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

// 공개 주소로는 아무 데이터도 보여 주지 않습니다.
function doGet() {
  return ContentService.createTextOutput('2027 목표 응답 수집기가 작동 중입니다.');
}

function fmt_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v);
}

// ---------- 관리자 메뉴 ----------
function onOpen() {
  SpreadsheetApp.getUi().createMenu('2027 관리자')
    .addItem('성도 진행 현황 보기', 'showDashboard')
    .addItem('현황 탭 새로 만들기', 'writeSummarySheet')
    .addToUi();
}

function summary_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const ago = n => Utilities.formatDate(new Date(Date.now() - n * 864e5), tz, 'yyyy-MM-dd');
  const d7 = ago(6), d30 = ago(29);
  const people = {};
  const g = ss.getSheetByName(GOALS);
  if (g && g.getLastRow() > 1) {
    g.getRange(2, 1, g.getLastRow() - 1, GOAL_HEAD.length).getValues().forEach(r => {
      people[r[10]] = { name: r[1], team: r[2], partner: r[3], phone: r[4], h1: r[5], h2: r[6], days: {} };
    });
  }
  const c = ss.getSheetByName(CHECKS);
  if (c && c.getLastRow() > 1) {
    c.getRange(2, 1, c.getLastRow() - 1, CHECK_HEAD.length).getValues().forEach(r => {
      const id = r[7];
      if (!people[id]) people[id] = { name: r[1], team: r[2], partner: '', phone: '', h1: '', h2: '', days: {} };
      if (r[5] > 0) people[id].days[fmt_(r[0])] = r[4] / r[5];
    });
  }
  const list = Object.keys(people).map(id => {
    const p = people[id], ds = Object.keys(p.days).sort();
    const last = ds.length ? ds[ds.length - 1] : '';
    const in7 = ds.filter(d => d >= d7 && p.days[d] > 0).length;
    const r30 = ds.filter(d => d >= d30);
    const avg = r30.length ? r30.reduce((s, d) => s + p.days[d], 0) / 30 : 0;
    let streak = 0;
    for (let i = (p.days[today] > 0 ? 0 : 1); ; i++) { if (p.days[ago(i)] > 0) streak++; else break; }
    return { name: p.name, team: p.team, partner: p.partner, phone: p.phone, goals: p.h1, last: last, in7: in7, avg: Math.round(avg * 100), streak: streak, today: p.days[today] > 0 };
  }).sort((a, b) => String(a.team).localeCompare(String(b.team)) || b.in7 - a.in7 || String(a.name).localeCompare(String(b.name)));
  return { today: today, list: list };
}

function showDashboard() {
  const s = summary_();
  const esc = v => String(v == null ? '' : v).replace(/[&<>"']/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch]));
  const todayN = s.list.filter(p => p.today).length;
  const active = s.list.filter(p => p.in7 > 0).length;
  const rows = s.list.map(p => `<tr><td><b>${esc(p.name)}</b> <small>${esc(p.team)}</small><br><small>중보: ${esc(p.partner)} ${esc(p.phone)}</small><br><small>${esc(p.goals).replace(/\n/g, '<br>')}</small></td>
    <td>${p.today ? '✔' : ''}</td><td><div class="b"><i style="width:${p.in7 / 7 * 100}%"></i></div>${p.in7}/7일</td>
    <td>${p.avg}%</td><td>${p.streak}일</td><td>${esc(p.last)}</td></tr>`).join('');
  const html = `<style>body{font:14px/1.5 sans-serif;color:#1b2a22;margin:0}
    .k{display:flex;gap:10px;margin-bottom:14px}.k div{flex:1;background:#e3f1e8;border-radius:10px;padding:10px}
    .k b{display:block;font-size:26px;color:#1f6b45}table{width:100%;border-collapse:collapse}
    th,td{text-align:left;padding:8px 6px;border-bottom:1px solid #dfe5df;vertical-align:top}small{color:#5d6d63}
    .b{height:8px;background:#dfe5df;border-radius:4px;width:90px;overflow:hidden}.b i{display:block;height:100%;background:#1f6b45}</style>
    <div class="k"><div><b>${s.list.length}명</b>목표 제출</div><div><b>${todayN}명</b>오늘 체크 (${esc(s.today)})</div><div><b>${active}명</b>최근 7일 참여</div></div>
    <table><tr><th>성도 (팀) / 상반기 목표</th><th>오늘</th><th>최근 7일</th><th>30일 평균</th><th>연속</th><th>마지막 체크</th></tr>${rows ||
      '<tr><td colspan="6">아직 기록이 없습니다.</td></tr>'}</table>`;
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(900).setHeight(620), '2027 성도 진행 현황');
}

function writeSummarySheet() {
  const s = summary_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('현황') || ss.insertSheet('현황');
  sh.clear();
  const head = ['팀 이름', '이름', '중보기도자', '중보기도자 전화번호', '오늘 체크', '최근 7일 체크한 날', '30일 평균 지킴(%)', '연속 일수', '마지막 체크', '상반기 목표'];
  const rows = s.list.map(p => [p.team, p.name, p.partner, p.phone, p.today ? '예' : '', p.in7, p.avg, p.streak, p.last, p.goals]);
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  sh.setFrozenRows(1);
  sh.getRange(1, 12).setValue('기준일: ' + s.today);
}
