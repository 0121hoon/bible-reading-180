/**
 * 통독 취합 서버 v2 (Google Apps Script 웹앱 + 자동 대시보드·서식)
 * - 조장이 analyzer.html 에서 [관리자 시트에 전송]을 누르면 이 웹앱이 해당 조 탭에 읽음 표시(1)를 "추가"만 합니다.
 * - 조는 '조별 토큰'으로 구분합니다. 토큰이 맞아야만 쓸 수 있고, 다른 조 탭은 건드릴 수 없습니다.
 * - 기존 1은 절대 지우지 않습니다. (지우기는 관리자가 시트에서 직접)
 * - v2 추가: [1. 처음 설정] 및 [2. 새 조 추가]만 누르면 '📊 전체 요약' 대시보드,
 *   초록색 조건부 서식, 슬림 열 너비, 하단 합계/달성률, 탭 색상이 자동으로 적용됩니다.
 * - 이 파일은 구글 시트에 연결된 Apps Script(확장 프로그램 > Apps Script)에 붙여 넣어 사용합니다.
 */

var VERSION = 'v3';
var DESIGN_VERSION = '2026-12-30.2'; // 시트 디자인을 바꾸면 이 값을 올림 (다음에 시트를 열 때 한 번 자동 적용)
var DESIGN_PROP = 'DESIGN_VERSION';
var SHEET_DASH = '📊 전체 요약';
var SHEET_SETTINGS = '설정';
var SHEET_LOG = '전송로그';
var TZ = 'Asia/Seoul';
var MIN_TOKEN = 10;        // 토큰 최소 길이
var MAX_FAILS = 10;        // 이 횟수 이상 틀리면
var BLOCK_SEC = 600;       // 10분간 모든 전송을 잠시 막음
var MAX_MEMBERS = 60;
var MAX_DAYS = 400;
var MAX_COLS = 80;
var DEFAULT_TOTAL_DAYS = 180;

/* ===== 메뉴 (시트를 열면 위쪽에 '통독 취합' 메뉴가 생김) ===== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('통독 취합')
    .addItem('1. 처음 설정 (요약·설정·전송로그 탭 만들기)', 'setup')
    .addItem('2. 새 조 추가 (서식 적용 탭 + 토큰 발급)', 'addGroupPrompt')
    .addItem('3. 조 토큰 다시 발급', 'reissueTokenPrompt')
    .addSeparator()
    .addItem('4. 시트 디자인·요약 탭 새로고침', 'refreshAllFormatting')
    .addToUi();
  autoApplyDesign_();
}

/* 디자인 버전이 바뀐 경우에만 한 번 적용. 실패하면 버전을 저장하지 않아 다음에 다시 시도 */
function autoApplyDesign_() {
  try {
    var props = PropertiesService.getScriptProperties();
    if (props.getProperty(DESIGN_PROP) === DESIGN_VERSION) return;
    var lock = LockService.getScriptLock(); // 전송(doPost)과 같은 잠금이라 동시에 쓰지 않음
    if (!lock.tryLock(5000)) return;
    try {
      if (props.getProperty(DESIGN_PROP) === DESIGN_VERSION) return; // 그사이 다른 실행이 적용한 경우
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      if (!ss.getSheetByName(SHEET_SETTINGS)) return; // 처음 설정 전에는 아무것도 만들지 않음
      applyDesign_(ss);
      SpreadsheetApp.flush();
      props.setProperty(DESIGN_PROP, DESIGN_VERSION);
    } finally {
      lock.releaseLock();
    }
  } catch (e) {
    console.error(e);
  }
}

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var st = ss.getSheetByName(SHEET_SETTINGS) || ss.insertSheet(SHEET_SETTINGS);
  if (st.getLastRow() === 0) {
    st.getRange(1, 1, 1, 5).setValues([['조 토큰(비밀)', '조 이름(탭 이름)', '활성(Y/N)', '최근 전송 일시', '메모']]);
  }
  formatSettingsSheet_(st);

  var lg = ss.getSheetByName(SHEET_LOG) || ss.insertSheet(SHEET_LOG);
  if (lg.getLastRow() === 0) {
    lg.getRange(1, 1, 1, 8).setValues([['전송 일시', '조 이름', '조원 수', '새로 추가된 칸', '이미 있던 칸', '그대로 유지된 칸', '추정 포함', '가명 전송']]);
  }
  formatLogSheet_(lg);

  refreshDashboard_();
  deleteEmptyDefaultSheet_(ss);
  organizeTabOrder_(ss);

  SpreadsheetApp.getUi().alert('준비됐어요! 요약·설정·전송로그 탭이 자동으로 꾸며졌습니다.\n이제 메뉴의 "2. 새 조 추가"로 조를 만들고 토큰을 받으세요.');
}

function refreshAllFormatting() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    SpreadsheetApp.getUi().alert('전송이 진행 중이에요. 잠시 후 다시 실행해 주세요.');
    return;
  }
  try {
    applyDesign_(SpreadsheetApp.getActiveSpreadsheet());
    SpreadsheetApp.flush();
    PropertiesService.getScriptProperties().setProperty(DESIGN_PROP, DESIGN_VERSION);
  } finally {
    lock.releaseLock();
  }
  SpreadsheetApp.getUi().alert('시트 디자인과 "' + SHEET_DASH + '" 탭을 새로고침했어요. (기존 데이터와 토큰은 그대로 유지됩니다)');
}

function applyDesign_(ss) {
  var st = ss.getSheetByName(SHEET_SETTINGS);
  if (st) formatSettingsSheet_(st);
  var lg = ss.getSheetByName(SHEET_LOG);
  if (lg) formatLogSheet_(lg);

  var groups = listGroups_(ss);
  groups.forEach(function (g) {
    var tab = ss.getSheetByName(g.name);
    if (!tab) return;
    var total = detectTotalDays_(tab);
    formatGroupSheet_(tab, total);
  });

  refreshDashboard_();
  deleteEmptyDefaultSheet_(ss);
  organizeTabOrder_(ss);
}

function addGroupPrompt() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('새 조 추가', '조 이름을 적어 주세요. (예: 12조) 이 이름으로 탭이 만들어집니다.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var name = cleanTabName_(r.getResponseText());
  if (!name) { ui.alert('조 이름이 비어 있어요.'); return; }
  var r2 = ui.prompt('통독 일수', '총 며칠짜리 통독인가요? (예: 180)', ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return;
  var total = Math.max(1, Math.min(MAX_DAYS, parseInt(r2.getResponseText(), 10) || DEFAULT_TOTAL_DAYS));
  var token = addGroup_(name, total);
  if (!token) { ui.alert('"' + name + '" 조가 이미 있어요. 토큰을 바꾸려면 메뉴의 "3. 조 토큰 다시 발급"을 쓰세요.'); return; }
  ui.alert('"' + name + '" 조를 만들었어요.\n\n조 토큰:\n' + token + '\n\n이 토큰을 해당 조장에게만 알려 주세요. (설정 탭 A열에도 적혀 있어요)');
}

function reissueTokenPrompt() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('토큰 다시 발급', '새 토큰을 받을 조 이름을 적어 주세요. 이전 토큰은 바로 쓸 수 없게 됩니다.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var name = cleanTabName_(r.getResponseText());
  var st = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  var vals = st ? st.getDataRange().getValues() : [];
  for (var i = 1; i < vals.length; i++) {
    if (String(vals[i][1]) === name) {
      var t = newToken_();
      st.getRange(i + 1, 1).setValue(t);
      ui.alert('"' + name + '" 새 토큰:\n' + t);
      return;
    }
  }
  ui.alert('"' + name + '" 조를 설정 탭에서 찾지 못했어요.');
}

function addGroup_(name, total) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var st = ss.getSheetByName(SHEET_SETTINGS);
  if (!st) {
    setup();
    st = ss.getSheetByName(SHEET_SETTINGS);
  }
  var existing = st.getDataRange().getValues();
  for (var i = 1; i < existing.length; i++) if (String(existing[i][1]) === name) return null; // 같은 조 중복 등록 방지
  var tab = ss.getSheetByName(name) || ss.insertSheet(name);
  if (tab.getLastRow() === 0) {
    tab.getRange(1, 1, 1, 2).setValues([['일차', '날짜']]);
    var days = [];
    for (var d = 1; d <= total; d++) days.push([d]);
    tab.getRange(2, 1, days.length, 1).setValues(days);
  }
  formatGroupSheet_(tab, total);
  var token = newToken_();
  st.appendRow([token, name, 'Y', '', total + '일 통독']);
  refreshDashboard_();
  organizeTabOrder_(ss);
  return token;
}

function newToken_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 16); // 영문(a-f)·숫자 16자리
}
function cleanTabName_(s) {
  return String(s || '').replace(/[\[\]\*\?\/\\:]/g, '').trim().slice(0, 40);
}
function quoteSheet_(name) {
  return "'" + String(name).replace(/'/g, "''") + "'";
}

/* ===== 자동 디자인·대시보드 ===== */
var UI = {
  ink: '#2F3A40', sub: '#7A868E', head: '#3F5666', soft: '#F4F6F7', zebra: '#F9FAFA',
  line: '#E1E6E9', accent: '#3E6B5A', accentSoft: '#E6EFEA', white: '#FFFFFF', font: 'Noto Sans KR'
};

function styleHeader_(range) {
  range.setBackground(UI.head).setFontColor(UI.white).setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
}
function styleLines_(range) {
  range.setBorder(true, true, true, true, true, true, UI.line, SpreadsheetApp.BorderStyle.SOLID);
}
function styleTable_(sh, widths, tabColor) {
  var cols = widths.length;
  var rows = Math.min(sh.getMaxRows(), Math.max(sh.getLastRow(), 30));
  sh.setFrozenRows(1);
  sh.setHiddenGridlines(true);
  sh.setTabColor(tabColor);
  var all = sh.getRange(1, 1, rows, cols);
  all.setFontFamily(UI.font).setFontSize(10).setFontColor(UI.ink).setVerticalAlignment('middle');
  styleLines_(all);
  styleHeader_(sh.getRange(1, 1, 1, cols));
  sh.setRowHeight(1, 32);
  for (var i = 0; i < cols; i++) sh.setColumnWidth(i + 1, widths[i]);
}

function formatSettingsSheet_(st) {
  styleTable_(st, [180, 130, 90, 160, 180], '#9AA5AC');
  if (st.getMaxRows() > 1) st.getRange(2, 1, st.getMaxRows() - 1, 1).setFontColor(UI.sub); // 토큰은 흐리게
}

function formatLogSheet_(lg) {
  styleTable_(lg, [160, 100, 80, 110, 110, 120, 90, 90], '#9AA5AC');
}

function detectTotalDays_(tab) {
  var st = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  if (st) {
    var vals = st.getDataRange().getValues();
    for (var i = 1; i < vals.length; i++) {
      if (String(vals[i][1]) === tab.getName()) {
        var m = /(\d+)\s*일/.exec(String(vals[i][4] || ''));
        if (m) return Math.max(1, Math.min(MAX_DAYS, parseInt(m[1], 10)));
      }
    }
  }
  return DEFAULT_TOTAL_DAYS;
}

function formatGroupSheet_(tab, total) {
  total = Math.max(1, Math.min(MAX_DAYS, total || DEFAULT_TOTAL_DAYS));
  var lastDataRow = total + 1;
  var summaryStartRow = total + 3;
  if (tab.getMaxRows() < summaryStartRow + 1) {
    tab.insertRowsAfter(tab.getMaxRows(), summaryStartRow + 1 - tab.getMaxRows());
  }
  var maxCol = Math.max(tab.getMaxColumns(), 3);
  var header = tab.getRange(1, 1, 1, maxCol).getValues()[0];
  var lastMemberCol = 2;
  for (var h = 2; h < header.length; h++) if (String(header[h]).trim()) lastMemberCol = h + 1;
  var styleCol = Math.min(maxCol, Math.max(lastMemberCol, 12)); // 조원이 없어도 12열까지는 표 모양 유지

  tab.setFrozenRows(1);
  tab.setFrozenColumns(2);
  tab.setHiddenGridlines(true);
  tab.setTabColor('#6F8796');

  tab.getRange(1, 1, summaryStartRow + 1, maxCol)
    .setFontFamily(UI.font).setFontSize(10).setFontColor(UI.ink)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  styleHeader_(tab.getRange(1, 1, 1, maxCol));
  tab.getRange(1, 1, 1, maxCol).setWrap(true);
  tab.setRowHeight(1, 32);

  tab.setColumnWidth(1, 48);
  tab.setColumnWidth(2, 74);
  if (maxCol > 2) tab.setColumnWidths(3, maxCol - 2, 58);

  tab.getRange(2, 1, total, 2).setBackground(UI.soft).setFontColor(UI.sub);
  styleLines_(tab.getRange(1, 1, lastDataRow, styleCol));

  var rule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberEqualTo(1)
    .setBackground(UI.accentSoft)
    .setFontColor(UI.accent)
    .setBold(true)
    .setRanges([tab.getRange(2, 3, total, maxCol - 2)])
    .build();
  tab.setConditionalFormatRules([rule]);

  // 하단 요약 (total+3행: 읽은 일수, total+4행: 달성률)
  // 그 자리에 일차 데이터가 있으면(일수 설정보다 긴 탭) 덮어쓰지 않음
  var marks = tab.getRange(summaryStartRow, 1, 2, 1).getValues();
  var free = (marks[0][0] === '' || marks[0][0] === '읽은 일수') && (marks[1][0] === '' || marks[1][0] === '달성률');
  if (!free) return;

  ['읽은 일수', '달성률'].forEach(function (label, i) {
    tab.getRange(summaryStartRow + i, 1, 1, 2).merge().setValue(label);
  });
  // 중요: 조원 이름이 있는 열에만 수식을 넣음.
  // 빈 열에 수식이 있으면 전송 때 새 조원이 그 뒤(AA열 이후)에 추가됨.
  tab.getRange(summaryStartRow, 3, 2, maxCol - 2).clearContent();
  for (var col = 3; col <= lastMemberCol; col++) {
    if (!String(header[col - 1]).trim()) continue;
    var L = colLetter_(col);
    var sum = 'SUM(' + L + '2:' + L + lastDataRow + ')';
    tab.getRange(summaryStartRow, col).setFormula('=' + sum).setNumberFormat('0');
    tab.getRange(summaryStartRow + 1, col).setFormula('=' + sum + '/' + total).setNumberFormat('0%');
  }
  var box = tab.getRange(summaryStartRow, 1, 2, styleCol);
  box.setBackground(UI.accentSoft).setFontColor(UI.accent).setFontWeight('bold');
  styleLines_(box);
}

function listGroups_(ss) {
  var st = ss.getSheetByName(SHEET_SETTINGS);
  if (!st || st.getLastRow() < 2) return [];
  // 보안: A열(토큰)은 읽지 않고 B~E열만 조회
  // 시트에 "보이는" 시각 그대로 쓰기 위해 표시값(getDisplayValues)으로 읽음
  var vals = st.getRange(2, 2, st.getLastRow() - 1, 4).getDisplayValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var name = String(vals[i][0] || '').trim();
    if (!name) continue;
    var active = String(vals[i][1] || 'Y').toUpperCase() !== 'N';
    var m = /(\d+)\s*일/.exec(String(vals[i][3] || ''));
    var total = m ? Math.max(1, Math.min(MAX_DAYS, parseInt(m[1], 10))) : DEFAULT_TOTAL_DAYS;
    out.push({ name: name, active: active, total: total, lastSent: fmtWhen_(vals[i][2]) });
  }
  return out;
}

var BAR_COLOR = { lead: '#22C55E', cruise: '#3B82F6', prog: '#F59E0B', cheer: '#CBD5E1' }; // 완주 임박 80%+ / 순항 30%+ / 진행중 / 응원필요

// 진행 바: 텍스트(■■□) 대신 달성률에 맞는 색의 SPARKLINE 가로 막대
function sparkFormula_(rate) {
  return '=IF(' + rate + '="","",SPARKLINE(' + rate + ',{"charttype","bar";"max",1;"min",0;' +
    '"color1",IF(' + rate + '>=0.8,"' + BAR_COLOR.lead + '",IF(' + rate + '>=0.3,"' + BAR_COLOR.cruise + '",' +
    'IF(' + rate + '>0,"' + BAR_COLOR.prog + '","' + BAR_COLOR.cheer + '")))}))';
}

// 조 하나의 조원 목록 (조, 이름, 읽은 일수, 달성률). 진행바(E열)·남은 일수(F열)는 행마다 따로 넣음.
// 전송되면 자동으로 늘어남
function memberBlock_(g) {
  var q = quoteSheet_(g.name);
  var label = '"' + g.name.replace(/"/g, '""') + '"';
  return 'IFERROR(LET(hdr,' + q + '!$1:$1,' +
    'okc,ARRAYFORMULA((COLUMN(hdr)>2)*(hdr<>"")),' +
    'nm,TRANSPOSE(FILTER(hdr,okc)),' +
    'cnt,TRANSPOSE(FILTER(BYCOL(' + q + '!$2:$' + (g.total + 1) + ',LAMBDA(colv,SUM(colv))),okc)),' +
    'pct,ARRAYFORMULA(cnt/' + g.total + '),' +
    'HSTACK(MAKEARRAY(ROWS(nm),1,LAMBDA(r,c,' + label + ')),nm,cnt,pct)),' +
    'HSTACK("","","",""))';
}

function refreshDashboard_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dash = ss.getSheetByName(SHEET_DASH) || ss.insertSheet(SHEET_DASH);
  var groups = listGroups_(ss);
  var COLS = 6;
  var STATUS_COL = 7;        // G열: 상태 배지(완주 임박/순항/진행중/응원필요)
  var CHART_FIRST_COL = 8;   // H열부터 차트 영역
  var CHART_LAST_COL = 14;   // N열까지 보이게 두고 그 뒤는 숨김
  var n = Math.max(groups.length, 1);
  var groupStart = 9;
  var groupEnd = groupStart + n - 1;
  var memberTitle = groupEnd + 2;
  var memberStart = memberTitle + 2;
  var capacity = Math.max(30, groups.length * MAX_MEMBERS);

  dash.getRange(1, 1, dash.getMaxRows(), dash.getMaxColumns()).breakApart();
  dash.clear();
  dash.setConditionalFormatRules([]);
  dash.getCharts().forEach(function (c) { dash.removeChart(c); }); // 빈 차트 껍데기 제거 후 새로 그림
  if (dash.getMaxColumns() < CHART_LAST_COL) dash.insertColumnsAfter(dash.getMaxColumns(), CHART_LAST_COL - dash.getMaxColumns());
  if (dash.getMaxRows() < memberStart + capacity) dash.insertRowsAfter(dash.getMaxRows(), memberStart + capacity - dash.getMaxRows());
  if (dash.getMaxColumns() > CHART_LAST_COL) dash.hideColumns(CHART_LAST_COL + 1, dash.getMaxColumns() - CHART_LAST_COL);
  try { dash.showColumns(CHART_FIRST_COL, CHART_LAST_COL - CHART_FIRST_COL + 1); } catch (e) {}
  try { dash.showColumns(STATUS_COL, 1); } catch (e) {} // G열: 상태 배지
  dash.setHiddenGridlines(true);
  dash.setFrozenRows(0);
  dash.setTabColor(UI.accent);
  [110, 110, 110, 100, 200, 120, 104].forEach(function (w, i) { dash.setColumnWidth(i + 1, w); });
  for (var cw = CHART_FIRST_COL; cw <= CHART_LAST_COL; cw++) dash.setColumnWidth(cw, 92);
  dash.setRowHeights(1, dash.getMaxRows(), 26);

  // 이전 셀 서식(특히 %)이 남아 '16800.0%'처럼 깨지지 않도록 먼저 전체를 일반 서식으로 초기화
  dash.getRange(1, 1, dash.getMaxRows(), dash.getMaxColumns()).setNumberFormat('General');
  dash.getRange(1, 1, dash.getMaxRows(), COLS)
    .setFontFamily(UI.font).setFontSize(10).setFontColor(UI.ink)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  // 제목
  dash.getRange(1, 1, 1, COLS).merge().setValue('통독 취합 현황')
    .setFontSize(18).setFontWeight('bold').setHorizontalAlignment('left');
  dash.setRowHeight(1, 40);
  dash.getRange(2, 1, 1, COLS).merge()
    .setValue('조장이 전송한 읽음 표시가 자동으로 집계됩니다.')
    .setFontSize(9).setFontColor(UI.sub).setHorizontalAlignment('left')
    .setBorder(false, false, true, false, false, false, UI.head, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  dash.setRowHeight(3, 10);

  // 핵심 지표 카드 (4~5행)
  dash.getRange(4, 1, 1, COLS).setValues([['등록 조', '전체 조원', '평균 달성률', '평균 읽은 일수', '누적 읽음', '최근 전송']])
    .setBackground(UI.soft).setFontSize(9).setFontColor(UI.sub);
  var col = function (c) { return c + groupStart + ':' + c + groupEnd; };
  var total = 'SUMPRODUCT(' + col('B') + ',' + col('C') + ')';
  dash.getRange(5, 1, 1, COLS).setFormulas([[
    '=' + groups.length,
    '=SUM(' + col('B') + ')',
    '=IFERROR(SUMPRODUCT(' + col('B') + ',' + col('D') + ')/SUM(' + col('B') + '),0)',
    '=IFERROR(' + total + '/SUM(' + col('B') + '),0)',
    '=IFERROR(' + total + ',0)',
    '=IFERROR(INDEX(SORT(FILTER(' + col('F') + ',' + col('F') + '<>"",' + col('F') + '<>"미전송"),1,FALSE),1),"-")'
  ]]).setBackground(UI.soft).setFontSize(18).setFontWeight('bold').setFontColor(UI.accent);
  dash.getRange('A5:B5').setNumberFormat('#,##0');
  dash.getRange('C5').setNumberFormat('0.0%');
  dash.getRange('D5').setNumberFormat('0.0');
  dash.getRange('E5').setNumberFormat('#,##0');
  dash.getRange('F5').setNumberFormat('MM-dd HH:mm').setFontSize(13);
  dash.setRowHeight(5, 40);
  dash.getRange(4, 1, 2, COLS).setBorder(true, true, true, true, true, false, UI.white, SpreadsheetApp.BorderStyle.SOLID_THICK);

  var section = function (row, title, heads) {
    var span = heads.length;
    dash.getRange(row, 1, 1, span).merge().setValue(title)
      .setFontSize(12).setFontWeight('bold').setHorizontalAlignment('left');
    dash.setRowHeight(row, 30);
    styleHeader_(dash.getRange(row + 1, 1, 1, span).setValues([heads]));
  };

  // 조별 현황
  section(groupStart - 2, '조별 현황', ['조 이름', '조원 수', '평균 읽은 일수', '달성률', '진행', '최근 전송']);
  var lines = function (range) {
    range.setBorder(null, null, true, null, null, true, UI.line, SpreadsheetApp.BorderStyle.SOLID);
  };
  if (!groups.length) {
    dash.getRange(groupStart, 1, 1, COLS).merge()
      .setValue('등록된 조가 없습니다. [통독 취합 → 2. 새 조 추가]로 추가해 주세요.').setFontColor(UI.sub);
  } else {
    var set = quoteSheet_(SHEET_SETTINGS);
    var rows = groups.map(function (g, i) {
      var r = groupStart + i, q = quoteSheet_(g.name), end = g.total + 1;
      return [
        "'" + g.name,
        '=IFERROR(COUNTA(' + q + '!$1:$1)-COUNTA(' + q + '!$A$1:$B$1),0)',
        '=IFERROR((SUM(' + q + '!$2:$' + end + ')-SUM(' + q + '!$A$2:$B$' + end + '))/B' + r + ',0)',
        '=C' + r + '/' + g.total,
        '',
        '=IFERROR(LET(sent,INDEX(' + set + '!D:D,MATCH(A' + r + ',' + set + '!B:B,0)),IF(sent="","미전송",sent)),"미전송")'
      ];
    });
    dash.getRange(groupStart, 1, rows.length, COLS).setValues(rows);
    dash.getRange(groupStart, 5, rows.length, 1).setFormulas(rows.map(function (_, i) {
      return [sparkFormula_('D' + (groupStart + i))];
    }));
    dash.getRange(groupStart, 1, rows.length, 1).setFontWeight('bold');
    dash.getRange(groupStart, 2, rows.length, 1).setNumberFormat('#,##0');
    dash.getRange(groupStart, 3, rows.length, 1).setNumberFormat('0.0');
    dash.getRange(groupStart, 4, rows.length, 1).setNumberFormat('0.0%');
    dash.getRange(groupStart, 5, rows.length, 1).setFontColor(UI.accent);
    dash.getRange(groupStart, 6, rows.length, 1).setNumberFormat('MM-dd HH:mm').setFontColor(UI.sub);
    lines(dash.getRange(groupStart, 1, rows.length, COLS));
  }

  // 조원별 현황
  section(memberTitle, '조원별 달성률', ['조', '이름', '읽은 일수', '달성률', '진행', '남은 일수', '상태']);
  if (groups.length) {
    dash.getRange(memberStart, 1).setFormula(
      '=ARRAYFORMULA(LET(tbl,VSTACK(' + groups.map(memberBlock_).join(',') + '),' +
      'IFERROR(FILTER(tbl,INDEX(tbl,0,2)<>""),"아직 전송된 조원이 없습니다.")))');
  }
  dash.getRange(memberStart, 3, capacity, 1).setNumberFormat('0"일"');   // '16800.0%' 서식 깨짐 방지
  dash.getRange(memberStart, 4, capacity, 1).setNumberFormat('0.0%');
  dash.getRange(memberStart, 5, capacity, 1).setHorizontalAlignment('center');
  dash.getRange(memberStart, 6, capacity, 1).setNumberFormat('0"일"');

  // 진행 바(SPARKLINE)와 남은 일수는 행마다 수식으로 넣음
  var bars = [], remains = [];
  var setRng = set + '!$B$2:$E$' + Math.max(2, groups.length + 1);
  for (var i2 = 0; i2 < capacity; i2++) {
    var row = memberStart + i2;
    bars.push([sparkFormula_('$D' + row)]);
    remains.push(['=IF($B' + row + '="","",IFERROR(VALUE(REGEXEXTRACT(VLOOKUP($A' + row + ',' + setRng + ',4,FALSE),"([0-9]+)\\s*일")),' + DEFAULT_TOTAL_DAYS + ')-$C' + row + ')']);
  }
  dash.getRange(memberStart, 5, capacity, 1).setFormulas(bars);
  dash.getRange(memberStart, 6, capacity, 1).setFormulas(remains);

  // 상태 배지: 달성률 80% 이상 '완주 임박', 30% 이상 '순항', 0% 초과 '진행중', 0% '응원필요'
  var statuses = [];
  for (var i3 = 0; i3 < capacity; i3++) {
    var srow = memberStart + i3;
    statuses.push(['=IF($B' + srow + '="","",IF($D' + srow + '>=0.8,"완주 임박",IF($D' + srow + '>=0.3,"순항",IF($D' + srow + '>0,"진행중","응원필요"))))']);
  }
  dash.getRange(memberStart, STATUS_COL, capacity, 1).setFormulas(statuses)
    .setFontFamily(UI.font).setFontSize(9).setFontColor(UI.ink).setFontWeight('bold').setHorizontalAlignment('center');
  dash.setRowHeights(memberStart, capacity, 30);

  var statusRange = dash.getRange(memberStart, STATUS_COL, capacity, 1);
  var badgeRule = function (formula, bg, fg) {
    return SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(formula)
      .setBackground(bg).setFontColor(fg).setBold(true)
      .setRanges([statusRange])
      .build();
  };
  dash.setConditionalFormatRules([
    badgeRule('=AND($B' + memberStart + '<>"",$D' + memberStart + '>=0.8)', '#DCFCE7', '#15803D'),
    badgeRule('=AND($B' + memberStart + '<>"",$D' + memberStart + '>=0.3,$D' + memberStart + '<0.8)', '#DBEAFE', '#1D4ED8'),
    badgeRule('=AND($B' + memberStart + '<>"",$D' + memberStart + '>0,$D' + memberStart + '<0.3)', '#FEF3C7', '#B45309'),
    badgeRule('=AND($B' + memberStart + '<>"",$D' + memberStart + '<=0)', '#FEE2E2', '#B91C1C'),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($B' + memberStart + '<>"",ISEVEN(ROW()))')
      .setBackground(UI.zebra)
      .setRanges([dash.getRange(memberStart, 1, capacity, COLS)])
      .build()
  ]);

  // 조원별 가로 막대 차트: 실제 데이터가 있는 조원 행의 '이름'(B)·'읽은 일수'(C)만 정확히 연결
  SpreadsheetApp.flush();
  var names = dash.getRange(memberStart, 2, capacity, 1).getValues();
  var memberCount = 0;
  for (var k = 0; k < names.length; k++) if (String(names[k][0]).trim() !== '') memberCount = k + 1;
  if (memberCount > 0) {
    var chart = dash.newChart()
      .setChartType(Charts.ChartType.BAR)
      .addRange(dash.getRange(memberStart, 2, memberCount, 2))
      .setNumHeaders(0)
      .setOption('title', '조원별 읽은 일수 (일)')
      .setOption('titleTextStyle', { bold: true, fontSize: 12, color: UI.ink })
      .setOption('legend', { position: 'none' })
      .setOption('width', 640)
      .setOption('height', 420)
      .setOption('colors', [UI.accent])
      .setPosition(4, CHART_FIRST_COL, 0, 0)
      .build();
    dash.insertChart(chart);
  }
}

function deleteEmptyDefaultSheet_(ss) {
  var names = ['시트1', 'Sheet1'];
  for (var i = 0; i < names.length; i++) {
    var sh = ss.getSheetByName(names[i]);
    if (sh && sh.getLastRow() === 0 && ss.getSheets().length > 1) {
      ss.deleteSheet(sh);
    }
  }
}

function organizeTabOrder_(ss) {
  var dash = ss.getSheetByName(SHEET_DASH);
  if (dash) { try { ss.setActiveSheet(dash); ss.moveActiveSheet(1); } catch (e) { /* 웹앱 실행에서는 활성 시트 이동이 안 될 수 있음 */ } }
  var lg = ss.getSheetByName(SHEET_LOG);
  if (lg) { ss.setActiveSheet(lg); ss.moveActiveSheet(ss.getSheets().length); }
  var st = ss.getSheetByName(SHEET_SETTINGS);
  if (st) { ss.setActiveSheet(st); ss.moveActiveSheet(ss.getSheets().length); }
  if (dash) ss.setActiveSheet(dash);
}

function colLetter_(col) {
  var s = '', n = col;
  while (n > 0) { var k = (n - 1) % 26; s = String.fromCharCode(65 + k) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

/* ===== 웹앱 ===== */
function doGet(e) {
  var p = (e && e.parameter) || {};
  var action = String(p.action || '').toLowerCase();
  var out;
  if (action === 'summary') {
    try {
      out = buildSummary_(); // 대시보드용 읽기 전용 요약 (토큰·민감 정보 없음)
    } catch (err) {
      console.error(err);
      out = { ok: false, error: '요약 데이터를 불러오지 못했어요.' };
    }
  } else {
    out = { ok: true, service: '통독 취합', version: VERSION, time: now_() };
  }
  var cb = String(p.callback || '');
  if (cb && /^[A-Za-z_$][0-9A-Za-z_$.]*$/.test(cb)) { // JSONP
    return ContentService.createTextOutput(cb + '(' + JSON.stringify(out) + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return json_(out);
}

/* ===== 대시보드용 요약 (읽기 전용) =====
 * 설정 탭에서 B~E열(조 이름·활성·최근 전송·메모)만 읽고 A열(조 토큰)은 절대 읽지 않음.
 * 조 탭의 머리글(조원 이름)과 읽음 표시(1)만 집계해 JSON으로 반환함.
 */
function fmtWhen_(v) {
  if (v instanceof Date) {
    // 시트에 보이는 시각과 같게 맞추기 위해 스프레드시트 시간대를 사용
    var tz = '';
    try { tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(); } catch (e) {}
    return Utilities.formatDate(v, tz || TZ, 'yyyy-MM-dd HH:mm:ss');
  }
  return String(v == null ? '' : v).trim();
}
function padWhen_(s) {
  var m = /^(\d{4})-(\d{1,2})-(\d{1,2})[ T](\d{1,2}):(\d{2})(?::(\d{2}))?/.exec(String(s || ''));
  if (!m) return '';
  return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) + ' ' +
    ('0' + m[4]).slice(-2) + ':' + m[5] + ':' + (m[6] || '00');
}
function statusOf_(pct) {
  if (pct >= 0.8) return '완주 임박';
  if (pct >= 0.3) return '순항';
  if (pct > 0) return '진행중';
  return '응원필요';
}
function buildSummary_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var groups = listGroups_(ss);
  var members = [], groupOut = [];
  var latest = '', totalChecks = 0, totalCapacity = 0;
  groups.forEach(function (g) {
    if (!g.active) return;
    var tab = ss.getSheetByName(g.name);
    if (!tab) return;
    var lastCol = tab.getLastColumn();
    if (lastCol < 3) return;
    var header = tab.getRange(1, 1, 1, lastCol).getValues()[0];
    var cols = [];
    for (var c = 2; c < header.length; c++) {
      var nm = String(header[c] == null ? '' : header[c]).trim();
      if (nm) cols.push({ name: nm, col: c });
    }
    if (!cols.length) return;
    var lastRow = Math.min(g.total + 1, Math.max(tab.getLastRow(), 1));
    var height = Math.max(0, lastRow - 1);
    var grid = height > 0 ? tab.getRange(2, 1, height, lastCol).getValues() : [];
    var sum = 0;
    cols.forEach(function (mc) {
      var days = 0;
      for (var r = 0; r < grid.length; r++) {
        var v = grid[r][mc.col];
        if (v === 1 || v === '1' || v === true) days++;
      }
      sum += days;
      var pct = days / g.total;
      members.push({
        group: g.name, name: mc.name, days: days, totalDays: g.total,
        pct: Math.round(pct * 10000) / 10000, status: statusOf_(pct)
      });
    });
    totalChecks += sum;
    totalCapacity += cols.length * g.total;
    var when = fmtWhen_(g.lastSent);
    if (when) {
      var norm = padWhen_(when) || when;
      if (norm > latest) latest = norm;
    }
    groupOut.push({
      name: g.name, totalDays: g.total, members: cols.length, days: sum,
      capacity: cols.length * g.total,
      avgDays: Math.round((sum / cols.length) * 10) / 10,
      avgPct: Math.round((sum / (cols.length * g.total)) * 10000) / 10000,
      lastSent: when
    });
  });
  var avgDays = members.length ? Math.round((totalChecks / members.length) * 10) / 10 : 0;
  var avgPct = totalCapacity ? Math.round((totalChecks / totalCapacity) * 10000) / 10000 : 0;
  return {
    ok: true, service: '통독 취합', version: VERSION,
    updatedAt: latest, generatedAt: now_(),
    totals: {
      groups: groupOut.length, members: members.length,
      checks: totalChecks, capacity: totalCapacity,
      avgDays: avgDays, avgPct: avgPct
    },
    groups: groupOut, members: members
  };
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (err) {
    return json_({ ok: false, error: '다른 전송이 진행 중이에요. 잠시 후 다시 시도해 주세요.' });
  }
  try {
    if (isBlocked_()) return json_({ ok: false, error: '잠시 사용이 제한됐어요. 10분 뒤에 다시 시도해 주세요.' });
    var req;
    try { req = JSON.parse(e.postData.contents); } catch (err2) { return json_({ ok: false, error: '요청 형식이 올바르지 않아요.' }); }

    var g = findGroup_(String(req.token || ''));
    if (!g) { addFail_(); return json_({ ok: false, error: '조 토큰이 올바르지 않아요.' }); }

    if (req.action === 'check') {
      return json_({ ok: true, groupName: g.name });
    }
    if (req.action !== 'send') return json_({ ok: false, error: '알 수 없는 요청이에요.' });

    var v = validatePayload_(req);
    if (v.error) return json_({ ok: false, error: v.error });

    var tab = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(g.name);
    if (!tab) {
      tab = SpreadsheetApp.getActiveSpreadsheet().insertSheet(g.name);
      tab.getRange(1, 1, 1, 2).setValues([['일차', '날짜']]);
      formatGroupSheet_(tab, DEFAULT_TOTAL_DAYS);
    }
    if (tab.getLastRow() <= 1) refreshDashboard_();

    var res = applySend_(tab, v.members, v.rows);
    var when = now_();
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS).getRange(g.row, 4).setValue(when);
    var lg = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOG);
    if (lg) lg.appendRow([when, g.name, v.members.length, res.added, res.same, res.kept, v.rows.length, v.members.every(isPseudo_) ? '예' : '아니요']);
    return json_({ ok: true, groupName: g.name, added: res.added, same: res.same, kept: res.kept, newColumns: res.newColumns, time: when });
  } catch (err3) {
    console.error(err3);
    return json_({ ok: false, error: '서버 오류가 났어요. 관리자에게 알려 주세요.' });
  } finally {
    lock.releaseLock();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

/* ===== 보안: 토큰 확인, 실패 횟수 제한 ===== */
function findGroup_(token) {
  if (token.length < MIN_TOKEN) return null;
  var st = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  if (!st) return null;
  var vals = st.getDataRange().getValues();
  var found = null;
  for (var i = 1; i < vals.length; i++) { // 끝까지 돌며 비교 (일찍 끝내지 않음)
    if (safeEq_(String(vals[i][0]), token) && String(vals[i][2]).toUpperCase() === 'Y' && String(vals[i][1])) {
      found = { name: String(vals[i][1]), row: i + 1 };
    }
  }
  return found;
}
function safeEq_(a, b) {
  var n = Math.max(a.length, b.length), diff = a.length ^ b.length;
  for (var i = 0; i < n; i++) diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return diff === 0;
}
function failCount_() { return parseInt(CacheService.getScriptCache().get('fails') || '0', 10); }
function addFail_() { CacheService.getScriptCache().put('fails', String(failCount_() + 1), BLOCK_SEC); }
function isBlocked_() { return failCount_() >= MAX_FAILS; }

/* ===== 입력 검사 ===== */
function cleanName_(s) {
  return String(s == null ? '' : s).replace(/[\u0000-\u001f]/g, ' ').replace(/^[=+\-@\s]+/, '').trim().slice(0, 40);
}
function isPseudo_(n) { return /^조원\d+$/.test(String(n)); }
function validatePayload_(req) {
  if (!Array.isArray(req.members) || !req.members.length) return { error: '조원 목록이 비어 있어요.' };
  if (req.members.length > MAX_MEMBERS) return { error: '조원이 너무 많아요.' };
  var members = [], seen = {};
  for (var i = 0; i < req.members.length; i++) {
    var nm = cleanName_(req.members[i]);
    if (!nm) return { error: '이름이 빈 조원이 있어요.' };
    if (seen[nm]) return { error: '같은 이름이 두 번 있어요: ' + nm };
    seen[nm] = 1; members.push(nm);
  }
  if (!Array.isArray(req.rows) || !req.rows.length) return { error: '보낼 읽음 표시가 없어요.' };
  if (req.rows.length > MAX_DAYS) return { error: '일차 수가 너무 많아요.' };
  var rows = [];
  for (var r = 0; r < req.rows.length; r++) {
    var row = req.rows[r], day = Number(row.day);
    if (!(day >= 1 && day <= MAX_DAYS) || day !== Math.floor(day)) return { error: '일차 값이 올바르지 않아요.' };
    if (!Array.isArray(row.checks) || row.checks.length !== members.length) return { error: day + '일차의 칸 수가 조원 수와 달라요.' };
    var checks = row.checks.map(function (c) { return c === 1 || c === '1' || c === true ? 1 : 0; });
    var date = String(row.date || '').trim().slice(0, 20);
    if (!/^[0-9.\/-]*$/.test(date)) date = ''; // 날짜 칸 수식 주입 방지
    rows.push({ day: day, date: date, checks: checks });
  }
  var pseudoCount = members.filter(isPseudo_).length;
  if (pseudoCount > 0 && pseudoCount < members.length) return { error: '가명(조원1…)과 실명이 섞여 있어요. 한쪽으로만 보내 주세요.' };
  var byDay = {}, merged = [];
  rows.forEach(function (r) {
    if (byDay[r.day]) { var t = byDay[r.day]; r.checks.forEach(function (c, i) { if (c) t.checks[i] = 1; }); if (!t.date) t.date = r.date; }
    else { byDay[r.day] = r; merged.push(r); }
  });
  return { members: members, rows: merged };
}

/* ===== 핵심: 어디를 1로 바꿀지 계산 (시트 접근 없음 → 테스트 가능) =====
 * header : 1행 값 배열          grid : 2행부터의 값 배열(행마다 배열)
 * 규칙   : 빈칸 → 1 만 추가. 기존 1은 절대 바꾸지 않음.
 */
function planUpdates_(header, grid, members, rows) {
  var head = header.map(function (h) { return String(h).trim(); });
  var newColumns = [];
  var colOf = [];
  for (var m = 0; m < members.length; m++) {
    var c = head.indexOf(members[m]);
    if (c < 2) { // 0,1열은 일차·날짜, 없는 이름은 새 열
      c = head.length; head.push(members[m]); newColumns.push(members[m]);
    }
    colOf.push(c);
  }
  var isOne = function (v) { return v === 1 || v === '1' || v === true; };
  var cells = [], dateCells = [], added = 0, same = 0, incomingByDay = {};
  rows.forEach(function (row) {
    incomingByDay[row.day] = row.checks;
    var r = row.day; // 시트의 (r+1)번째 행 = 데이터 배열의 r-1 번째
    var ex = grid[r - 1] || [];
    for (var m2 = 0; m2 < members.length; m2++) {
      if (!row.checks[m2]) continue;
      var cur = ex[colOf[m2]];
      if (isOne(cur)) same++;
      else if (cur === '' || cur === undefined || cur === null) { cells.push([r + 1, colOf[m2] + 1]); added++; }
      else same++; // 1이 아닌 다른 값(메모 등)이 이미 있으면 건드리지 않음
    }
    if (row.date && !(ex[1] !== undefined && String(ex[1]) !== '')) dateCells.push([r + 1, row.date]);
  });
  var kept = 0;
  for (var gi = 0; gi < grid.length; gi++) {
    for (var m3 = 0; m3 < members.length; m3++) {
      if (isOne(grid[gi][colOf[m3]])) {
        var inc = incomingByDay[gi + 1];
        if (!(inc && inc[m3])) kept++;
      }
    }
  }
  return { head: head, newColumns: newColumns, colOf: colOf, cells: cells, dateCells: dateCells, added: added, same: same, kept: kept };
}

function a1_(row, col) {
  var s = '', n = col;
  while (n > 0) { var k = (n - 1) % 26; s = String.fromCharCode(65 + k) + s; n = Math.floor((n - 1) / 26); }
  return s + row;
}

function applySend_(tab, members, rows) {
  var lastCol = Math.max(tab.getLastColumn(), 2);
  var header = tab.getRange(1, 1, 1, lastCol).getValues()[0];
  var maxDay = 0; rows.forEach(function (r) { if (r.day > maxDay) maxDay = r.day; });
  var lastRow = Math.max(tab.getLastRow(), 1);
  var grid = lastRow > 1 ? tab.getRange(2, 1, lastRow - 1, lastCol).getValues() : [];
  var plan = planUpdates_(header, grid, members, rows);
  if (plan.head.length > MAX_COLS) throw new Error('열이 너무 많아져요. 조원 이름을 확인해 주세요.');

  if (plan.newColumns.length) {
    if (tab.getMaxColumns() < plan.head.length) tab.insertColumnsAfter(tab.getMaxColumns(), plan.head.length - tab.getMaxColumns());
    tab.getRange(1, lastCol + 1, 1, plan.newColumns.length).setValues([plan.newColumns]);
  }
  if (tab.getMaxRows() < maxDay + 1) tab.insertRowsAfter(tab.getMaxRows(), maxDay + 1 - tab.getMaxRows());
  // 일차 번호(A열)가 비어 있으면 채우기
  var aVals = tab.getRange(2, 1, maxDay, 1).getValues(), fill = false;
  for (var i = 0; i < maxDay; i++) if (aVals[i][0] === '') { aVals[i][0] = i + 1; fill = true; }
  if (fill) tab.getRange(2, 1, maxDay, 1).setValues(aVals);

  plan.dateCells.forEach(function (d) { tab.getRange(d[0], 2).setValue(d[1]); });
  for (var s = 0; s < plan.cells.length; s += 400) {
    var list = plan.cells.slice(s, s + 400).map(function (c) { return a1_(c[0], c[1]); });
    tab.getRangeList(list).setValue(1);
  }
  return { added: plan.added, same: plan.same, kept: plan.kept, newColumns: plan.newColumns };
}
