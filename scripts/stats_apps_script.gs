// 샤오홍슈 트렌드 브리핑 접속 통계 — Google Apps Script (시트 "샤오홍슈 트렌드 브리핑 접속 통계"에 연결)
// 적용: 시트에서 확장 프로그램 > Apps Script → 이 파일 내용을 통째로 붙여넣고 저장
//       → 함수 목록에서 setupSummary 선택 후 '실행' (권한 허용) — 이용통계·요약 탭을 만든다
//       → 배포 > 새 배포 > 유형: 웹 앱, 실행 사용자: 나, 액세스 권한: 모든 사용자 → 배포 → 웹 앱 URL 복사
// 코드를 고친 뒤에는 배포 > 배포 관리 > 연필 > 버전: 새 버전 > 배포 (URL은 그대로 유지)
//
// 개인정보 원칙: IP·기기 고유ID·이름·초 단위 시각을 저장하지 않는다.
// 날짜와 '시간대(시)'만 남기고, 방문자 구분은 기기 안에서 판단한 첫방문/재방문/당일재접속 값만 받는다.
// 검색어는 숫자 4개 이상·@가 있으면 기록하지 않는다.

var RAW = '이용통계';
var SUM = '요약';
//            A       B        C       D          E       F           G       H       I         J           K
var HEADER = ['날짜', '시간대', '구분', '방문유형', '기기', '리포트일자', '섹션', '분야', '게시물', '게시물ID', '검색어'];
var TYPE = {visit: '접속', click: '클릭', search: '검색', date: '날짜이동'};
var DEV = {mobile: '모바일', pc: 'PC'};
var VT = {'new': '첫방문', back: '재방문', same: '당일재접속'};

function rawSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(RAW);
  if (sh && sh.getRange(1, 1, 1, HEADER.length).getValues()[0].join('|') !== HEADER.join('|')) {
    sh.setName(RAW + '(이전 형식) ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'MMdd-HHmm'));
    sh = null;
  }
  if (!sh) {
    sh = ss.insertSheet(RAW, 0);
    sh.getRange(1, 1, 1, HEADER.length).setValues([HEADER]).setFontWeight('bold').setBackground('#fde8ec');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange('F:F').setNumberFormat('@');
  }
  // 처음 만든 빈 시트(Sheet1 등)는 정리
  ss.getSheets().forEach(function (s) {
    if (s.getName() !== RAW && s.getName() !== SUM && s.getName().indexOf('(이전 형식)') < 0 && s.getLastRow() <= 1 && ss.getSheets().length > 1) {
      try { ss.deleteSheet(s); } catch (e) {}
    }
  });
  return sh;
}

function safe_(v, n) { v = String(v || '').replace(/[\r\n\t]/g, ' ').trim().slice(0, n || 80); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function query_(v) { v = String(v || '').trim(); if (!v) return ''; if (/@/.test(v) || (v.match(/\d/g) || []).length >= 4) return '(기록안함)'; return safe_(v, 30); }
function day_(v) { v = String(v || ''); return /^\d{4}-\d{2}-\d{2}$/.test(v) ? "'" + v : ''; }

function doPost(e) {
  var d = {};
  try { d = JSON.parse(e.postData.contents); } catch (err) { return ContentService.createTextOutput('bad'); }
  if (!TYPE[d.type]) return ContentService.createTextOutput('skip');
  var now = new Date();
  var click = d.type === 'click';
  var sh = rawSheet_();
  var lock = LockService.getScriptLock();
  try { lock.waitLock(5000); } catch (err) {}
  sh.appendRow([
    "'" + Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd'),
    Number(Utilities.formatDate(now, 'Asia/Seoul', 'H')),
    TYPE[d.type],
    d.type === 'visit' ? (VT[d.vt] || '') : '',
    DEV[d.ua] || '',
    day_(d.rd),
    safe_(d.sec, 30),
    click ? safe_(d.cat, 30) : '',
    click ? safe_(d.title, 80) : '',
    click ? safe_(String(d.pid || '').replace(/[^0-9a-zA-Z_-]/g, ''), 40) : '',
    d.type === 'search' ? query_(d.q) : ''
  ]);
  try { lock.releaseLock(); } catch (err) {}
  return ContentService.createTextOutput('ok');
}

function doGet() { return ContentService.createTextOutput('ok'); }

// ---------- 요약 탭 ----------

function onOpen() {
  SpreadsheetApp.getUi().createMenu('브리핑 통계').addItem('요약 탭 다시 만들기', 'setupSummary').addToUi();
}

function setupSummary() { rawSheet_(); buildSummary_(); }

var R = "'" + RAW + "'!";
var PERIOD = "Col1>='\"&TEXT($B$2,\"yyyy-mm-dd\")&\"' and Col1<='\"&TEXT($D$2,\"yyyy-mm-dd\")&\"'";

function q_(select, where, group, extra) {
  var s = 'select ' + select + ' where ' + PERIOD + (where ? ' and ' + where : '') +
          (group ? ' group by ' + group : '') + (extra ? ' ' + extra : '');
  return '=IFERROR(QUERY({' + R + 'A2:K},"' + s + '",0),"기록 없음")';
}

function block_(sh, a1, text, formula, note) {
  var c = sh.getRange(a1);
  c.setValue(text).setFontWeight('bold').setBackground('#fde8ec');
  if (note) c.setNote(note);
  c.offset(1, 0).setFormula(formula);
}

function buildSummary_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone('Asia/Seoul');
  var sh = ss.getSheetByName(SUM);
  if (sh) { sh.getCharts().forEach(function (c) { sh.removeChart(c); }); sh.clear(); sh.clearNotes(); }
  else sh = ss.insertSheet(SUM, 1);
  if (sh.getMaxColumns() < 40) sh.insertColumnsAfter(sh.getMaxColumns(), 40 - sh.getMaxColumns());
  sh.setFrozenRows(4);

  sh.getRange('A1').setValue('샤오홍슈 트렌드 브리핑 이용 요약 — 왼쪽: 날짜별 / 오른쪽: B2~D2 기간의 TOP 표 (날짜를 yyyy-mm-dd로 바꾸면 다시 계산)').setFontWeight('bold');
  sh.getRange('A2').setValue('기간');
  sh.getRange('B2').setFormula('=TEXT(TODAY()-6,"yyyy-mm-dd")');
  sh.getRange('C2').setValue('~');
  sh.getRange('D2').setFormula('=TEXT(TODAY(),"yyyy-mm-dd")');
  sh.getRange('B2:D2').setBackground('#fff8e1');

  // 1) 날짜별 (A4:H)
  var head = ['날짜', '방문자', '첫방문', '재방문', '접속수', '모바일 방문자', '게시물 클릭', '검색'];
  sh.getRange(4, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#fde8ec');
  sh.getRange('B4').setNote('그날 사이트를 연 기기 수 = 첫방문 + 재방문 (같은 기기에서 그날 다시 연 것은 제외).');
  sh.getRange('E4').setNote('사이트를 연 전체 횟수(새로고침·재접속 포함).');
  sh.getRange('G4').setNote('샤오홍슈 원문 게시물 링크를 누른 횟수.');
  function day(c) { return '=ARRAYFORMULA(IF($A5:$A="",,COUNTIFS(' + R + 'A:A,$A5:$A' + c + ')))'; }
  var V = ',' + R + 'C:C,"접속"';
  sh.getRange('A5').setFormula('=IFERROR(SORT(UNIQUE(FILTER(' + R + 'A2:A,' + R + 'A2:A<>"")),1,FALSE),)');
  sh.getRange('B5').setFormula('=ARRAYFORMULA(IF($A5:$A="",,C5:C+D5:D))');
  sh.getRange('C5').setFormula(day(V + ',' + R + 'D:D,"첫방문"'));
  sh.getRange('D5').setFormula(day(V + ',' + R + 'D:D,"재방문"'));
  sh.getRange('E5').setFormula(day(V));
  sh.getRange('F5').setFormula(day(V + ',' + R + 'E:E,"모바일",' + R + 'D:D,"<>당일재접속"'));
  sh.getRange('G5').setFormula(day(',' + R + 'C:C,"클릭"'));
  sh.getRange('H5').setFormula(day(',' + R + 'C:C,"검색"'));
  sh.setColumnWidth(1, 95);
  sh.setColumnWidths(2, 7, 80);

  // 2) 기간 TOP 표 (J 열부터)
  block_(sh, 'J4', '많이 클릭한 게시물 TOP 20',
    q_('Col9, Col8, Col7, count(Col1)', "Col3='클릭' and Col9<>''", 'Col9, Col8, Col7',
       "order by count(Col1) desc limit 20 label Col9 '게시물', Col8 '분야', Col7 '섹션', count(Col1) '클릭'"));
  block_(sh, 'O4', '섹션별 클릭',
    q_('Col7, count(Col1)', "Col3='클릭' and Col7<>''", 'Col7',
       "order by count(Col1) desc label Col7 '섹션', count(Col1) '클릭'"));
  block_(sh, 'R4', '분야별 클릭',
    q_('Col8, count(Col1)', "Col3='클릭' and Col8<>''", 'Col8',
       "order by count(Col1) desc label Col8 '분야', count(Col1) '클릭'"));
  block_(sh, 'U4', '사이트 내 검색어 TOP 15',
    q_('Col11, count(Col1)', "Col3='검색' and Col11<>''", 'Col11',
       "order by count(Col1) desc limit 15 label Col11 '검색어', count(Col1) '횟수'"));
  block_(sh, 'X4', '시간대별 접속',
    q_('Col2, count(Col1)', "Col3='접속'", 'Col2', "order by Col2 label Col2 '시', count(Col1) '접속수'"));
  block_(sh, 'AA4', '많이 본 리포트 날짜',
    q_('Col6, count(Col1)', "(Col3='접속' or Col3='날짜이동') and Col6<>''", 'Col6',
       "order by count(Col1) desc limit 10 label Col6 '리포트', count(Col1) '열람'"),
    '접속 시 처음 보인 날짜 + 날짜 선택으로 이동한 날짜.');
  sh.setColumnWidth(10, 320);

  // 3) 그래프: 날짜별 방문자
  var chart = sh.newChart().setChartType(Charts.ChartType.COLUMN)
    .addRange(sh.getRange('A4:A60')).addRange(sh.getRange('C4:D60'))
    .setNumHeaders(1).setOption('isStacked', true).setOption('title', '날짜별 방문자 (첫방문 + 재방문)')
    .setOption('hAxis', {direction: -1})
    .setPosition(5, 30, 0, 0).setOption('width', 520).setOption('height', 300).build();
  sh.insertChart(chart);
}
