// 카카오뱅크 알림을 개인 Google 스프레드시트에 기록합니다.
const BANK_BUNDLE = 'com.kakaobank.channel';
const DATE_FORMAT = 'yyyy-mm-dd hh:mm:ss';

const SHEET_NAMES = {
  transactions: '거래내역',
  raw: '원본알림',
  settings: '설정'
};

const HEADERS = {
  transactions: [
    '거래시각', '유형', '금액(KRW)', '거래 후 잔액(KRW)',
    '거래처/상대방', '분류', '메모', '출처', '파싱 상태',
    '원본알림 행', '중복키', '잔액 반영(Y/N)'
  ],
  raw: [
    '수신시각', '앱 번들 ID', '제목', '부제목', '본문',
    '처리결과', '거래내역 행', '중복키'
  ],
  settings: ['설정 항목', '값', '설명']
};

function monthTotal_(type) {
  const dates = '거래내역!A2:A';
  return `SUMIFS(거래내역!C2:C,거래내역!B2:B,"${type}",${dates},">="&EOMONTH(TODAY(),-1)+1,${dates},"<"&EOMONTH(TODAY(),0)+1)`;
}

// 두 확인 건수는 서로 겹치지 않습니다. 원본 미판독은 거래내역에 없는 원본이고,
// 대조 확인 대기는 거래내역에 있는 거래 중 자동 판정을 보류하고 소비 분류가 비어 있는 건입니다.
const RAW_REVIEW_LABEL = '원본 미판독 (안내 포함)';
const MATCH_REVIEW_LABEL = '대조 확인 대기';
const DAILY_SPENDING_LABEL = '일평균 변동 소비';
const DAILY_SPENDING_FORMULA = '=자동대조!K2/DAY(TODAY())';
const CASHFLOW_SHEET = '월별 입출금';
const CASHFLOW_HEADERS = ['거래시각', '거래처/상대방', '입금', '출금', '거래 후 잔액', '유형', '출처'];
const STATEMENT_SOURCE = '카카오뱅크 명세서';

function rawReviewFormula_() {
  return '=COUNTIF(원본알림!F2:F,"거래 패턴 미확인")+COUNTIF(원본알림!F2:F,"수신")+COUNTIF(원본알림!F2:F,"명세서 대조 필요")';
}

function matchReviewFormula_() {
  return '=COUNTIFS(자동대조!G2:G,"수동 확인",자동대조!E2:E,"<>본인 이체",자동대조!E2:E,"<>고정 지출",자동대조!E2:E,"<>변동 지출")';
}

function createDashboard_(sheet) {
  const dates = '거래내역!A2:A';
  const types = '거래내역!B2:B';
  const amounts = '거래내역!C2:C';
  const balances = '거래내역!D2:D';
  const flags = '거래내역!L2:L';
  const after = (type, flagOnly) => `SUMIFS(${amounts},${types},"${type}",${dates},">"&cutoff${flagOnly ? ',' + flags + ',"Y"' : ''})`;
  const reported = `XLOOKUP(cutoff,FILTER(${dates},ISNUMBER(${balances})),FILTER(${balances},ISNUMBER(${balances})),NA(),0,-1)`;
  const balance = '=IF(OR(ISNUMBER(설정!B11),AND(ISNUMBER(설정!B3),ISNUMBER(설정!B4))),' +
    `LET(cutoff,IF(ISNUMBER(설정!B11),설정!B11,설정!B4),opening,IF(ISNUMBER(설정!B11),${reported},설정!B3),` +
    `opening+${after('입금', false)}-${after('출금', false)}-IF(설정!B6="Y",${after('카드', false)},${after('카드', true)})+${after('취소', true)}),"기준 잔액 입력 필요")`;
  sheet.getRange('A1').setValue('카카오뱅크 알림 가계부');
  sheet.getRange('A4:B13').setValues([
    ['현재 잔액 (추정)', balance],
    ['이번 달 카뱅 입금', '=' + monthTotal_('입금')],
    ['이번 달 지출', '=' + monthTotal_('출금') + '+' + monthTotal_('카드') + '-' + monthTotal_('취소')],
    ['남은 예산', '=IF(ISNUMBER(설정!B2),설정!B2-B6,"예산 입력 필요")'],
    [DAILY_SPENDING_LABEL, DAILY_SPENDING_FORMULA],
    ['월말 예상 잔액', '=IF(ISNUMBER(B4),B4-B8*(EOMONTH(TODAY(),0)-TODAY()),"기준 잔액 필요")'],
    ['마지막 알림 수신', '=설정!B10'],
    [RAW_REVIEW_LABEL, rawReviewFormula_()],
    ['데이터 상태', '=IF(ISNUMBER(B10),IF(NOW()-B10>1,"24시간 이상 새 알림 없음","최근 알림 수신"),"수집 대기")'],
    [MATCH_REVIEW_LABEL, matchReviewFormula_()]
  ]);
  sheet.getRange('B4:B9').setNumberFormat('#,##0');
  sheet.getRange('B10').setNumberFormat(DATE_FORMAT);
  sheet.setColumnWidth(1, 175).setColumnWidth(2, 210);
}

function setupCashflow_(ss, dashboard, ledger) {
  const view = ss.getSheetByName(CASHFLOW_SHEET) || ss.insertSheet(CASHFLOW_SHEET);
  const plan = ss.getSheetByName('월간계획');
  const link = (target, title) => '=HYPERLINK("#gid=' + target.getSheetId() + '","' + title + '")';
  ensureRows_(view, ledger.getMaxRows() + 5);
  if (!view.getLastRow()) view.getRange('A6:G6').setValues([CASHFLOW_HEADERS]);
  if (view.getRange('A2').isBlank()) view.getRange('A2').setValue('조회월');
  if (view.getRange('B2').isBlank()) view.getRange('B2').setFormula('=월간계획!B2');
  if (view.getRange('D2').isBlank()) view.getRange('D2').setFormula(link(plan, '조회월 변경'));
  if (view.getRange('A4:H4').isBlank()) view.getRange('A4:H4').setValues([[
    '거래 건수', '=COUNT(A7:A)', '총 입금', '=SUM(C7:C)', '총 출금', '=SUM(D7:D)', '순증감', '=D4-F4'
  ]]);
  if (view.getRange('A7').isBlank()) view.getRange('A7').setFormula(
    '=IFNA(LET(first,EOMONTH($B$2,-1)+1,next,EDATE(first,1),' +
    'data,SORT(FILTER(거래내역!A2:L,ISNUMBER(거래내역!A2:A),거래내역!A2:A>=first,거래내역!A2:A<next,거래내역!F2:F<>"중복 제외"),1,TRUE),' +
    'kind,CHOOSECOLS(data,2),amt,CHOOSECOLS(data,3),HSTACK(CHOOSECOLS(data,1,5),' +
    'ARRAYFORMULA(IF(((kind="입금")+(kind="취소"))>0,amt,"")),ARRAYFORMULA(IF(((kind="출금")+(kind="카드"))>0,amt,"")),CHOOSECOLS(data,4,2,8))),"")');
  if (view.getRange('A1').isBlank()) {
    view.setFrozenRows(6);
    view.getRange('A6:G6').setFontWeight('bold').setBackground('#e8f0f4');
    view.getRange('B2').setNumberFormat('yyyy"년" m"월"');
    view.getRange('A7:A').setNumberFormat(DATE_FORMAT);
    view.getRange('C7:E').setNumberFormat('#,##0');
    [175, 200, 110, 110, 125, 95, 160, 110].forEach((w, i) => view.setColumnWidth(i + 1, w));
    view.getRange('A1').setValue('카카오뱅크 월별 입출금');
  }
  const details = [
    ['월 고정 수입·지출', link(plan, '월간계획 열기')],
    ['고정항목 관리', link(ss.getSheetByName('고정항목'), '고정항목 등록·변경')],
    [CASHFLOW_SHEET, link(view, '월별 내역 열기')],
    ['월말 예상 잔액 계산', '현재 잔액 + 수집 계좌의 미완료 수입 − 미완료 고정 지출 − 관측 기간의 일평균 변동 지출 × 남은 일수'],
    ['관측 기간', '=자동대조!K4&"일"'],
    ['다른 계좌의 남은 수입', '=자동대조!K8']
  ];
  details.forEach((row, i) => {
    const range = dashboard.getRange(17 + i, 1, 1, 2);
    if (range.isBlank()) range.setValues([row]);
  });
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('카카오뱅크 수집')
    .addItem('기기 토큰 발급 / 교체', 'issueDeviceToken')
    .addItem('고정항목 금액순 정렬', 'sortRecurringItems')
    .addItem('기존 거래의 빈 거래처 채우기', 'backfillCounterparties')
    .addItem('선택한 명세서 거래 반영', 'importSelectedStatement')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('시트의 확장 프로그램 → Apps Script에서 실행하세요.');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    setupWorkbook_(ss);
  } finally {
    try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  }
}

const ITEM_HEADERS = ['항목', '구분', '매월 일자', '월 예정액', '금액 기준', '시작월', '종료월', '메모', '적용월', '외화 통화', '외화 요금'];
const PLAN_HEADERS = ['예정일', '구분', '항목', '월 예정액', '금액 기준', '외화 요금', '메모'];
const PAYMENT_HEADERS = ['대상월', '항목', '완료', '실제 결제·수령일', '실제 금액(KRW)', '메모'];
const RULE_HEADERS = ['항목', '반영 계좌', '거래처 정규식', '하한 허용률', '상한 허용률', '합산 수입 그룹'];
const MATCH_HEADERS = ['거래시각', '유형', '금액', '거래처', '원래 분류', '대조 후보', '확인 결과', '소비 집계'];

function checkHeader_(ss, name, row, headers) {
  const sheet = ss.getSheetByName(name);
  if (!sheet || !sheet.getLastRow()) return;
  const actual = sheet.getRange(row, 1, 1, headers.length).getDisplayValues()[0];
  if (!headers.every((value, i) => value === actual[i])) {
    throw new Error(name + ' 탭의 열 구성이 다릅니다. 기존 표의 용도와 이름을 확인하세요.');
  }
}

function setupWorkbook_(ss) {
  // 같은 이름의 다른 표에 쓰지 않도록 기존 헤더를 먼저 확인합니다.
  for (const [key, name] of Object.entries(SHEET_NAMES)) {
    checkHeader_(ss, name, 1, HEADERS[key]);
  }
  checkHeader_(ss, '고정항목', 4, ITEM_HEADERS);
  checkHeader_(ss, '월간계획', 11, PLAN_HEADERS);
  checkHeader_(ss, '결제·수령확인', 1, PAYMENT_HEADERS);
  checkHeader_(ss, '대조규칙', 1, RULE_HEADERS);
  checkHeader_(ss, '자동대조', 1, MATCH_HEADERS);
  checkHeader_(ss, CASHFLOW_SHEET, 6, CASHFLOW_HEADERS);
  const existingPlan = ss.getSheetByName('월간계획');
  if (existingPlan && existingPlan.getLastColumn() >= 8 && existingPlan.getLastRow() >= 11) {
    const tracking = existingPlan.getRange(11, 8, existingPlan.getLastRow() - 10,
      Math.min(2, existingPlan.getMaxColumns() - 7)).getDisplayValues();
    const [status, next] = tracking[0];
    if ((status !== '진행 상태' || next !== '다음 예정일') && tracking.some(row => row.some(Boolean))) {
      throw new Error('월간계획 H11:I에 기존 값이 있습니다. 다른 위치로 옮긴 뒤 다시 실행하세요.');
    }
  }
  let dashboard = ss.getSheetByName('대시보드');
  if (!dashboard) {
    const tabs = ss.getSheets();
    dashboard = tabs.length === 1 && !tabs[0].getLastRow()
      ? tabs[0].setName('대시보드') : ss.insertSheet('대시보드');
  }
  const tx = ensureSheet_(ss, SHEET_NAMES.transactions, HEADERS.transactions);
  const raw = ensureSheet_(ss, SHEET_NAMES.raw, HEADERS.raw);
  const settings = ensureSheet_(ss, SHEET_NAMES.settings, HEADERS.settings);
  if (settings.getLastRow() < 2) {
    settings.getRange(2, 1, 10, 3).setValues([
      ['월 예산 (KRW)', '', '선택 사항'],
      ['기준 잔액 (KRW)', '', '잔액이 포함된 알림을 받기 전까지 쓰는 직접 확인한 잔액. 확인 시각도 함께 입력하세요.'],
      ['기준 잔액 확인 시각', '', '시트 시간대의 날짜와 시각'],
      ['계좌 별칭', '카카오뱅크 주계좌', '이 대시보드는 한 계좌 기준입니다.'],
      ['카드 알림 잔액 반영', 'N', '같은 결제의 출금 알림과 함께 받으면 N을 유지하세요.'],
      ['통화', 'KRW', '원화'],
      ['자동수집 상태', '첫 알림 대기', '알림이 기록되면 갱신됩니다.'],
      ['웹 앱 URL', '', '배포 후 원하면 /exec 주소를 적으세요.'],
      ['마지막 수집 시각', '', '원본알림 기준'],
      ['마지막 거래 잔액 시각', '', '푸시 또는 명세서에 거래 후 잔액이 있는 최근 거래 기준']
    ]);
    settings.setColumnWidth(1, 175).setColumnWidth(2, 195).setColumnWidth(3, 350);
  }
  settings.getRange('B10').setFormula('=IF(COUNT(원본알림!A2:A),MAX(원본알림!A2:A),"수집 전")');
  settings.getRange('B11').setFormula('=IF(COUNT(거래내역!D2:D),MAX(FILTER(거래내역!A2:A,ISNUMBER(거래내역!D2:D))),"잔액 알림 수집 전")');
  if (settings.getRange('A11').getValue() === '마지막 잔액 알림 시각') settings.getRange('A11').setValue('마지막 거래 잔액 시각');
  settings.getRange('B10:B11').setNumberFormat(DATE_FORMAT);
  settings.getRange('B4').setNumberFormat(DATE_FORMAT);
  raw.getRange('A2:A').setNumberFormat(DATE_FORMAT);
  tx.getRange('A2:A').setNumberFormat(DATE_FORMAT);
  tx.getRange('C2:D').setNumberFormat('#,##0');
  const guide = ss.getSheetByName(GUIDE_SHEET) || ss.insertSheet(GUIDE_SHEET);
  ensureSheet_(ss, '대조규칙', RULE_HEADERS);
  ensureSheet_(ss, '자동대조', MATCH_HEADERS);
  if (!dashboard.getLastRow()) createDashboard_(dashboard);
  if (dashboard.getRange('A5').getValue() === '이번 달 수입' &&
      dashboard.getRange('B5').getFormula() === '=' + monthTotal_('입금')) {
    dashboard.getRange('A5').setValue('이번 달 카뱅 입금');
  }
  setupMonthlyPlan_(ss);
  setupCashflow_(ss, dashboard, tx);
  setupReconciliation_(ss, dashboard);
  refreshAgentGuide_(guide);
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());
}

const GUIDE_SHEET = '에이전트 가이드';
const GUIDE_HEADER = ['항목', '읽는 방법'];

// 시트를 조회하는 도구와 사람이 같은 순서로 읽도록 정리한 공통 기본 안내입니다.
// 출처·범위 → 실적 → 예정·확인 → 수집 상태 순서이며, 개인 계좌 안내는 이 표 아래에 따로 둡니다.
function agentGuideRows_() {
  return [
    ['읽는 순서', '자료 출처와 범위를 먼저 확인하고, 실적과 예정·확인 상태를 구분해 읽은 뒤, 수집 상태로 최신성과 확인 대기 건을 점검합니다. 아래 행도 이 순서를 따릅니다.'],
    ['자료 출처', '원본알림에는 아이폰이 전달한 카카오뱅크 푸시가 기록됩니다. 거래내역에는 판독한 푸시와 직접 가져온 명세서 거래가 함께 있으며 H열에 출처가 표시됩니다. 월별 입출금에서 조회월의 내역과 합계를 봅니다.'],
    ['계좌 범위', '대시보드의 잔액·입금·지출은 알림을 받는 한 계좌(수집 계좌) 기준입니다. 다른 계좌·카드사·현금 거래와 그 잔액은 포함하지 않으므로 전체 자산이나 전체 소득으로 해석하지 않습니다.'],
    ['이용 방식', '조회 도구는 값을 읽을 때 근거가 된 탭·열과 기준 시각을 함께 제시합니다. 분류, 결제·수령 확인, 설정과 대조규칙은 소유자가 직접 바꾸거나 소유자의 확인을 받은 뒤 바꿉니다.'],
    ['거래 실적', '거래내역의 거래시각·유형·금액·거래처/상대방·분류를 사용합니다. 유형은 입금·출금·카드·취소이고 금액은 모두 양수입니다. 취소는 원래 결제를 되돌리는 금액으로 읽습니다.'],
    ['지출 집계', '이번 달 소비(B6)는 변동·고정 지출에서 취소를 차감합니다. 본인 이체와 중복 제외 거래는 소비에서 빠집니다. B7은 월 예산에서 소비를 뺀 값이고, B8은 변동 소비를 이번 달 첫날부터 오늘까지의 일수로 나눈 값입니다.'],
    ['입금과 소득', '이번 달 카뱅 입금(B5)은 수집 계좌에 들어온 입금 전체입니다. 본인 계좌 간 이체, 환불, 다른 계좌에 있던 잔액이 섞일 수 있으므로 입금액만으로 소득이나 원래 수입의 금액·수령 여부를 확정하지 않습니다. 환불이 입금으로 오면 지출은 줄지 않습니다.'],
    ['잔액', '현재 잔액(B4)은 거래내역의 마지막 거래 후 잔액을 기준으로 이후 입출금을 반영합니다. 거래 잔액이 없으면 설정의 기준 잔액과 확인 시각을 사용합니다. 카드·취소의 반영 여부는 설정 B6과 거래내역 L열에서 확인합니다.'],
    ['월간계획', '고정항목에 등록한 예정 수입·지출을 선택한 달(월간계획 B2) 기준으로 보여 줍니다. 예정액은 계획이므로 실적에 더하지 않습니다. 외화 요금은 참고값이며 합계에는 원화 예정액만 들어갑니다.'],
    ['결제·수령 확인', '월간계획 H열의 결제 완료는 결제·수령확인 체크나 자동대조의 결제 확인, 수령 완료는 소유자의 체크나 합산 수령 확인, 수령 추정은 자동대조의 추정입니다. 예정일 경과나 비슷한 금액만으로 결제·수령을 확정하지 않으며, 확인 기록은 금액 합계에 더하지 않습니다.'],
    ['자동대조', '자동대조 G열의 수동 확인은 후보가 여럿이거나 같은 달 반복·취소가 있어 자동 판정을 보류한 거래입니다. 결제·수령 여부는 결제·수령확인 체크로, 소비 집계는 거래내역 F열 분류(고정 지출·변동 지출·본인 이체 등)로 정리된 뒤에 확정합니다.'],
    ['월말 예측', '월말 예상 잔액(B9)은 현재 잔액에 수집 계좌의 미완료 고정 수입을 더하고 미완료 고정 지출과 남은 일수×변동 지출 일평균을 뺀 값이며, 근거는 자동대조 J:K에 있습니다. 다른 계좌 항목은 넣지 않습니다. 직접 확인한 고정 지출 거래가 변동 지출로 남아 있으면 일평균이 커집니다.'],
    ['수집 상태', '마지막 알림 수신(B10)과 데이터 상태(B12)를 확인합니다. 24시간 이상 새 알림이 없으면 거래가 없었거나 수집이 멈췄을 수 있으므로 은행 앱과 대조합니다.'],
    ['확인 대기', '원본 미판독(B11)은 거래 패턴 미확인, 수신 중단 또는 명세서 대조가 필요한 원본 수입니다. 안내 문구도 포함합니다. 대조 확인 대기(B13)는 장부에 들어온 거래가 수동 확인으로 남고 소비 분류가 정해지지 않은 건수입니다.']
  ];
}

// 이전 공개 버전이 기본으로 넣은 행입니다. 이 문구와 정확히 같고 다른 셀·메모가 없는 행만 교체합니다.
function legacyAgentGuideRows_() {
  return [
    ['현재 잔액', '대시보드 B4의 추정 잔액과 B10의 마지막 수신 시각을 함께 확인합니다.'],
    ['월별 분석', '거래내역의 거래시각, 유형, 금액을 사용합니다. 같은 결제의 카드·출금 알림은 중복 지출일 수 있습니다.'],
    ['확인이 필요한 알림', '원본알림 F열이 거래 패턴 미확인인 행을 확인합니다.'],
    ['월간계획', '고정항목에서 선택한 달에 적용되는 예정 수입·지출을 확인합니다. 실제 입출금은 거래내역에서 확인하며, 예정 금액을 실적에 중복 합산하지 않습니다.'],
    ['외화 요금', '월간 합계에는 원화 예정액을 사용합니다. 외화 약정액은 참고용이며 실제 원화 청구액과의 차이는 결제 명세에서 확인합니다.'],
    ['결제·수령 확인', '결제·수령확인에서 대상월과 항목의 완료 표시를 확인합니다. 예정일 경과나 비슷한 금액만으로 결제·수령을 확정하지 않습니다. 확인 기록은 예정액이나 은행 거래에 더하지 않습니다.'],
    ['본인 계좌 이체', '대시보드의 카뱅 입금에는 본인 계좌 간 이체도 포함됩니다. 다른 계좌의 기존 잔액까지 옮길 수 있으므로 이체액만 보고 원래 수입의 금액이나 수령 여부를 확정하지 않습니다.']
  ];
}

// 새 기본 행을 머리글 바로 아래에 먼저 넣고, 이전 기본 행은 그 뒤에 지웁니다.
// 중간에 멈춰도 다음 실행에서 이어서 정리되며, 사용자가 쓴 행은 내용·수식·메모 그대로 아래에 남습니다.
function refreshAgentGuide_(guide) {
  const defaults = agentGuideRows_();
  const previous = new Map([
    ['자료 출처', '아이폰 단축어가 전달한 카카오뱅크 앱 푸시만 기록합니다. 은행 거래내역이나 명세서를 옮긴 자료가 아니며, 전달되지 않은 알림은 나중에 채워지지 않습니다. 받은 문구는 원본알림에, 판독한 거래는 거래내역에 있습니다.'],
    ['지출 집계', '이번 달 지출(대시보드 B6)은 자동대조 H열의 변동 지출과 고정 지출에서 취소를 뺀 값이며, 분류가 본인 이체·중복 제외인 거래는 빠집니다. 같은 결제가 카드와 출금 알림으로 두 번 기록될 수 있으므로 미분류인 비슷한 쌍은 중복 가능성을 함께 알립니다.'],
    ['잔액', '현재 잔액(B4)은 마지막 거래 후 잔액 알림(없으면 설정의 기준 잔액)에 이후 거래를 더하고 뺀 추정값이며, 설정 B11의 마지막 잔액 알림 시각과 함께 읽습니다. 분류는 잔액에 영향을 주지 않고, 카드·취소 알림의 반영 여부는 설정 B6과 거래내역 L열을 따릅니다.'],
    ['확인 대기', '원본 미판독(B11)은 거래내역에 반영되지 않은 원본 알림 수로, 광고·결제 예정 같은 안내 문구와 처리 도중 멈춘 원본(처리결과 수신)을 포함합니다. 대조 확인 대기(B13)는 거래내역에 있는 거래 중 자동대조가 수동 확인으로 남기고 F열이 고정 지출·변동 지출·본인 이체로 분류되지 않은 건입니다. 두 수는 겹치지 않으며, 원본 미판독 수가 누락 거래 수를 뜻하지는 않습니다.']
  ]);
  if (!guide.getLastRow()) {
    guide.getRange(1, 1, defaults.length + 1, 2).setValues([GUIDE_HEADER, ...defaults]);
    guide.getRange(2, 1, defaults.length, 2).setWrap(true);
    guide.setFrozenRows(1);
    guide.setColumnWidth(1, 150).setColumnWidth(2, 620);
    return;
  }
  const width = Math.max(2, guide.getLastColumn());
  const range = guide.getRange(1, 1, guide.getLastRow(), width);
  const values = range.getValues();
  if (values[0][0] !== GUIDE_HEADER[0] || values[0][1] !== GUIDE_HEADER[1]) return;
  const formulas = range.getFormulas();
  const notes = range.getNotes();
  const legacy = new Set(legacyAgentGuideRows_().map(row => row.join('\u0000')));
  const stale = [];
  const kept = new Set();
  let leading = true;
  let legacyCount = 0;
  values.forEach((row, i) => {
    if (!i) return;
    const untouched = formulas[i].every(v => v === '') && notes[i].every(v => v === '') &&
      row.slice(2).every(v => v === '');
    const blank = untouched && row[0] === '' && row[1] === '';
    if (untouched && previous.has(row[0]) && previous.get(row[0]) === row[1]) {
      guide.getRange(i + 1, 2).setValue(defaults.find(([name]) => name === row[0])[1]);
    }
    // 머리글 바로 아래의 빈 행은 이전 실행에서 값 기록 전에 멈춘 삽입 행입니다.
    if (blank && leading) stale.push(i + 1);
    else if (untouched && legacy.has(row.slice(0, 2).join('\u0000'))) { stale.push(i + 1); legacyCount++; }
    else if (row[0] !== '') kept.add(String(row[0]));
    if (!blank) leading = false;
  });
  if (!legacyCount) return;
  const added = defaults.filter(([label]) => !kept.has(label));
  if (added.length) {
    guide.insertRowsAfter(1, added.length);
    guide.getRange(2, 1, added.length, 2).setValues(added).setWrap(true);
  }
  stale.reverse().forEach(row => guide.deleteRow(row + added.length));
}

function sortRecurringItems() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  checkHeader_(ss, '고정항목', 4, ITEM_HEADERS);
  const sheet = ss.getSheetByName('고정항목');
  if (!sheet || sheet.getLastRow() < 6) return;
  sheet.getRange(5, 1, sheet.getLastRow() - 4, sheet.getLastColumn()).sort([
    {column: 2, ascending: true}, {column: 4, ascending: false}, {column: 1, ascending: true}
  ]);
}

// 원본 표의 행 번호는 웹훅의 재전송 처리에 사용합니다. 계산 배열은 별도 탭에 둡니다.
function reconciliationLayout_() {
  const formula = s => s.replace(/\n\s*/g, '');
  const tx = '=IFNA(FILTER(CHOOSECOLS(거래내역!A2:F,1,2,3,5,6),ISNUMBER(거래내역!A2:A)),"")';
  const candidate = formula(`=IFNA(LET(
    dates,FILTER(A2:A,ISNUMBER(A2:A)),rowCount,ROWS(dates),
    items,IFNA(FILTER(고정항목!A5:I,고정항목!A5:A<>""),{"","","","","","","","",""}),
    names,CHOOSECOLS(items,1),kinds,CHOOSECOLS(items,2),days,CHOOSECOLS(items,3),fees,CHOOSECOLS(items,4),
    starts,CHOOSECOLS(items,6),ends,CHOOSECOLS(items,7),allowed,CHOOSECOLS(items,9),
    rules,대조규칙!A2:F,
    patterns,ARRAYFORMULA(IFNA(VLOOKUP(names,rules,3,FALSE),"")),
    lower,ARRAYFORMULA(IFNA(VLOOKUP(names,rules,4,FALSE),0)*1),
    upper,ARRAYFORMULA(IFNA(VLOOKUP(names,rules,5,FALSE),0)*1),
    groups,ARRAYFORMULA(IFNA(VLOOKUP(names,rules,6,FALSE),"")),
    MAP(dates,B2:INDEX(B:B,rowCount+1),C2:INDEX(C:C,rowCount+1),D2:INDEX(D:D,rowCount+1),E2:INDEX(E:E,rowCount+1),
      LAMBDA(stamp,typ,amt,party,tag,IF(OR(tag="중복 제외",tag="수동 확인",party=""),"",LET(
        first,EOMONTH(stamp,-1)+1,last,EOMONTH(stamp,0),
        eligible,ARRAYFORMULA((names<>"")*(fees>0)*(starts<=last)*(((ends="")+(ends>=first))>0)*
          (((allowed="")+REGEXMATCH(","&SUBSTITUTE(allowed," ","")&",",","&MONTH(stamp)&","))>0)*
          (patterns<>"")*IFERROR(REGEXMATCH(TO_TEXT(party),patterns),FALSE)*
          IF(typ="입금",kinds="수입",((typ="출금")+(typ="카드")+(typ="취소"))*(kinds="지출")*
            (((typ="취소")+(days="")+(ABS(DAY(stamp)-IF(days>DAY(last),DAY(last),days))<=3))>0))),
        hits,ARRAYFORMULA(eligible*(amt>=ROUND(fees*(1-lower),6))*(amt<=ROUND(fees*(1+upper),6))),
        bundles,IFNA(UNIQUE(FILTER(groups,eligible,groups<>"")),""),
        combined,MAP(bundles,LAMBDA(grp,IF(OR(grp="",typ<>"입금"),FALSE,LET(
          parts,ARRAYFORMULA(eligible*(groups=grp)),total,SUMPRODUCT(parts,fees),
          AND(SUM(parts)>1,amt>=ROUND(total*0.80,6),amt<=ROUND(total*1.10,6)))))),
        bundleCount,SUMPRODUCT(--combined),
        IF(bundleCount+SUM(hits)>1,"복수 후보",IF(bundleCount=1,"합산 · "&INDEX(FILTER(bundles,combined),1),IFNA(INDEX(FILTER(names,hits),1),"")))
      ))))),"")`);
  const result = formula(`=IFNA(MAP(FILTER(A2:A,ISNUMBER(A2:A)),FILTER(B2:B,ISNUMBER(A2:A)),FILTER(F2:F,ISNUMBER(A2:A)),FILTER(E2:E,ISNUMBER(A2:A)),
    LAMBDA(stamp,typ,item,tag,IF(item="","",IF(LEFT(item,5)="합산 · ",IF(tag="합산 수령 확인","합산 수령 확인","수동 확인"),IF(item="복수 후보","수동 확인",
      IF(OR(typ="취소",COUNTIFS(F2:F,SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(item,"~","~~"),"*","~*"),"?","~?"),A2:A,">="&EOMONTH(stamp,-1)+1,A2:A,"<"&EOMONTH(stamp,0)+1)<>1),"수동 확인",
        IF(typ="입금","수령 추정","결제 확인"))))))),"")`);
  const spending = formula(`=IFNA(MAP(FILTER(B2:B,ISNUMBER(A2:A)),FILTER(D2:D,ISNUMBER(A2:A)),FILTER(E2:E,ISNUMBER(A2:A)),
    FILTER(F2:F,ISNUMBER(A2:A)),FILTER(G2:G,ISNUMBER(A2:A)),
    LAMBDA(typ,party,tag,item,state,IFS(tag="중복 제외","중복 제외",tag="본인 이체","본인 이체",
      OR(tag="고정 지출",tag="변동 지출"),IF(typ="입금","입금",tag),
      AND(OR(typ="입금",typ="출금"),party<>"",IFNA(XMATCH(party,대조규칙!G2:G,0),0)>0),"본인 이체",
      AND(typ="입금",state="수령 추정",IFNA(VLOOKUP(item,대조규칙!A2:B,2,FALSE),"")="다른 계좌"),"본인 이체",typ="입금","입금",
      state="결제 확인","고정 지출",TRUE,"변동 지출"))),"")`);
  const current = formula(`=IFNA(LET(first,EOMONTH(TODAY(),-1)+1,last,EOMONTH(TODAY(),0),months,고정항목!I5:I,
    items,FILTER(고정항목!A5:D,고정항목!A5:A<>"",ISNUMBER(고정항목!D5:D),고정항목!F5:F<=last,
      ((고정항목!G5:G="")+(고정항목!G5:G>=first))>0,
      ((months="")+REGEXMATCH(","&SUBSTITUTE(months," ","")&",",","&MONTH(first)&","))>0),
    names,CHOOSECOLS(items,1),kinds,CHOOSECOLS(items,2),
    accounts,ARRAYFORMULA(IFNA(VLOOKUP(names,대조규칙!A2:B,2,FALSE),"미지정")),
    state,MAP(names,kinds,LAMBDA(item,kind,LET(key,SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(item,"~","~~"),"*","~*"),"?","~?"),
      IF(COUNTIFS('결제·수령확인'!A2:A,">="&first,'결제·수령확인'!A2:A,"<"&last+1,'결제·수령확인'!B2:B,key,'결제·수령확인'!C2:C,TRUE),"직접 확인",
        IF(${groupPaid_('first','last+1')},"직접 확인",IF(COUNTIFS(F2:F,key,G2:G,IF(kind="수입","수령 추정","결제 확인"),A2:A,">="&first,A2:A,"<"&last+1),IF(kind="수입","수령 추정","결제 확인"),"미완료")))))),
    HSTACK(names,kinds,accounts,CHOOSECOLS(items,4),state)),"")`);
  const net = group => '=SUMIFS(C2:C,H2:H,"'+group+'",A2:A,">="&EOMONTH(TODAY(),-1)+1,A2:A,"<"&TODAY()+1)-2*SUMIFS(C2:C,H2:H,"'+group+'",B2:B,"취소",A2:A,">="&EOMONTH(TODAY(),-1)+1,A2:A,"<"&TODAY()+1)';
  const pending = (type, account) => '=SUMIFS(P2:P,N2:N,"'+type+'",O2:O,"'+account+'",Q2:Q,"미완료")';
  return {tx,candidate,result,spending,current, metrics:[
    ['이번 달 변동 지출', net('변동 지출')], ['이번 달 고정 지출 실적', net('고정 지출')],
    ['이번 달 관측 일수', '=IF(COUNTIFS(A2:A,">="&EOMONTH(TODAY(),-1)+1,A2:A,"<"&TODAY()+1),TODAY()-MAX(INT(MIN(A2:A)),EOMONTH(TODAY(),-1)+1)+1,0)'],
    ['변동 지출 일평균', '=IF(K4>0,MAX(0,K2/K4),"수집 대기")'],
    ['수집 계좌 남은 수입', pending('수입','수집 계좌')], ['수집 계좌 남은 지출', pending('지출','수집 계좌')],
    ['다른 계좌 남은 수입', pending('수입','다른 계좌')], ['미지정 계좌 미완료 건수', '=COUNTIFS(M2:M,"<>",O2:O,"<>수집 계좌",O2:O,"<>다른 계좌",Q2:Q,"미완료")']
  ]};
}

function setupReconciliation_(ss, dashboard) {
  const sheet = ss.getSheetByName('자동대조'), rules = ss.getSheetByName('대조규칙');
  const range = rules.getRange('B2:B');
  range.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['수집 계좌','다른 계좌'], true).setAllowInvalid(false).build());
  rules.getRange('D2:E').setNumberFormat('0%');
  if (rules.getRange('G1').isBlank()) rules.getRange('G1').setValue('본인 계좌 상대방 표기');
  const ledger = ss.getSheetByName(SHEET_NAMES.transactions);
  if (sheet.getMaxRows() < ledger.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), ledger.getMaxRows()-sheet.getMaxRows());
  const category = ledger.getRange('F2:F');
  if (!ledger.getRange('F2').getDataValidation()) category.setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['미분류','본인 이체','고정 지출','변동 지출','합산 수령 확인','수동 확인','중복 제외'], true).setAllowInvalid(true).build());
  const layout = reconciliationLayout_();
  for (const [address,key] of Object.entries({A2:'tx',F2:'candidate',G2:'result',H2:'spending',M2:'current'})) {
    if (sheet.getRange(address).isBlank()) sheet.getRange(address).setFormula(layout[key]);
  }
  sheet.getRange('J1:K1').setValues([['월말 예측 근거','값']]);
  sheet.getRange('J2:K9').setValues(layout.metrics);
  sheet.getRange('M1:Q1').setValues([['이번 달 항목','구분','반영 계좌','예정액','상태']]);
  sheet.getRange('A2:A').setNumberFormat(DATE_FORMAT);
  sheet.getRange('C2:C').setNumberFormat('#,##0');
  sheet.getRange('K2:K9').setNumberFormat('#,##0');
  sheet.setColumnWidth(1,165).setColumnWidth(4,170).setColumnWidth(6,155).setColumnWidth(10,195);
  rules.setColumnWidth(1,175).setColumnWidth(3,240).setColumnWidth(6,155).setColumnWidth(7,185);
  const plan = ss.getSheetByName('월간계획'), tracking = plan.getRange('H12');
  const normalize = s => s.replace(/'([^']+)'!/g,'$1!').replace(/\s+/g,'');
  const spendClass = sheet.getRange('H2');
  if (sha256_(normalize(spendClass.getFormula())) === 'RCSGfWX4Unt78wY9IcdtPgDLfVysabsgUvAmVlrnoNU') spendClass.setFormula(layout.spending);
  // 이전 공개 버전의 기본 수식만 교체합니다. 직접 변경한 수식은 보존합니다.
  if (sha256_(normalize(tracking.getFormula())) === 'UUhj6pwf9bK3LDjka3Ec7ba6EsVVxtBV0q4SbCvhw04') tracking.setFormula(paymentTrackingFormula_());
  const summary = plan.getRange('B8');
  if (summary.getFormula().includes('COUNTIF(H12:H,"결제 완료")') && !summary.getFormula().includes('수령 추정')) {
    summary.setFormula(summary.getFormula()+'&" · 수령 추정 "&COUNTIF(H12:H,"수령 추정")');
  }
  const oldSpend = '='+monthTotal_('출금')+'+'+monthTotal_('카드')+'-'+monthTotal_('취소');
  const oldForecast = '=IF(ISNUMBER(B4),B4-B8*(EOMONTH(TODAY(),0)-TODAY()),"기준 잔액 필요")';
  if (normalize(dashboard.getRange('B6').getFormula()) === normalize(oldSpend)) dashboard.getRange('B6').setFormula('=자동대조!K2+자동대조!K3');
  const daily = dashboard.getRange('B8');
  if (normalize(daily.getFormula()) === '=IFERROR(B6/DAY(TODAY()),0)') {
    daily.setFormula(DAILY_SPENDING_FORMULA);
  }
  const label = dashboard.getRange('A8');
  if (['일평균 지출', '일평균 변동 소비 (월초 기준)'].includes(label.getValue()) &&
      normalize(daily.getFormula()) === DAILY_SPENDING_FORMULA) label.setValue(DAILY_SPENDING_LABEL);
  if (normalize(dashboard.getRange('B9').getFormula()) === normalize(oldForecast)) dashboard.getRange('B9').setFormula(forecastFormula_());
  const rawCount = dashboard.getRange('B11');
  const previousRawCount = '=COUNTIF(원본알림!F2:F,"거래 패턴 미확인")+COUNTIF(원본알림!F2:F,"수신")';
  if (normalize(rawCount.getFormula()) === normalize(previousRawCount)) {
    rawCount.setFormula(rawReviewFormula_());
  }
  // 이전 기본 검토 건수는 원본의 미판독만 셌습니다. 기본 표를 쓰는 경우에만 이름과 범위를 바꾸고 대조 건수를 따로 둡니다.
  if (dashboard.getRange('A11').getValue() === '검토할 원본 알림' &&
      normalize(dashboard.getRange('B11').getFormula()) === normalize('=COUNTIF(원본알림!F2:F,"거래 패턴 미확인")')) {
    dashboard.getRange('A11:B11').setValues([[RAW_REVIEW_LABEL, rawReviewFormula_()]]);
  }
  if (dashboard.getRange('A12').getValue() === '데이터 상태' &&
      dashboard.getRange('A13').isBlank() && dashboard.getRange('B13').isBlank()) {
    dashboard.getRange('A13:B13').setValues([[MATCH_REVIEW_LABEL, matchReviewFormula_()]]);
  }
}

function groupLabel_() {
  return '"합산 · "&IFNA(VLOOKUP(item,대조규칙!A2:F,6,FALSE),"")';
}

function groupPaid_(start, end) {
  return 'AND(kind="수입",COUNTIFS(자동대조!G2:G,"합산 수령 확인",자동대조!F2:F,'+groupLabel_()+',자동대조!A2:A,">="&'+start+',자동대조!A2:A,"<"&('+end+'))>0)';
}

function forecastFormula_() {
  return '=IF(NOT(ISNUMBER(B4)),"기준 잔액 필요",IF(자동대조!K9>0,"고정항목 계좌 확인",IF(ISNUMBER(자동대조!K5),ROUND(B4+자동대조!K6-자동대조!K7-자동대조!K5*(EOMONTH(TODAY(),0)-TODAY()),0),"수집 대기")))';
}

// 입력은 고정항목에만 두고, 월간계획은 기준월에 맞는 행을 펼쳐 표시합니다.
function monthlyScheduleFormula_() {
  return `=IFNA(LET(
    monthstart,EOMONTH($B$2,-1)+1,monthend,EOMONTH(monthstart,0),months,'고정항목'!I5:I,
    items,FILTER('고정항목'!A5:K,'고정항목'!A5:A<>"",'고정항목'!D5:D<>"",
      '고정항목'!F5:F<=monthend,(('고정항목'!G5:G="")+('고정항목'!G5:G>=monthstart))>0,
      ((months="")+REGEXMATCH(","&SUBSTITUTE(months," ","")&",",","&MONTH(monthstart)&","))>0),
    days,CHOOSECOLS(items,3),due,ARRAYFORMULA(IF(ISNUMBER(days),IF(days>DAY(monthend),monthend,monthstart+days-1),"일자 미정")),
    currency,CHOOSECOLS(items,10),charge,CHOOSECOLS(items,11),
    foreignfee,ARRAYFORMULA(IF(currency="","",currency&" "&IF(MOD(charge,1)=0,TEXT(charge,"#,##0"),TEXT(charge,"#,##0.00")))),
    SORT(HSTACK(due,CHOOSECOLS(items,2,1,4,5),foreignfee,CHOOSECOLS(items,8)),2,TRUE,4,FALSE,3,TRUE)),"")`.replace(/\n\s*/g, '');
}

function setupMonthlyPlan_(ss) {
  const items = ss.getSheetByName('고정항목') || ss.insertSheet('고정항목');
  const plan = ss.getSheetByName('월간계획') || ss.insertSheet('월간계획');
  // 헤더를 먼저 기록하면 설치가 중단돼도 다음 실행에서 같은 탭을 이어서 구성할 수 있습니다.
  if (!items.getLastRow()) items.getRange(4, 1, 1, ITEM_HEADERS.length).setValues([ITEM_HEADERS]);
  if (!plan.getLastRow()) plan.getRange(11, 1, 1, PLAN_HEADERS.length).setValues([PLAN_HEADERS]);
  if (items.getRange('A1').isBlank()) initializeRecurringItems_(items);
  if (plan.getRange('A1').isBlank()) initializePlanView_(plan);
  const payments = ensureSheet_(ss, '결제·수령확인', PAYMENT_HEADERS);
  const dateRule = SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build();
  payments.getRange('A2:A').setNumberFormat('yyyy-mm').setDataValidation(dateRule);
  payments.getRange('B2:B').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInRange(items.getRange('A5:A'), true).setAllowInvalid(false).build());
  payments.getRange('C2:C').setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
  payments.getRange('D2:D').setNumberFormat('yyyy-mm-dd').setDataValidation(dateRule);
  payments.getRange('E2:E').setNumberFormat('#,##0"원"');
  [120, 195, 75, 150, 150, 320].forEach((width, i) => payments.setColumnWidth(i + 1, width));
  const columns = plan.getMaxColumns();
  if (columns < 9) plan.insertColumnsAfter(columns, 9 - columns);
  if (plan.getRange('H11').isBlank()) plan.getRange('H11:I11').setValues([['진행 상태', '다음 예정일']]);
  if (plan.getRange('H12').isBlank()) plan.getRange('H12').setFormula(paymentTrackingFormula_());
  plan.getRange('H11:I11').setFontWeight('bold').setBackground('#e8f0f4');
  plan.getRange('I12:I').setNumberFormat('yyyy-mm-dd');
  plan.setColumnWidth(8, 155).setColumnWidth(9, 135);
  if (plan.getRange('A8').isBlank() && plan.getRange('B8').isBlank()) {
    plan.getRange('A8:B8').setValues([['결제·수령 확인', '="결제 "&COUNTIF(H12:H,"결제 완료")&"/"&COUNTIF(B12:B,"지출")&" · 수령 "&COUNTIF(H12:H,"수령 완료")&"/"&COUNTIF(B12:B,"수입")']]);
  }
  if (plan.getRange('C8').isBlank()) {
    plan.getRange('C8').setFormula('=HYPERLINK("#gid=' + payments.getSheetId() + '","결제·수령 체크하기")');
  }
}

// 대상월과 항목명으로 확인 기록을 조회하므로 화면을 정렬해도 다른 항목에 붙지 않습니다.
function paymentTrackingFormula_() {
  return `=IFNA(LET(
    period,EOMONTH($B$2,-1)+1,
    names,FILTER(C12:C,C12:C<>""),types,FILTER(B12:B,C12:C<>""),due,FILTER(A12:A,C12:C<>""),
    paidNames,'결제·수령확인'!B2:B,paidDates,'결제·수령확인'!A2:A,checked,'결제·수령확인'!C2:C,
    states,MAP(names,types,due,LAMBDA(item,kind,bill,
      IF(OR(SUMPRODUCT((paidNames=item)*(checked=TRUE)*(paidDates>=period)*(paidDates<EDATE(period,1)))>0,${groupPaid_('period','EDATE(period,1)')}),IF(kind="수입","수령 완료","결제 완료"),
        IF(SUMPRODUCT((자동대조!F2:F=item)*(자동대조!G2:G=IF(kind="수입","수령 추정","결제 확인"))*(자동대조!A2:A>=period)*(자동대조!A2:A<EDATE(period,1)))>0,IF(kind="수입","수령 추정","결제 완료"),
          IF(N(bill)<=0,"일자 미정",IF(bill<TODAY(),"예정일 지남 · 미확인",IF(bill=TODAY(),"오늘 예정",IF(kind="수입","수령 예정","결제 예정")))))))),
    upcoming,MAP(names,types,due,states,LAMBDA(item,kind,bill,state,
      IF(AND(RIGHT(state,2)<>"완료",state<>"수령 추정"),IF(N(bill)>0,bill,"일자 미정"),LET(
        rules,FILTER('고정항목'!C5:I,'고정항목'!A5:A=item,'고정항목'!B5:B=kind,'고정항목'!D5:D<>""),
        days,CHOOSECOLS(rules,1),starts,CHOOSECOLS(rules,4),ends,CHOOSECOLS(rules,5),allowed,CHOOSECOLS(rules,7),
        known,VSTACK(IFNA(FILTER(paidDates,paidNames=item,checked=TRUE,ISNUMBER(paidDates)),period),
          IFNA(FILTER(자동대조!A2:A,자동대조!F2:F=item,자동대조!G2:G=IF(kind="수입","수령 추정","결제 확인")),period),
          IFNA(FILTER(자동대조!A2:A,자동대조!F2:F=(${groupLabel_()}),자동대조!G2:G="합산 수령 확인"),period)),
        paidMonths,ARRAYFORMULA(EOMONTH(known,-1)+1),
        horizon,MAX(period,MAX(starts),MAX(paidMonths)),
        span,12*(YEAR(horizon)-YEAR(period))+MONTH(horizon)-MONTH(period)+12,
        months,ARRAYFORMULA(DATE(YEAR(period),MONTH(period)+SEQUENCE(span),1)),
        dayAt,LAMBDA(m,IFNA(N(INDEX(FILTER(days,starts<=EOMONTH(m,0),((ends="")+(ends>=m))>0,
          ((allowed="")+REGEXMATCH(","&SUBSTITUTE(allowed," ","")&",",","&MONTH(m)&","))>0),1)),-1)),
        nextMonth,IFNA(INDEX(FILTER(months,MAP(months,LAMBDA(m,AND(ISNA(MATCH(m,paidMonths,0)),dayAt(m)>=0)))),1),0),
        IF(nextMonth=0,"일정 없음",IF(dayAt(nextMonth)=0,"일자 미정",MIN(nextMonth+dayAt(nextMonth)-1,EOMONTH(nextMonth,0))))
      )))),
    HSTACK(states,upcoming)),"")`.replace(/\n\s*/g, '');
}

function initializeRecurringItems_(items) {
  items.getRange('A2:A3').setValues([
    ['항목을 입력한 뒤 시트 메뉴의 고정항목 금액순 정렬을 사용할 수 있습니다.'],
    ['적용월은 매월이면 비우고, 특정 달에만 적용하면 월 번호를 쉼표로 구분해 입력하세요.']
  ]);
  items.setFrozenRows(4);
  const list = values => SpreadsheetApp.newDataValidation().requireValueInList(values, true).setAllowInvalid(false).build();
  items.getRange('B5:B').setDataValidation(list(['수입', '지출']));
  items.getRange('E5:E').setDataValidation(list(['고정', '환율 연동', '변동 예상']));
  items.getRange('C5:C').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireFormulaSatisfied('=OR(C5="",AND(ISNUMBER(C5),C5=INT(C5),C5>=1,C5<=31))').setAllowInvalid(false).build());
  items.getRange('D5:D').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireNumberGreaterThanOrEqualTo(0).setAllowInvalid(false).build()).setNumberFormat('#,##0"원"');
  const dateRule = SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build();
  items.getRange('F5:G').setDataValidation(dateRule).setNumberFormat('yyyy-mm');
  items.getRange('I5:I').setNumberFormat('@');
  items.getRange('K5:K').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireNumberGreaterThanOrEqualTo(0).setAllowInvalid(false).build()).setNumberFormat('#,##0.00');
  [190, 80, 85, 120, 110, 95, 95, 300, 170, 85, 110].forEach((width, i) => items.setColumnWidth(i + 1, width));
  items.getRange('A4:K4').setFontWeight('bold').setBackground('#e8f0f4');
  items.getRange('A1').setValue('월 고정 수입·지출');
}

function initializePlanView_(plan) {
  plan.getRange('A2').setValue('계획 기준월');
  if (plan.getRange('B2').isBlank()) plan.getRange('B2').setFormula('=EOMONTH(TODAY(),-1)+1');
  plan.getRange('B2').setNumberFormat('yyyy-mm').setDataValidation(
    SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build());
  plan.getRange('A4:B7').setValues([
    ['예정 수입', '=SUMIF(B12:B,"수입",D12:D)'],
    ['예정 지출', '=SUMIF(B12:B,"지출",D12:D)'],
    ['고정 지출 후 잔여액', '=B4-B5'],
    ['환율 연동 지출', '=SUMIFS(D12:D,B12:B,"지출",E12:E,"환율 연동")']
  ]);
  plan.getRange('A9').setValue('실제 입출금은 거래내역에서 확인하세요. 본인 계좌 간 이체는 수입과 구분합니다.');
  plan.getRange('A12').setFormula(monthlyScheduleFormula_());
  plan.getRange('A12:A').setNumberFormat('m"월 "d"일"');
  plan.getRange('B4:B7').setNumberFormat('#,##0"원"');
  plan.getRange('D12:D').setNumberFormat('#,##0"원"');
  [150, 120, 200, 120, 110, 130, 300].forEach((width, i) => plan.setColumnWidth(i + 1, width));
  plan.getRange('A11:G11').setFontWeight('bold').setBackground('#e8f0f4');
  plan.getRange('A1').setValue('월간 고정 수입·지출 계획');
}

function issueDeviceToken() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SPREADSHEET_ID')) {
    ui.alert('먼저 Apps Script에서 setup 함수를 실행하세요.');
    return;
  }
  if (props.getProperty('TOKEN_SHA256') &&
      ui.alert('토큰 교체', '기존 단축어는 새 토큰을 입력한 후 다시 수집합니다. 교체할까요?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  props.setProperty('TOKEN_SHA256', sha256_(token));
  // 토큰은 16진수만 포함하며 이 대화상자에서 한 번만 표시됩니다.
  const html = HtmlService.createHtmlOutput(
    '<p>아래 값을 복사해 아이폰 단축어의 <b>secret</b>에 넣으세요.</p>' +
    '<label>기기 토큰<br><textarea readonly rows="3" style="width:95%" onclick="this.select()">' +
    token + '</textarea></label><p>닫은 뒤에는 새 토큰을 발급할 수 있습니다.</p>'
  ).setWidth(420).setHeight(190);
  ui.showModalDialog(html, '기기 토큰');
}

// 명세서는 소유자가 선택한 한 계좌의 연속된 행만 읽습니다. 메일 접근 권한은 사용하지 않습니다.
function importSelectedStatement() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const input = ss.getActiveRange();
  if (!input || input.getSheet().getName() !== '명세서 입력' || ![6, 7].includes(input.getNumColumns())) {
    throw new Error('명세서 입력 탭에서 거래시각부터 내용 또는 메모까지 데이터 행만 선택하세요.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let result;
  try {
    result = importStatementRows_(ss, input.getValues(), input.getRow());
  } finally {
    try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  }
  SpreadsheetApp.getUi().alert('명세서 ' + result.total + '건 중 ' + result.added + '건 추가, ' +
    (result.total - result.added) + '건은 이미 장부에 있습니다.');
}

function statementTime_(value) {
  if (value && typeof value.getTime === 'function' && Number.isFinite(value.getTime())) return value;
  const match = /^(\d{4})[.-](\d{2})[.-](\d{2})[ T](\d{2}:\d{2}:\d{2})$/.exec(String(value).trim());
  if (!match) return null;
  const local = match[1] + '-' + match[2] + '-' + match[3] + 'T' + match[4];
  const date = new Date(local + '+09:00');
  return Number.isFinite(date.getTime()) && seoulStamp_(date) === local ? date : null;
}

function seoulStamp_(date) {
  return new Date(date.getTime() + 9 * 3600000).toISOString().slice(0, 19);
}

function statementWon_(value) {
  const digits = String(value).trim();
  if (!/^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)$/.test(digits)) return NaN;
  const n = Number(digits.replace(/,/g, ''));
  return Number.isSafeInteger(n) ? n : NaN;
}

function readStatementRow_(cells, sheetRow) {
  const [stamp, direction, amount, balance, kind, party, memo] = cells;
  const date = statementTime_(stamp), signed = statementWon_(amount), after = statementWon_(balance);
  if (!date || !Number.isFinite(after) || !Number.isFinite(signed) || signed === 0 ||
      direction !== (signed > 0 ? '입금' : '출금')) {
    throw new Error('명세서 ' + sheetRow + '행의 거래시각, 입출금 구분, 부호 있는 원화 금액과 잔액을 확인하세요.');
  }
  const type = signed > 0 ? (/취소/.test(kind) ? '취소' : '입금') : (/체크카드결제/.test(kind) ? '카드' : '출금');
  return [date, type, Math.abs(signed), after, safeText_(party), '미분류',
    safeText_([kind, memo].filter(Boolean).join(' · ')), STATEMENT_SOURCE, '명세서 기록', '',
    'statement:' + seoulStamp_(date) + ':' + signed + ':' + after, 'Y'];
}

function signedAmount_(row) {
  return ['입금', '취소'].includes(row[1]) ? row[2] : -row[2];
}

function ledgerIndex_(ledger, statementsOnly) {
  const byAmount = new Map();
  const count = ledger.getLastRow() - 1;
  if (count <= 0) return byAmount;
  ledger.getRange(2, 1, count, 12).getValues().forEach((row, i) => {
    if (!row[0] || typeof row[0].getTime !== 'function' ||
        (statementsOnly && row[7] !== STATEMENT_SOURCE)) return;
    const amount = signedAmount_(row);
    if (!byAmount.has(amount)) byAmount.set(amount, []);
    byAmount.get(amount).push({row, number: i + 2});
  });
  return byAmount;
}

// 명세서에 시각·잔액·거래처가 모두 맞는 기존 거래가 단 하나일 때만 같은 건으로 봅니다.
function matchStatementRow_(input, byAmount) {
  const normalize = name => String(name || '').trim().normalize('NFC');
  const party = normalize(input[4]);
  const candidates = [];
  let similarAtAnotherTime = false;
  for (const entry of byAmount.get(signedAmount_(input)) || []) {
    const other = entry.row;
    const sameKey = input[10] && other[10] === input[10];
    if (!sameKey && input[7] === STATEMENT_SOURCE && other[7] === STATEMENT_SOURCE) continue;
    const gap = Math.abs(input[0].getTime() - other[0].getTime());
    const sameParty = party !== '' && party === normalize(other[4]);
    const sameBalance = Number.isFinite(input[3]) && input[3] === other[3];
    if (sameKey || gap <= 5000) {
      candidates.push({number: entry.number, certain: sameKey ? (sameBalance && party === normalize(other[4])) :
        (gap <= 5000 && sameParty && sameBalance)});
    } else if (gap < 86400000 && (sameBalance ||
        (sameParty && (!Number.isFinite(input[3]) || !Number.isFinite(other[3]))))) {
      similarAtAnotherTime = true;
    }
  }
  if (!candidates.length) return similarAtAnotherTime ? -1 : 0;
  return candidates.length === 1 && candidates[0].certain ? candidates[0].number : -1;
}

function importStatementRows_(ss, values, firstRow) {
  const rows = values.map((r, i) => readStatementRow_(r, firstRow + i));
  const keys = new Set(rows.map(r => r[10]));
  if (!rows.length || keys.size !== rows.length) throw new Error('명세서 선택 범위가 비었거나 거래 키가 중복됩니다.');
  const continuous = list => list.every((r, i) => !i || (r[0] >= list[i-1][0] &&
    list[i-1][3] + signedAmount_(r) === r[3]));
  if (!continuous(rows) && !continuous(rows.reverse())) throw new Error('같은 계좌의 연속된 거래인지 시각과 잔액 순서를 확인하세요.');
  const ledger = ss.getSheetByName(SHEET_NAMES.transactions);
  const index = ledgerIndex_(ledger, false), used = new Set(), additions = [];
  for (const row of rows) {
    const match = matchStatementRow_(row, index);
    if (match < 0 || used.has(match)) {
      throw new Error(seoulStamp_(row[0]) + ' 거래에 대조가 필요합니다. 이번 선택은 기록하지 않았습니다.');
    }
    if (match) used.add(match);
    else additions.push(row);
  }
  if (additions.length) {
    const start = ledger.getLastRow() + 1;
    ensureLedgerRoom_(ss, ledger, start + additions.length - 1);
    ledger.getRange(start, 1, additions.length, 12).setValues(additions);
  }
  return {total: rows.length, added: additions.length};
}

function doGet() {
  return json_({ ok: true, service: 'kakaobank-push-ingest', method: 'POST' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const props = PropertiesService.getScriptProperties();
    const spreadsheetId = props.getProperty('SPREADSHEET_ID');
    const tokenHash = props.getProperty('TOKEN_SHA256');
    if (!spreadsheetId || !tokenHash) {
      return json_({ ok: false, error: 'not_configured' });
    }

    const rawPayload = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    if (rawPayload.length > 24000) return json_({ ok: false, error: 'too_large' });
    let payload;
    try { payload = JSON.parse(rawPayload); } catch (_) { return json_({ ok: false, error: 'invalid_json' }); }
    if (!payload || typeof payload !== 'object' || Array.isArray(payload)) return json_({ ok: false, error: 'invalid_json' });
    if (!safeEquals_(sha256_(String(payload.secret || '')), tokenHash)) {
      return json_({ ok: false, error: 'unauthorized' });
    }

    const title = safeText_(payload.title || '');
    const subtitle = safeText_(payload.subtitle || '');
    const body = safeText_(payload.body || '');
    const bundleId = safeText_(payload.bundleId || '');
    if (bundleId !== BANK_BUNDLE) return json_({ ok: false, error: 'wrong_app' });
    const receivedAt = parseDate_(payload.receivedAt);
    if (!receivedAt) return json_({ ok: false, error: 'invalid_date' });
    const combined = [title, subtitle, body].filter(Boolean).join('\n').trim().normalize('NFC');
    if (!combined) return json_({ ok: false, error: 'empty_notification' });

    if (/(인증\s*(번호|코드)|일회[용성]\s*(비밀|인증)|OTP|verification code)/i.test(combined)) {
      return json_({ ok: true, ignored: true });
    }
    lock.waitLock(15000);
    const digestInput = [bundleId, receivedAt.toISOString(), title, subtitle, body].join('|');
    const dedupeKey = sha256_(digestInput);
    const ss = SpreadsheetApp.openById(spreadsheetId);
    const rawSheet = ss.getSheetByName(SHEET_NAMES.raw);
    const txSheet = ss.getSheetByName(SHEET_NAMES.transactions);
    const settings = ss.getSheetByName(SHEET_NAMES.settings);
    if (!rawSheet || !txSheet || !settings) throw new Error('필수 시트가 없습니다. setup()을 다시 실행하세요.');

    if (payload.probe === true) {
      return json_({ ok: true, probe: true, parsed: parseKakaoNotification_(combined) });
    }
    let rawRow = findKey_(rawSheet, 8, dedupeKey);
    if (rawRow && rawSheet.getRange(rawRow, 6).getValue() !== '수신') {
      return json_({ ok: true, duplicate: true });
    }
    if (!rawRow) {
      rawRow = rawSheet.getLastRow() + 1;
      ensureRows_(rawSheet, rawRow);
      rawSheet.getRange(rawRow, 1, 1, 8).setValues([[
        receivedAt, bundleId, title, subtitle, body, '수신', '', dedupeKey
      ]]);
    }
    const parsed = parseKakaoNotification_(combined);
    let transactionRow = '';
    if (!parsed.review && parsed.amount > 0) {
      transactionRow = findKey_(txSheet, 11, dedupeKey);
      // 과거 명세서를 먼저 반영한 뒤 같은 푸시가 늦게 도착할 수도 있습니다.
      if (!transactionRow && findKey_(txSheet, 8, STATEMENT_SOURCE)) {
        const match = matchStatementRow_([receivedAt, parsed.type, parsed.amount, parsed.balance, safeText_(parsed.counterparty)],
          ledgerIndex_(txSheet, true));
        if (match !== 0) {
          rawSheet.getRange(rawRow, 6, 1, 2).setValues([[match > 0 ? '명세서와 대조' : '명세서 대조 필요', match > 0 ? match : '']]);
          settings.getRange('B8').setValue('웹훅 수신 활성');
          return json_({ok:true, rawRow, transactionRow:match > 0 ? match : '', reviewRequired:match < 0});
        }
      }
      if (!transactionRow) {
        transactionRow = txSheet.getLastRow() + 1;
        ensureLedgerRoom_(ss, txSheet, transactionRow);
        if (parsed.type === '카드' && settings.getRange('B6').getValue() === 'Y') parsed.balanceImpact = 'Y';
        txSheet.getRange(transactionRow, 1, 1, 12).setValues([[
          receivedAt, parsed.type, parsed.amount, parsed.balance,
          safeText_(parsed.counterparty), '미분류', '', '카카오뱅크 앱 푸시',
          '자동분류', rawRow, dedupeKey, parsed.balanceImpact
        ]]);
      }
      rawSheet.getRange(rawRow, 6, 1, 2).setValues([['거래내역 추가', transactionRow]]);
    } else {
      rawSheet.getRange(rawRow, 6).setValue('거래 패턴 미확인');
    }

    settings.getRange('B8').setValue('웹훅 수신 활성');
    return json_({
      ok: true,
      duplicate: false,
      rawRow: rawRow,
      transactionRow: transactionRow,
      parsedType: parsed.type,
      amount: parsed.amount,
      hasBalance: parsed.balance !== '',
      reviewRequired: parsed.review
    });
  } catch (err) {
    return json_({ ok: false, error: 'server_error' });
  } finally {
    if (lock.hasLock()) { try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); } }
  }
}

function counterpartyFromNotice_(lines, type) {
  const unique = values => {
    const names = [...new Set(values.map(value => value.trim()).filter(Boolean))];
    return names.length === 1 ? names[0] : '';
  };
  const card = /^(?:카카오뱅크\s*)?(?:체크카드|신용카드|카드)\s*(?:\([^)]*\)|\[[^\]]*\])?\s*[|｜]\s*(.+)$/;
  const account = /^(?:카카오뱅크\s*)?(?:입출금통장|입출금계좌|모임통장|개인사업자통장|저금통|세이프박스|통장|계좌)\s*(?:\([^)]*\)|\[[^\]]*\])?$/;
  const labels = type === '입금' ? /^(?:보낸\s*(?:분|사람)|입금자(?:명)?|송금인|의뢰인)\s*[:：]\s*(.+)$/ :
    type === '출금' ? /^(?:받는\s*(?:분|사람)|수취인(?:명)?|받는\s*이|거래처|가맹점(?:명)?|사용처|결제처)\s*[:：]\s*(.+)$/ :
    /^(?:가맹점(?:명)?|사용처|결제처|거래처)\s*[:：]\s*(.+)$/;
  const explicit = [];
  let hasStructure = false;
  for (const line of lines) {
    const merchant = line.match(card);
    const labelled = line.match(labels);
    if (merchant || labelled) {
      hasStructure = true;
      if (labelled) explicit.push(labelled[1]);
      if (merchant && (type === '카드' || type === '취소' || type === '출금')) explicit.push(merchant[1]);
    }
    const parts = line.split(/\s*(?:→|←|->|<-)\s*/);
    if (parts.length === 1) continue;
    hasStructure = true;
    if (parts.length !== 2) continue;
    const [from, to] = /←|<-/.test(line) ? parts.reverse() : parts;
    if (type === '입금' && account.test(to) && !account.test(from)) explicit.push(from);
    if (type === '출금' && account.test(from) && !account.test(to)) explicit.push(to);
  }
  if (hasStructure) return unique(explicit);
  // 이름만 별도 줄로 오는 형식은 후보가 하나일 때만 사용합니다.
  return unique(lines.filter(line =>
    !/[0-9][0-9,]*\s*원|잔액|잔여|입금|출금|승인|취소|결제|이체|송금|카드|카카오뱅크|알림|안내|조회|확인하세요|이용내역|https?:|[:：|｜]/i.test(line) &&
    !/^\d{2,4}[./-]|^[\d\s*()-]+$/.test(line) && !account.test(line)
  ));
}

function notificationType_(text) {
  const direction = text.replace(/입출금|출금가능금액/g, ' ');
  if (/승인취소|결제취소|취소/.test(direction)) return '취소';
  if (/입금|받은|충전/.test(direction)) return '입금';
  if (/출금|보낸|인출/.test(direction)) return '출금';
  if (/체크카드|카드|승인|결제|사용/.test(direction)) return '카드';
  return '검토';
}

// 웹훅과 같은 잠금을 사용하고 원본 행·중복키·거래 유형·금액을 대조합니다.
function backfillCounterparties() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const tx = ss.getSheetByName(SHEET_NAMES.transactions);
    const raw = ss.getSheetByName(SHEET_NAMES.raw);
    if (!tx || !raw) throw new Error('거래내역 및 원본알림 탭을 확인하세요.');
    let filled = 0;
    if (tx.getLastRow() < 2 || raw.getLastRow() < 2) return filled;
    const rows = tx.getRange(2, 1, tx.getLastRow() - 1, 12).getValues();
    const originals = raw.getRange(2, 1, raw.getLastRow() - 1, 8).getValues();
    rows.forEach((row, i) => {
      const rawIndex = row[9];
      if (row[4] || !Number.isInteger(rawIndex) || !row[10]) return;
      const source = originals[rawIndex - 2];
      if (!source || source[1] !== 'com.kakaobank.channel' || source[5] !== '거래내역 추가' ||
          source[6] !== i + 2 || source[7] !== row[10]) return;
      const message = source.slice(2, 5).filter(Boolean).join('\n').normalize('NFC');
      const parsed = parseKakaoNotification_(message);
      if (parsed.review || !parsed.counterparty || parsed.type !== row[1] || parsed.amount !== row[2]) return;
      const cell = tx.getRange(i + 2, 5);
      if (!cell.isBlank()) return;
      cell.setValue(safeText_(parsed.counterparty));
      filled++;
    });
    console.log('거래처/상대방 보완 ' + filled + '건');
    return filled;
  } finally {
    try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  }
}

function parseKakaoNotification_(text) {
  const lines = String(text).split(/\r?\n/).map(s => s.trim()).filter(Boolean);
  const compact = lines.join(' ');

  const balancePattern = /(?:거래\s*후\s*잔액|잔여\s*잔액|잔액|출금가능금액)\s*[:：]?\s*([0-9][0-9,]*)\s*원?/g;
  const balances = [...compact.matchAll(balancePattern)];
  const balance = balances.length === 1 ? Number(balances[0][1].replace(/,/g, '')) : '';
  const transactionText = compact.replace(balancePattern, ' ');
  const amounts = [...transactionText.matchAll(/([0-9][0-9,]*)\s*원/g)];
  const amount = amounts.length === 1 ? Number(amounts[0][1].replace(/,/g, '')) : null;

  // 금액이 있는 거래 제목을 우선해 본문의 가맹점명이나 송금 명목으로 유형이 바뀌는 것을 방지합니다.
  const title = lines[0] || '';
  const titleIsTransaction = /^(?:카드\s*)?(?:입금|출금|결제\s*취소|승인\s*취소|취소|승인|결제)\s*[:：]?\s*[\d,]+\s*원\s*$/.test(title);
  const type = notificationType_(titleIsTransaction ? title : compact);
  const counterparty = counterpartyFromNotice_(lines, type);
  const review = !Number.isSafeInteger(amount) || amount <= 0 || type === '검토' || /예정|광고|이벤트|한도 안내|거절|실패|미승인|승인요청|결제 요청|예상/.test(compact);
  const balanceImpact = (type === '입금' || type === '출금') ? 'Y' : 'N';

  return { amount: amount, balance: balance, type: type, counterparty: counterparty, review: review, balanceImpact: balanceImpact };
}

function findKey_(sheet, column, key) {
  const end = sheet.getLastRow();
  if (end < 2) return 0;
  const cell = sheet.getRange(2, column, end - 1, 1)
    .createTextFinder(key).matchEntireCell(true).findNext();
  return cell ? cell.getRow() : 0;
}

// 시트의 최대 행을 넘는 위치는 getRange가 거부하므로, 새 행을 쓰기 전에 여유 행을 붙입니다.
function ensureLedgerRoom_(ss, ledger, row) {
  const current = ledger.getMaxRows();
  if (row <= current) return;
  const size = Math.max(current + 500, row);
  const reconciliation = ss.getSheetByName('자동대조');
  const cashflow = ss.getSheetByName(CASHFLOW_SHEET);
  if (reconciliation) ensureRows_(reconciliation, size);
  if (cashflow) ensureRows_(cashflow, size + 5);
  ensureRows_(ledger, size);
}

function ensureRows_(sheet, row) {
  const max = sheet.getMaxRows();
  if (row <= max) return false;
  sheet.insertRowsAfter(max, Math.max(row - max, 500));
  return true;
}

function ensureSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function parseDate_(value) {
  if (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})$/i.test(value)) return null;
  const date = new Date(value);
  return Number.isNaN(date.getTime()) ? null : date;
}

function safeText_(value) {
  const text = String(value == null ? '' : value).slice(0, 4000);
  return /^\s*[=+@\-]/.test(text) ? "'" + text : text;
}

function sha256_(value) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, value, Utilities.Charset.UTF_8);
  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/g, '');
}

function safeEquals_(a, b) {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
