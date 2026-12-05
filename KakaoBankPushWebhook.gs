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

function createDashboard_(sheet) {
  const dates = '거래내역!A2:A';
  const types = '거래내역!B2:B';
  const amounts = '거래내역!C2:C';
  const balances = '거래내역!D2:D';
  const flags = '거래내역!L2:L';
  const monthTotal = type => `SUMIFS(${amounts},${types},"${type}",${dates},">="&EOMONTH(TODAY(),-1)+1,${dates},"<"&EOMONTH(TODAY(),0)+1)`;
  const after = (type, flagOnly) => `SUMIFS(${amounts},${types},"${type}",${dates},">"&cutoff${flagOnly ? ',' + flags + ',"Y"' : ''})`;
  const reported = `XLOOKUP(cutoff,FILTER(${dates},ISNUMBER(${balances})),FILTER(${balances},ISNUMBER(${balances})),NA(),0,-1)`;
  const balance = '=IF(OR(ISNUMBER(설정!B11),AND(ISNUMBER(설정!B3),ISNUMBER(설정!B4))),' +
    `LET(cutoff,IF(ISNUMBER(설정!B11),설정!B11,설정!B4),opening,IF(ISNUMBER(설정!B11),${reported},설정!B3),` +
    `opening+${after('입금', false)}-${after('출금', false)}-IF(설정!B6="Y",${after('카드', false)},${after('카드', true)})+${after('취소', true)}),"기준 잔액 입력 필요")`;
  sheet.getRange('A1').setValue('카카오뱅크 알림 가계부');
  sheet.getRange('A4:B12').setValues([
    ['현재 잔액 (추정)', balance],
    ['이번 달 수입', '=' + monthTotal('입금')],
    ['이번 달 지출', '=' + monthTotal('출금') + '+' + monthTotal('카드') + '-' + monthTotal('취소')],
    ['남은 예산', '=IF(ISNUMBER(설정!B2),설정!B2-B6,"예산 입력 필요")'],
    ['일평균 지출', '=IFERROR(B6/DAY(TODAY()),0)'],
    ['월말 예상 잔액', '=IF(ISNUMBER(B4),B4-B8*(EOMONTH(TODAY(),0)-TODAY()),"기준 잔액 필요")'],
    ['마지막 알림 수신', '=설정!B10'],
    ['검토할 원본 알림', '=COUNTIF(원본알림!F2:F,"거래 패턴 미확인")'],
    ['데이터 상태', '=IF(ISNUMBER(B10),IF(NOW()-B10>1,"24시간 이상 새 알림 없음","최근 알림 수신"),"수집 대기")']
  ]);
  sheet.getRange('B4:B9').setNumberFormat('#,##0');
  sheet.getRange('B10').setNumberFormat(DATE_FORMAT);
  sheet.setColumnWidth(1, 175).setColumnWidth(2, 210);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('카카오뱅크 수집')
    .addItem('기기 토큰 발급 / 교체', 'issueDeviceToken')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('시트의 확장 프로그램 → Apps Script에서 실행하세요.');
  // 같은 이름의 다른 표에 쓰지 않도록 기존 헤더를 먼저 확인합니다.
  for (const [key, name] of Object.entries(SHEET_NAMES)) {
    const sheet = ss.getSheetByName(name);
    if (sheet && sheet.getLastRow() > 0) {
      const header = sheet.getRange(1, 1, 1, HEADERS[key].length).getDisplayValues()[0];
      if (!HEADERS[key].every((value, i) => value === header[i])) {
        throw new Error(name + ' 탭의 열 구성이 다릅니다. 새 스프레드시트에서 시작하세요.');
      }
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
      ['기준 잔액 (KRW)', '', '직접 확인한 잔액. 확인 시각도 함께 입력하세요.'],
      ['기준 잔액 확인 시각', '', '시트 시간대의 날짜와 시각'],
      ['계좌 별칭', '카카오뱅크 주계좌', '이 대시보드는 한 계좌 기준입니다.'],
      ['카드 알림 잔액 반영', 'N', '같은 결제의 출금 알림과 함께 받으면 N을 유지하세요.'],
      ['통화', 'KRW', '원화'],
      ['자동수집 상태', '첫 알림 대기', '알림이 기록되면 갱신됩니다.'],
      ['웹 앱 URL', '', '배포 후 원하면 /exec 주소를 적으세요.'],
      ['마지막 수집 시각', '', '원본알림 기준'],
      ['마지막 잔액 알림 시각', '', '거래 후 잔액이 있는 거래 기준']
    ]);
    settings.setColumnWidth(1, 175).setColumnWidth(2, 195).setColumnWidth(3, 350);
  }
  settings.getRange('B10').setFormula('=IF(COUNT(원본알림!A2:A),MAX(원본알림!A2:A),"수집 전")');
  settings.getRange('B11').setFormula('=IF(COUNT(거래내역!D2:D),MAX(FILTER(거래내역!A2:A,ISNUMBER(거래내역!D2:D))),"잔액 알림 수집 전")');
  settings.getRange('B10:B11').setNumberFormat(DATE_FORMAT);
  settings.getRange('B4').setNumberFormat(DATE_FORMAT);
  raw.getRange('A2:A').setNumberFormat(DATE_FORMAT);
  tx.getRange('A2:A').setNumberFormat(DATE_FORMAT);
  tx.getRange('C2:D').setNumberFormat('#,##0');
  if (!dashboard.getLastRow()) createDashboard_(dashboard);
  const guide = ss.getSheetByName('에이전트 가이드') || ss.insertSheet('에이전트 가이드');
  if (!guide.getLastRow()) {
    guide.getRange(1, 1, 4, 2).setValues([
      ['항목', '읽는 방법'],
      ['현재 잔액', '대시보드 B4의 추정 잔액과 B10의 마지막 수신 시각을 함께 확인합니다.'],
      ['월별 분석', '거래내역의 거래시각, 유형, 금액을 사용합니다. 같은 결제의 카드·출금 알림은 중복 지출일 수 있습니다.'],
      ['확인이 필요한 알림', '원본알림 F열이 거래 패턴 미확인인 행을 확인합니다.']
    ]);
    guide.setColumnWidth(1, 165).setColumnWidth(2, 560);
  }
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());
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
      rawSheet.getRange(rawRow, 1, 1, 8).setValues([[
        receivedAt, bundleId, title, subtitle, body, '수신', '', dedupeKey
      ]]);
    }
    const parsed = parseKakaoNotification_(combined);
    let transactionRow = '';
    if (!parsed.review && parsed.amount > 0) {
      transactionRow = findKey_(txSheet, 11, dedupeKey);
      if (!transactionRow) {
        transactionRow = txSheet.getLastRow() + 1;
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

function parseKakaoNotification_(text) {
  const lines = String(text).split(/\r?\n/).map(s => s.trim()).filter(Boolean);
  const compact = lines.join(' ');

  const balancePattern = /(?:거래\s*후\s*잔액|잔여\s*잔액|잔액|출금가능금액)\s*[:：]?\s*([0-9][0-9,]*)\s*원?/g;
  const balances = [...compact.matchAll(balancePattern)];
  const balance = balances.length === 1 ? Number(balances[0][1].replace(/,/g, '')) : '';
  const transactionText = compact.replace(balancePattern, ' ');
  const amounts = [...transactionText.matchAll(/([0-9][0-9,]*)\s*원/g)];
  const amount = amounts.length === 1 ? Number(amounts[0][1].replace(/,/g, '')) : null;

  // Avoid classifying generic labels such as '입출금' or '출금가능금액' as direction.
  const directionText = compact.replace(/입출금|출금가능금액/g, ' ');
  let type = '검토';
  if (/(승인취소|결제취소|취소)/.test(directionText)) type = '취소';
  else if (/(입금|받은|충전)/.test(directionText)) type = '입금';
  else if (/(출금|보낸|인출)/.test(directionText)) type = '출금';
  else if (/(체크카드|카드|승인|결제|사용)/.test(directionText)) type = '카드';

  const candidates = lines.filter(line =>
    !/[0-9][0-9,]*\s*원/.test(line) &&
    !/(잔액|잔여|입금|출금|승인|취소|결제|이체|송금|체크카드|카카오뱅크)/.test(line) &&
    !/^\d{2,4}[./-]/.test(line)
  );
  const counterparty = candidates.length ? candidates[candidates.length - 1] : '';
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
