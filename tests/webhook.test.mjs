import assert from 'node:assert/strict';
import { createHash, randomUUID } from 'node:crypto';
import { readFileSync } from 'node:fs';
import test from 'node:test';
import vm from 'node:vm';

const source = readFileSync(new URL('../KakaoBankPushWebhook.gs', import.meta.url), 'utf8');

// A small in-memory model of the Sheets calls used by the installer and webhook.
// Formula strings are captured here; Google Sheets evaluates them in a real workbook.
class Sheet {
  constructor(name) {
    this.name = name;
    this.rows = [];
    this.notes = [];
    this.maxRows = 1000;
  }
  setName(name) { this.name = name; return this; }
  getName() { return this.name; }
  getLastRow() { return this.rows.length; }
  getLastColumn() { return this.rows.reduce((max, row) => Math.max(max, row?.length ?? 0), 0); }
  getMaxColumns() { return 26; }
  getMaxRows() { return this.maxRows; }
  getSheetId() { return 42; }
  setColumnWidth() { return this; }
  setFrozenRows() {}
  // Apps Script와 같이 행을 끼우거나 지우면 아래 행의 값과 메모가 함께 이동합니다.
  insertRowsAfter(after, count) {
    if (after < this.rows.length) {
      this.rows.splice(after, 0, ...Array.from({length: count}, () => []));
      this.notes.splice(after, 0, ...Array.from({length: count}, () => []));
    }
    this.maxRows += count;
    return this;
  }
  deleteRow(row) {
    if (this.failDelete) {
      this.failDelete = false;
      throw new Error('Simulated service interruption');
    }
    this.rows.splice(row - 1, 1);
    this.notes.splice(row - 1, 1);
    this.maxRows -= 1;
    return this;
  }
  getRange(ref, column, height = 1, width = 1) {
    let row = ref;
    if (typeof ref === 'string') {
      const [, letter, index, lastLetter, lastIndex] = ref.match(/^([A-Z])(\d+)(?::([A-Z])(\d*))?$/);
      row = Number(index);
      column = letter.charCodeAt(0) - 64;
      if (lastLetter) {
        width = lastLetter.charCodeAt(0) - letter.charCodeAt(0) + 1;
        height = Math.max(1, (Number(lastIndex) || this.getLastRow()) - row + 1);
      }
    }
    if (row < 1 || row + height - 1 > this.maxRows) {
      throw new Error('The coordinates of the range are outside the dimensions of the sheet.');
    }
    const read = () => this.rows[row - 1]?.[column - 1] ?? '';
    const matrix = map => Array.from({length: height}, (_, i) =>
      Array.from({length: width}, (_, j) => map(this.rows[row - 1 + i]?.[column - 1 + j] ?? '', i, j)));
    const write = matrix => {
      if (this.failAt === row + ',' + column) {
        this.failAt = undefined;
        throw new Error('Simulated service interruption');
      }
      matrix.forEach((cells, offset) => {
        const target = this.rows[row - 1 + offset] ??= [];
        cells.forEach((value, j) => { target[column - 1 + j] = value; });
      });
    };
    const range = {
      getValue: read,
      getDataValidation: () => null,
      isBlank: () => matrix(value => value).every(cells => cells.every(value => value === '')),
      getFormula: () => typeof read() === 'string' && read().startsWith('=') ? read() : '',
      getValues: () => matrix(value => value),
      getDisplayValues: () => matrix(value => String(value)),
      getFormulas: () => matrix(value => typeof value === 'string' && value.startsWith('=') ? value : ''),
      getNotes: () => matrix((_, i, j) => this.notes[row - 1 + i]?.[column - 1 + j] ?? ''),
      setValue: value => range.setValues([[value]]),
      setFormula: value => range.setValue(value),
      setValues(matrix) { write(matrix); return this; },
      setNumberFormat() { return this; },
      setDataValidation() { return this; },
      setFontWeight() { return this; },
      setBackground() { return this; },
      setWrap() { return this; },
      sort: specs => { this.sortRequest = {row, column, height, width, specs}; },
      createTextFinder: key => ({
        matchEntireCell() { return this; },
        findNext: () => {
          const index = this.rows.findIndex((cells, i) => i >= row - 1 && cells?.[column - 1] === key);
          return index < 0 ? null : { getRow: () => index + 1 };
        }
      })
    };
    return range;
  }
}

function fixture() {
  const sheets = [new Sheet('시트1')];
  const properties = new Map();
  const book = {
    getId: () => 'synthetic-workbook',
    getSheets: () => sheets,
    getSheetByName: name => sheets.find(sheet => sheet.name === name),
    insertSheet(name) { const sheet = new Sheet(name); sheets.push(sheet); return sheet; }
  };
  let dialog = '';
  const ui = {
    ButtonSet: { YES_NO: 'yes-no' }, Button: { YES: 'yes' },
    alert: () => 'yes',
    showModalDialog(html) { dialog = html.content; }
  };
  const g = vm.createContext({
    Utilities: {
      getUuid: randomUUID, DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' },
      computeDigest: (algorithm, input) => createHash(algorithm).update(input).digest(),
      base64EncodeWebSafe: bytes => Buffer.from(bytes).toString('base64url')
    },
    PropertiesService: { getScriptProperties: () => ({
      getProperty: key => properties.get(key),
      setProperty: (key, value) => properties.set(key, value)
    }) },
    HtmlService: { createHtmlOutput: content => ({ content, setWidth() { return this; }, setHeight() { return this; } }) },
    ContentService: { MimeType: { JSON: 'json' }, createTextOutput: json => ({ setMimeType: () => JSON.parse(json) }) },
    LockService: { getScriptLock: () => ({
      held: false, waitLock() { this.held = true; }, hasLock() { return this.held; }, releaseLock() { this.held = false; }
    }) },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => book, getUi: () => ui, flush() {},
      newDataValidation: () => ({
        requireValueInList() { return this; }, requireValueInRange() { return this; },
        requireCheckbox() { return this; }, requireFormulaSatisfied() { return this; },
        requireNumberGreaterThanOrEqualTo() { return this; }, requireDate() { return this; },
        setAllowInvalid() { return this; }, build() { return {}; }
      }),
      openById(id) { assert.equal(id, book.getId()); return book; }
    }
  });
  vm.runInContext(source, g);
  const issue = () => {
    g.issueDeviceToken();
    return dialog.match(/>([a-f0-9]{64})<\/textarea>/)[1];
  };
  g.setup();
  const token = issue();
  const send = (changes = {}) => g.doPost({ postData: { contents: JSON.stringify({
    secret: token, bundleId: 'com.kakaobank.channel', receivedAt: '2030-04-15T08:12:40+09:00',
    title: '입출금 알림', body: '출금 8,500원 · 잔액 31,500원', ...changes
  }) } });
  return { g, book, properties, send, token, issue,
    raw: book.getSheetByName('원본알림'), tx: book.getSheetByName('거래내역'),
    settings: book.getSheetByName('설정') };
}

test('빈 시트 설치, 재실행, 토큰 교체', () => {
  const f = fixture();
  assert.deepEqual(f.book.getSheets().map(s => s.name), ['대시보드','거래내역','원본알림','설정','에이전트 가이드','대조규칙','자동대조','고정항목','월간계획','결제·수령확인','월별 입출금']);
  assert.match(f.book.getSheetByName('대시보드').getRange('B4').getValue(), /^=IF\(/);
  assert.match(f.settings.getRange('B10').getValue(), /MAX\(원본알림!/);
  f.settings.getRange('B2').setValue(100000);
  assert.equal(f.send().ok, true);
  f.g.setup();
  assert.equal(f.settings.getRange('B2').getValue(), 100000);
  assert.equal(f.send().duplicate, true);
  assert.ok(![...f.properties.values()].includes(f.token));
  const replacement = f.issue();
  assert.notEqual(replacement, f.token);
  assert.equal(f.send().error, 'unauthorized');
  assert.equal(f.send({secret: replacement}).duplicate, true);
});

test('원본과 거래가 서로 연결되고 같은 재전송은 한 번만 저장됨', () => {
  const f = fixture();
  assert.equal(f.send().transactionRow, 2);
  assert.deepEqual(f.tx.rows[1].slice(1, 4), ['출금', 8500, 31500]);
  assert.equal(f.raw.rows[1][6], 2);
  assert.equal(f.tx.rows[1][9], 2);
  assert.equal(f.raw.rows[1][7], f.tx.rows[1][10]);
  assert.equal(f.send().duplicate, true);
  assert.equal(f.raw.getLastRow(), 2);
  assert.equal(f.tx.getLastRow(), 2);
});

test('분해된 한글의 거래 금액과 잔액을 읽고 원본 문구는 보존', () => {
  const f = fixture();
  const title = '출금 8,500원'.normalize('NFD');
  const body = '입출금통장(0000) → 예시\r\n잔액 31,500원'.normalize('NFD');
  assert.equal(f.send({title, body}).transactionRow, 2);
  assert.deepEqual(f.tx.rows[1].slice(1, 4), ['출금', 8500, 31500]);
  assert.equal(f.raw.rows[1][2], title);
  assert.equal(f.raw.rows[1][4], body);
  assert.equal(f.send({title, body}).duplicate, true);
  assert.equal(f.send({title, body: '인증번호 예시'.normalize('NFD')}).ignored, true);
  assert.equal(f.raw.getLastRow(), 2);
  assert.equal(f.tx.getLastRow(), 2);
});

test('인증 실패, 잘못된 날짜·앱, 인증번호, 미리보기는 장부에 쓰지 않음', () => {
  const f = fixture();
  assert.equal(f.send({secret: 'invalid'}).error, 'unauthorized');
  assert.equal(f.send({receivedAt: '2030-04-15'}).error, 'invalid_date');
  assert.equal(f.send({bundleId: 'example.app'}).error, 'wrong_app');
  assert.equal(f.send({body: '인증번호 예시'}).ignored, true);
  assert.equal(f.send({probe: true, body: '입금 500원 잔액 0원'}).parsed.balance, 0);
  assert.equal(f.raw.getLastRow(), 1);
  assert.equal(f.tx.getLastRow(), 1);
});

test('애매한 금액과 결제 예정은 원본에만 보관', () => {
  const f = fixture();
  for (const body of ['출금 1,000원 수수료 500원', '결제 예정 1,000원', '잔액 0원']) {
    assert.equal(f.send({body}).reviewRequired, true);
  }
  assert.equal(f.raw.getLastRow(), 4);
  assert.equal(f.tx.getLastRow(), 1);
});

test('거래처로 추출한 자유 텍스트를 그대로 셀 수식으로 쓰지 않음', () => {
  const f = fixture();
  assert.equal(f.send({body: '입금 500원\n  =예시'}).ok, true);
  assert.equal(f.tx.rows[1][4], "'=예시");
});

test('카드 가맹점, 이체 상대방, 리워드 지급 명목은 원문에서 방향에 맞게 읽음', () => {
  const f = fixture();
  const cases = [
    ['카드 결제 800원', '체크카드(0000) | 예시문구 2호점', '카드', '예시문구 2호점'],
    ['카드 결제 800원', '체크카드(0000) ｜ 충전소', '카드', '충전소'],
    ['카드 결제취소 800원', '가맹점명: 예시문구', '취소', '예시문구'],
    ['입금 800원', '카드 결제 리워드 → 입출금통장(0000)', '입금', '카드 결제 리워드'],
    ['출금 800원', '입출금통장(0000) → 상대방', '출금', '상대방'],
    ['출금 800원', '상대방 ← 입출금통장(0000)', '출금', '상대방'],
    ['입금 800원', '입출금통장(0000) ← 예시인', '입금', '예시인'],
    ['입금 800원', '보낸 분: 예시인', '입금', '예시인'],
    ['출금 800원', '받는 분: 예시인', '출금', '예시인'],
    ['카드 결제 800원', '가맹점: 가상상호\n사용처: 다른상호', '카드', ''],
    ['출금 800원', '통장(0000) → 계좌(1111)', '출금', ''],
    ['출금 800원', '거래 내역 조회', '출금', '']
  ];
  for (const [title, line, type, party] of cases) {
    const parsed = f.send({title: title.normalize('NFD'),body: (line+'\r\n잔액 0원').normalize('NFD'),probe:true}).parsed;
    assert.deepEqual([parsed.type,parsed.amount,parsed.balance,parsed.counterparty], [type,800,0,party]);
  }
  assert.equal(f.send({title:'카드 결제 800원', body:'체크카드(0000) | =예시'}).ok, true);
  assert.equal(f.tx.getRange('E2').getValue(), "'=예시");
});

test('빈 거래처만 원본과 대조해 보완하고 사용자가 입력한 값과 연결 불일치 행은 보존', () => {
  const f = fixture();
  for (const shop of ['가상서점','가상식당','가상문구','가상카페']) {
    f.send({title:'카드 결제 800원', body:'체크카드(0000) | '+shop});
  }
  f.tx.getRange('E2:E5').setValues([[''],['직접 기록'],[''],['']]);
  f.tx.getRange('K4').setValue('다른 원본 키');
  f.tx.getRange('C5').setValue(900);
  assert.equal(f.g.backfillCounterparties(),1);
  assert.equal(f.g.backfillCounterparties(),0);
  assert.deepEqual(f.tx.getRange('E2:E5').getValues(),[['가상서점'],['직접 기록'],[''],['']]);
  assert.equal(f.tx.getLastRow(),5);
});

for (const failure of ['거래 쓰기', '원본 완료 표시']) {
  test(failure + ' 도중 중단된 뒤 재전송하면 한 쌍으로 복구', () => {
    const f = fixture();
    if (failure === '거래 쓰기') f.tx.failAt = '2,1';
    else f.raw.failAt = '2,6';
    assert.equal(f.send().error, 'server_error');
    assert.equal(f.send().transactionRow, 2);
    assert.equal(f.send().duplicate, true);
    assert.equal(f.tx.getLastRow(), 2);
    assert.equal(f.raw.getLastRow(), 2);
    assert.equal(f.raw.rows[1][5], '거래내역 추가');
  });
}

test('용도가 다른 기존 탭을 발견하면 덮어쓰기 전에 중단', () => {
  const f = fixture();
  f.raw.getRange('A1').setValue('다른 표');
  assert.throws(() => f.g.setup(), /열 구성이 다릅니다/);
  assert.equal(f.raw.getRange('A1').getValue(), '다른 표');
});

test('이전 설치에 빈 계획표를 추가하고 기존 거래, 예산, 토큰을 보존', () => {
  const f = fixture();
  const sheets = f.book.getSheets();
  sheets.splice(sheets.findIndex(sheet => sheet.name === '고정항목'), 3);
  const guide = f.book.getSheetByName('에이전트 가이드');
  guide.rows = [['항목', '읽는 방법'], ...f.g.legacyAgentGuideRows_().slice(0, 3)];
  guide.getRange('A5:B5').setValues([['사용자 메모', '유지할 내용']]);
  const dashboard = f.book.getSheetByName('대시보드');
  dashboard.getRange('A5').setValue('이번 달 수입');
  f.settings.getRange('B2').setValue(250000);
  assert.equal(f.send().transactionRow, 2);

  f.g.setup();
  const items = f.book.getSheetByName('고정항목');
  const plan = f.book.getSheetByName('월간계획');
  assert.equal(items.getLastRow(), 4);
  assert.equal(items.getRange('K4').getValue(), '외화 요금');
  assert.match(plan.getRange('A12').getFormula(), /SORT\(HSTACK/);
  assert.equal(plan.getRange('B6').getFormula(), '=B4-B5');
  assert.equal(dashboard.getRange('A5').getValue(), '이번 달 카뱅 입금');
  assert.equal(f.send().duplicate, true);
  assert.equal(f.settings.getRange('B2').getValue(), 250000);
  assert.deepEqual(guide.rows.at(-1), ['사용자 메모', '유지할 내용']);
  assert.equal(guide.getLastRow(), f.g.agentGuideRows_().length + 2);

  items.getRange('A5:K5').setValues([['분기 회비', '지출', 31, 9000, '환율 연동', '', '', '', '2,5,8,11', 'EUR', 8.5]]);
  plan.getRange('B2').setValue('2030-02-01');
  dashboard.getRange('A5').setValue('내 입금');
  const guideLength = guide.getLastRow();
  f.g.setup();
  assert.equal(plan.getRange('B2').getValue(), '2030-02-01');
  assert.equal(items.getRange('K5').getValue(), 8.5);
  assert.equal(guide.getLastRow(), guideLength);
  assert.equal(dashboard.getRange('A5').getValue(), '내 입금');
  assert.equal(f.tx.getLastRow(), 2);
});

test('정렬 범위에 추가 메모까지 포함하며 수입·지출, 금액 내림차순, 항목명 순서를 지정', () => {
  const f = fixture();
  const items = f.book.getSheetByName('고정항목');
  items.getRange('A5').setValue('계절 수입');
  items.getRange('A6').setValue('분기 회비');
  items.getRange('L6').setValue('별도 메모');
  f.g.sortRecurringItems();
  const {row, height, width, specs} = items.sortRequest;
  assert.deepEqual([row, height, width], [5, 2, 12]);
  assert.deepEqual(Array.from(specs, s => [s.column, s.ascending]), [[2,true],[4,false],[1,true]]);
});

test('다른 용도의 계획표는 그대로 두며, 중단된 계획표 설치는 이어서 완료', () => {
  const f = fixture();
  const items = f.book.getSheetByName('고정항목');
  const plan = f.book.getSheetByName('월간계획');
  items.rows = [];
  plan.getRange('A11').setValue('다른 용도');
  assert.throws(() => f.g.setup(), /월간계획 탭의 열 구성이 다릅니다/);
  assert.equal(items.getLastRow(), 0);
  plan.rows = [];
  plan.failAt = '12,1';
  assert.throws(() => f.g.setup(), /Simulated service interruption/);
  assert.equal(plan.getRange('A1').isBlank(), true);
  f.g.setup();
  assert.ok(plan.getRange('A12').getFormula());
  assert.equal(plan.getRange('A1').getValue(), '월간 고정 수입·지출 계획');
});

test('기존 월간계획에 상태 열을 추가하고 재설치 때 기준월과 확인 이력을 보존', () => {
  const f = fixture();
  const plan = f.book.getSheetByName('월간계획');
  plan.rows[10].splice(7);
  plan.rows[11].splice(7);
  plan.getRange('B2').setValue('2030-06-01');
  const payments = f.book.getSheetByName('결제·수령확인');
  payments.getRange('A2:F2').setValues([['2030-06-01','여름 회비',true,'','', '본인 확인']]);
  f.g.setup();
  f.g.setup();
  assert.equal(plan.getRange('B2').getValue(), '2030-06-01');
  assert.equal(plan.getRange('I11').getValue(), '다음 예정일');
  assert.equal(plan.getRange('H12').getFormula(), f.g.paymentTrackingFormula_());
  assert.deepEqual(payments.rows[1], ['2030-06-01','여름 회비',true,'','', '본인 확인']);
  assert.equal(f.tx.getLastRow(), 1);
  plan.rows[10].splice(7);
  plan.rows[11].splice(7);
  plan.getRange('I16').setValue('기존 메모');
  assert.throws(() => f.g.setup(), /H11:I/);
  assert.equal(plan.getRange('I16').getValue(), '기존 메모');
});

test('자동 대조 재설치가 사용자 규칙·직접 지정한 분류·대시보드 수식을 보존', () => {
  const f = fixture();
  const rules = f.book.getSheetByName('대조규칙');
  const dash = f.book.getSheetByName('대시보드');
  const match = f.book.getSheetByName('자동대조');
  assert.equal(dash.getRange('B6').getFormula(), '=자동대조!K2+자동대조!K3');
  const daily = '=자동대조!K2/DAY(TODAY())';
  assert.equal(dash.getRange('B8').getFormula(), daily);
  dash.getRange('A8:B8').setValues([['일평균 지출', '=IFERROR(B6/DAY(TODAY()),0)']]);
  f.g.setup();
  assert.equal(dash.getRange('A8').getValue(), '일평균 변동 소비');
  dash.getRange('A8').setValue('일평균 변동 소비 (월초 기준)');
  f.g.setup();
  assert.equal(dash.getRange('A8').getValue(), '일평균 변동 소비');
  assert.equal(dash.getRange('B8').getFormula(), daily);
  assert.equal(dash.getRange('B9').getFormula(), f.g.forecastFormula_());
  assert.equal(f.send().ok, true);
  f.tx.getRange('F2').setValue('본인 이체');
  rules.getRange('A2:F2').setValues([['예시 수입','다른 계좌','^예시 계좌$',0.2,0.05,'정기 수입']]);
  dash.getRange('B9').setFormula('=B4');
  dash.getRange('A8:B8').setValues([['맞춤 평균', '=B6/30']]);
  f.g.setup();
  assert.equal(dash.getRange('A8').getValue(), '맞춤 평균');
  assert.equal(dash.getRange('B8').getFormula(), '=B6/30');
  assert.equal(dash.getRange('B9').getFormula(), '=B4');
  assert.equal(rules.getRange('E2').getValue(), 0.05);
  assert.equal(f.tx.getRange('F2').getValue(), '본인 이체');
  assert.equal(f.send().duplicate, true);
  assert.equal(match.getRange('F2').getFormula(), f.g.reconciliationLayout_().candidate);
});

const plain = rows => rows.map(row => Array.from(row ?? [], value => value ?? ''));

test('명세서 반영 메뉴는 푸시와 대조하고 다시 실행해도 분류와 거래 건수를 보존', () => {
  const f = fixture(), stage = f.book.insertSheet('명세서 입력');
  const data = [
    ['2030.04.15 08:12:40','출금',-8500,31500,'체크카드결제','예시서점'],
    ['2030.04.15 10:10:10','입금','2,000','33,500','일반입금','예시인']
  ];
  const range = stage.getRange('B2:G3');
  range.setValues(data);
  f.book.getActiveRange = () => ({getSheet: () => stage, getValues: range.getValues, getNumColumns: () => 6, getRow: () => 2});
  const push = f.send({title:'출금 8,500원',body:'체크카드 | 예시서점\n잔액 31,500원'});
  assert.ok(push.ok);
  f.tx.getRange('F2').setValue('고정 지출');
  f.g.importSelectedStatement();
  f.g.importSelectedStatement();
  assert.equal(f.tx.getLastRow(), 3);
  assert.equal(f.tx.getRange('F2').getValue(), '고정 지출');
  assert.equal(f.tx.getRange('H3').getValue(), '카카오뱅크 명세서');
  const late = f.send({receivedAt:'2030-04-15T10:10:12+09:00',title:'입금 2,000원',body:'보낸 분: 예시인\n잔액 33,500원'});
  assert.equal(late.transactionRow, 3);
  assert.equal(f.raw.getRange('F3').getValue(), '명세서와 대조');
  assert.equal(f.tx.getLastRow(), 3);
  const ambiguous = f.send({receivedAt:'2030-04-15T10:10:13+09:00',title:'입금 2,000원',body:'보낸 분: 예시인'});
  assert.equal(ambiguous.reviewRequired, true);
  assert.equal(f.raw.getRange('F4').getValue(), '명세서 대조 필요');
  assert.equal(f.tx.getLastRow(), 3);
});

test('명세서 검증 실패 시 일부 행도 쓰지 않고 내림차순·카드취소·수식 모양의 이름을 처리', () => {
  const f = fixture();
  const expense = ['2030.04.15 08:12:40','출금',-8500,31500,'체크카드결제','=상점'];
  const refund = ['2030.04.16 09:00:00','입금',8500,40000,'체크카드결제취소','=상점'];
  const save = (...rows) => f.g.importStatementRows_(f.book, rows, 2);
  assert.throws(() => save(expense, expense), /중복/);
  assert.throws(() => save(expense, [...refund.slice(0,3),40500,...refund.slice(4)]), /잔액 순서/);
  assert.throws(() => save(expense, ['2030.02.30 00:00:00',...refund.slice(1)]), /거래시각/);
  assert.equal(f.tx.getLastRow(), 1);
  assert.equal(save(refund, expense).added, 2);
  assert.equal(f.tx.getRange('B2').getValue(), '카드');
  assert.equal(f.tx.getRange('E2').getValue(), "'=상점");
  assert.equal(f.tx.getRange('B3').getValue(), '취소');
  assert.equal(f.tx.getRange('L3').getValue(), 'Y');
  assert.equal(save(expense, refund).added, 0);
  assert.throws(() => save([...expense.slice(0,5),'거래처 다름']), /대조가 필요/);
  assert.equal(f.tx.getLastRow(), 3);
});

test('월별 입출금과 대시보드 연결은 기존 설치에도 추가되며 맞춤 셀을 보존', () => {
  const f = fixture(), dash = f.book.getSheetByName('대시보드'), view = f.book.getSheetByName('월별 입출금');
  assert.equal(view.getRange('B2').getFormula(), '=월간계획!B2');
  assert.match(view.getRange('A7').getFormula(), /거래내역!F2:F<>"중복 제외"/);
  assert.match(view.getRange('A7').getFormula(), /kind="취소"/);
  assert.equal(view.getRange('H4').getFormula(), '=D4-F4');
  assert.ok(view.getMaxRows() >= f.tx.getMaxRows() + 5);
  assert.match(dash.getRange('B19').getFormula(), /월별 내역 열기/);
  assert.equal(dash.rows.filter(r => /일평균/.test(r?.[0] || '')).length, 1);
  view.rows = [];
  dash.getRange('A19:B19').setValues([['','=1']]);
  f.g.setup();
  assert.equal(dash.getRange('B19').getFormula(), '=1');
  assert.ok(view.getRange('A7').getFormula());
  view.getRange('A6').setValue('기존 다른 자료');
  assert.throws(() => f.g.setup(), /월별 입출금 탭의 열 구성/);
});

test('금액과 잔액이 반복돼도 시각이 일치하는 단일 푸시를 찾고 모호한 선택은 기록 전 보류', () => {
  const f = fixture();
  const notice = {title:'출금 900원',body:'체크카드 | 예시서점\n잔액 1,000원'};
  f.send({...notice,receivedAt:'2030-04-15T09:00:00+09:00'});
  f.send({...notice,receivedAt:'2030-04-15T11:00:03+09:00'});
  const row = ['2030.04.15 11:00:00','출금',-900,1000,'체크카드결제','예시서점'];
  assert.equal(f.g.importStatementRows_(f.book,[row],1).added, 0);
  const before = ['2030.04.15 10:59:00','입금',100,1900,'일반입금','예시인'];
  f.send({...notice,receivedAt:'2030-04-15T11:00:04+09:00'});
  assert.throws(() => f.g.importStatementRows_(f.book,[before,row],1), /대조가 필요/);
  assert.equal(f.tx.getLastRow(), 4);
});

test('새 설치의 기본 안내는 출처·범위부터 수집 상태까지 순서대로 넣고 서비스 이름을 쓰지 않음', () => {
  const f = fixture();
  const guide = f.book.getSheetByName('에이전트 가이드');
  const defaults = plain(f.g.agentGuideRows_());
  assert.deepEqual(plain(guide.rows), [['항목', '읽는 방법'], ...defaults]);
  const labels = defaults.map(([label]) => label);
  assert.equal(new Set(labels).size, labels.length);
  const order = ['자료 출처', '계좌 범위', '거래 실적', '결제·수령 확인', '수집 상태', '확인 대기'].map(label => labels.indexOf(label));
  assert.deepEqual([...order].sort((a, b) => a - b), order);
  assert.ok(order.every(index => index >= 0));
  // 셀 주소(B4, J:K, F열 등)를 뺀 로마자 단어가 없으면 특정 서비스나 별칭이 들어가지 않은 것입니다.
  const words = defaults.flat().join(' ').match(/[A-Za-z]+/g) ?? [];
  assert.deepEqual(words.filter(word => !/^[A-L]$/.test(word)), []);
  const legacyLabels = plain(f.g.legacyAgentGuideRows_()).map(([label]) => label);
  assert.ok(!labels.some(label => ['현재 잔액', '월별 분석', '확인이 필요한 알림'].includes(label)));
  assert.ok(legacyLabels.length > 0);
});

test('이전 기본 안내만 새 안내로 바꾸고 사용자 행의 값·수식·메모와 수정한 기본 행은 보존', () => {
  const f = fixture();
  const guide = f.book.getSheetByName('에이전트 가이드');
  const legacy = plain(f.g.legacyAgentGuideRows_());
  const [balance, monthly, review, plan, foreign, payment, transfer] = legacy;
  guide.rows = plain([
    ['항목', '읽는 방법'], balance, monthly, review,
    ['사용자 메모', '별도 계좌 안내는 여기에 둡니다.'],
    plan, foreign, transfer, payment,
    ['참고 잔액', '=대시보드!B4'],
    ['결제·수령 확인', '직접 고친 설명'],
    [...monthly, '옆 칸 메모'],
    balance
  ]);
  guide.notes = [];
  guide.notes[3] = ['', '셀 메모'];
  const userRows = [
    ['사용자 메모', '별도 계좌 안내는 여기에 둡니다.'],
    ['참고 잔액', '=대시보드!B4'],
    ['결제·수령 확인', '직접 고친 설명'],
    [...monthly, '옆 칸 메모']
  ];
  const added = plain(f.g.agentGuideRows_()).filter(([label]) => label !== '결제·수령 확인');
  const expected = [['항목', '읽는 방법'], ...added, review, ...userRows];

  const original = plain(guide.rows);
  const originalNotes = guide.notes.map(row => [...row ?? []]);
  for (const stop of ['삽입 값 기록', '이전 행 삭제']) {
    guide.rows = plain(original);
    guide.notes = originalNotes.map(row => [...row]);
    if (stop === '삽입 값 기록') guide.failAt = '2,1';
    else guide.failDelete = true;
    assert.throws(() => f.g.setup(), /Simulated service interruption/, stop);
    f.g.setup();
    assert.deepEqual(plain(guide.rows), expected, stop);
  }
  assert.equal(guide.notes[added.length + 1]?.[1], '셀 메모');
  f.g.setup();
  assert.deepEqual(plain(guide.rows), expected);

  guide.rows = plain([['구분', '설명'], balance]);
  f.g.setup();
  assert.deepEqual(plain(guide.rows), [['구분', '설명'], balance]);
});

test('원본 미판독과 대조 확인 대기를 따로 세고 기본 표일 때만 이전 대시보드를 바꿈', () => {
  const f = fixture();
  const dash = f.book.getSheetByName('대시보드');
  assert.deepEqual(plain([dash.rows[10], dash.rows[12]]), [
    ['원본 미판독 (안내 포함)', f.g.rawReviewFormula_()],
    ['대조 확인 대기', f.g.matchReviewFormula_()]
  ]);
  assert.match(f.g.rawReviewFormula_(), /"거래 패턴 미확인"\)\+COUNTIF\(원본알림!F2:F,"수신"\)\+COUNTIF\(원본알림!F2:F,"명세서 대조 필요"\)$/);
  assert.match(f.g.matchReviewFormula_(), /^=COUNTIFS\(자동대조!G2:G,"수동 확인"/);

  dash.getRange('A11:B11').setValues([['검토할 원본 알림', '=COUNTIF(원본알림!F2:F, "거래 패턴 미확인")']]);
  dash.rows.splice(12);
  f.g.setup();
  assert.deepEqual(plain([dash.rows[10], dash.rows[12]]), [
    ['원본 미판독 (안내 포함)', f.g.rawReviewFormula_()],
    ['대조 확인 대기', f.g.matchReviewFormula_()]
  ]);

  const custom = '=COUNTIF(원본알림!F2:F,"거래 패턴 미확인")+0';
  dash.getRange('A11:B11').setValues([['검토할 원본 알림', custom]]);
  dash.getRange('A13:B13').setValues([['내 지표', '=1']]);
  f.g.setup();
  assert.deepEqual(plain([dash.rows[10], dash.rows[12]]), [['검토할 원본 알림', custom], ['내 지표', '=1']]);
});

test('원본·거래 탭이 마지막 행까지 차면 행을 늘려 계속 기록하고 자동대조 행 수도 맞춤', () => {
  const f = fixture();
  const match = f.book.getSheetByName('자동대조');
  f.raw.maxRows = f.raw.getLastRow();
  f.tx.maxRows = f.tx.getLastRow();
  match.maxRows = 1;
  const result = f.send();
  assert.equal(result.ok, true);
  assert.equal(result.transactionRow, 2);
  assert.ok(f.raw.getMaxRows() >= 2);
  assert.ok(f.tx.getMaxRows() >= 2);
  assert.ok(match.getMaxRows() >= f.tx.getMaxRows());
  assert.equal(f.send().duplicate, true);
  assert.equal(f.raw.getLastRow(), 2);
  assert.equal(f.tx.getLastRow(), 2);
});
