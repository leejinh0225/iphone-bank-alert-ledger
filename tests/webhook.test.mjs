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
  }
  setName(name) { this.name = name; return this; }
  getLastRow() { return this.rows.length; }
  setColumnWidth() { return this; }
  setFrozenRows() {}
  getRange(ref, column) {
    let row = ref;
    if (typeof ref === 'string') {
      const [, letter, index] = ref.match(/^([A-Z])(\d+)/);
      row = Number(index);
      column = letter.charCodeAt(0) - 64;
    }
    const read = () => this.rows[row - 1]?.[column - 1] ?? '';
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
    return {
      getValue: read,
      getDisplayValues: () => [this.rows[row - 1] ?? []],
      setValue: value => write([[value]]),
      setFormula: value => write([[value]]),
      setValues: write,
      setNumberFormat() {},
      createTextFinder: key => ({
        matchEntireCell() { return this; },
        findNext: () => {
          const index = this.rows.findIndex((cells, i) => i >= row - 1 && cells?.[column - 1] === key);
          return index < 0 ? null : { getRow: () => index + 1 };
        }
      })
    };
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
  assert.deepEqual(f.book.getSheets().map(s => s.name), ['대시보드','거래내역','원본알림','설정','에이전트 가이드']);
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
