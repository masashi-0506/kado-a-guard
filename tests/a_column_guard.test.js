const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

// 提示された式を独立した期待値として使います。
const FORMULA_4 = '=IF($D4="","",IF(AND(ISNUMBER($N4),$N4<EOMONTH(TODAY(),-1)+1),"退職済",IF(AND(ISNUMBER($N4),$N4<EOMONTH(TODAY(),0)+1),"当月退職",IF($I4<>"",IF($I4<=TODAY(),"稼働中","稼働予定"),IF($H4<>"","稼働予定",IF($G4<>"","決定済",""))))))';
const HEADER = '自動\nステータス';
const SOURCE = fs.readFileSync(path.join(__dirname, '../src/a_column_guard.gs'), 'utf8');
const expected = (row) => FORMULA_4.replace(/(\$[DNIHG])4/g, `$1${row}`);

function fixture({ row = 10, column = 1, lastRow = row, lastColumn = column, maxRows = 1200,
  sheetId = 1595668154, header = HEADER, overrides = {} } = {}) {
  const calls = { ranges: [], reads: [], writes: [], headerReads: 0,
    headerWrites: [], toasts: [], errors: [] };
  const formulas = new Map(Object.entries(overrides).map(([r, f]) => [Number(r), f]));
  const sheet = {
    getSheetId: () => sheetId,
    getMaxRows: () => maxRows,
    getRange(start, col, count, width) {
      calls.ranges.push([start, col, count, width]);
      assert.equal(col, 1);
      assert.ok(start >= 3 && start <= maxRows);
      if (count === undefined) {
        assert.equal(start, 3);
        return {
          getValue() { calls.headerReads++; return header; },
          setValue(value) { calls.headerWrites.push(value); header = value; },
        };
      }
      assert.equal(width, 1);
      assert.ok(start + count - 1 <= maxRows);
      return {
        getFormulas() {
          calls.reads.push([start, col, count, width]);
          return Array.from({ length: count }, (_, i) => [
            formulas.has(start + i) ? formulas.get(start + i) : expected(start + i),
          ]);
        },
        setFormulas(values) {
          const copy = Array.from(values, (entry) => Array.from(entry));
          calls.writes.push({ start, values: copy });
          copy.forEach(([formula], i) => formulas.set(start + i, formula));
        },
      };
    },
  };
  const range = {
    getSheet: () => sheet,
    getRow: () => row,
    getLastRow: () => lastRow,
    getColumn: () => column,
    getLastColumn: () => lastColumn,
  };
  const spreadsheet = { toast: (...args) => calls.toasts.push(args) };
  const context = vm.createContext({ console: { error: (...args) => calls.errors.push(args) } });
  vm.runInContext(SOURCE, context);
  const event = { range, source: spreadsheet, value: 'テスト太郎', oldValue: 'テスト旧値' };
  return { context, calls, formulas, event, sheet, run() {
    context.onEdit(event);
    // 見張りが握りつぶした予期しない例外も、試験では失敗にします。
    assert.deepEqual(calls.errors, []);
  } };
}

function assertToast(calls) {
  assert.deepEqual(calls.toasts, [[
    'A列「自動ステータス」は式で自動で出ます。入力された内容は元に戻しました。',
    'A列は入力できません', 6,
  ]]);
}

test('行4の式は提示された式と完全に同じ', () => {
  assert.equal(fixture().context.KAG_formula_(4), FORMULA_4);
});

test('行1000の式はセル参照の行番号だけが変わる', () => {
  assert.equal(fixture().context.KAG_formula_(1000), expected(1000));
});

test('別のタブは編集範囲の確認も読み書きもしない', () => {
  const f = fixture({ sheetId: 123 });
  f.event.range.getRow = () => { throw new Error('対象外の範囲を確認した'); };
  f.run();
  assert.deepEqual(f.calls.ranges, []);
  assert.deepEqual(f.calls.errors, []);
  assert.deepEqual(f.calls.toasts, []);
});

for (const action of ['文字入力', '削除']) {
  test(`A10の${action}で失われた式を戻して通知する`, () => {
    // 文字が入ったセルも削除されたセルも、getFormulasでは空文字になります。
    const f = fixture({ overrides: { 10: '' } });
    if (action === '削除') delete f.event.value;
    f.run();
    assert.deepEqual(f.calls.reads, [[10, 1, 1, 1]]);
    assert.deepEqual(f.calls.writes, [{ start: 10, values: [[expected(10)]] }]);
    assertToast(f.calls);
  });
}

test('A5:C7への貼り付けを一度の書き込みで戻す', () => {
  const f = fixture({ row: 5, lastRow: 7, lastColumn: 3, overrides: { 5: '', 6: '', 7: '' } });
  f.run();
  assert.deepEqual(f.calls.reads, [[5, 1, 3, 1]]);
  assert.deepEqual(f.calls.writes, [{ start: 5, values: [5, 6, 7].map(r => [expected(r)]) }]);
  assertToast(f.calls);
});

test('J20の編集では正しいA20だけを読み、書かず通知しない', () => {
  const f = fixture({ row: 20, column: 10 });
  f.run();
  assert.deepEqual(f.calls.ranges, [[20, 1, 1, 1]]);
  assert.deepEqual(f.calls.reads, [[20, 1, 1, 1]]);
  assert.deepEqual(f.calls.writes, []);
  assert.deepEqual(f.calls.toasts, []);
});

test('D30への名前入力で空のA30を補い、通知しない', () => {
  const f = fixture({ row: 30, column: 4, overrides: { 30: '' } });
  f.run();
  assert.deepEqual(f.calls.writes, [{ start: 30, values: [[expected(30)]] }]);
  assert.deepEqual(f.calls.toasts, []);
});

test('A3の書き換えを見出しに戻して通知する', () => {
  const f = fixture({ row: 3, header: 'テスト見出し' });
  f.run();
  assert.deepEqual(f.calls.headerWrites, [HEADER]);
  assert.deepEqual(f.calls.reads, []);
  assertToast(f.calls);
});

test('正しいA3は読み取りだけで通知しない', () => {
  const f = fixture({ row: 3 });
  f.run();
  assert.equal(f.calls.headerReads, 1);
  assert.deepEqual(f.calls.headerWrites, []);
  assert.deepEqual(f.calls.toasts, []);
});

for (const row of [1, 2]) {
  test(`A${row}は何も読み書きしない`, () => {
    const f = fixture({ row });
    f.run();
    assert.deepEqual(f.calls.ranges, []);
    assert.deepEqual(f.calls.toasts, []);
  });
}

test('A4:AC1000の式がすべて正しければ一度読み、書かず通知しない', () => {
  const f = fixture({ row: 4, lastRow: 1000, lastColumn: 29 });
  f.run();
  assert.deepEqual(f.calls.reads, [[4, 1, 997, 1]]);
  assert.deepEqual(f.calls.writes, []);
  assert.deepEqual(f.calls.toasts, []);
});

test('A4:AC1000の一部が違えば、範囲全体を一度で戻す', () => {
  const f = fixture({ row: 4, lastRow: 1000, lastColumn: 29, overrides: { 20: '', 500: '=1', 999: expected(998) } });
  f.run();
  assert.deepEqual(f.calls.reads, [[4, 1, 997, 1]]);
  assert.deepEqual(f.calls.writes, [{ start: 4,
    values: Array.from({ length: 997 }, (_, i) => [expected(i + 4)]) }]);
  assertToast(f.calls);
});

test('getMaxRowsを超える範囲は最後の行までに切り詰める', () => {
  const f = fixture({ row: 999, lastRow: 1010, maxRows: 1000, overrides: { 1000: '' } });
  f.run();
  assert.deepEqual(f.calls.reads, [[999, 1, 2, 1]]);
  assert.deepEqual(f.calls.writes, [{ start: 999, values: [[expected(999)], [expected(1000)]] }]);
});

test('編集範囲が全部getMaxRowsより下なら何も読み書きしない', () => {
  const f = fixture({ row: 1001, lastRow: 1010, maxRows: 1000 });
  f.run();
  assert.deepEqual(f.calls.ranges, []);
  assert.deepEqual(f.calls.toasts, []);
});

test('A1からA5までの編集も1〜2行目に触らず、見出しと式を戻す', () => {
  const f = fixture({ row: 1, lastRow: 5, header: '', overrides: { 4: '', 5: '' } });
  f.run();
  assert.deepEqual(f.calls.ranges, [[4, 1, 2, 1], [3, 1, undefined, undefined]]);
  assert.deepEqual(f.calls.headerWrites, [HEADER]);
  assert.deepEqual(f.calls.writes, [{ start: 4, values: [[expected(4)], [expected(5)]] }]);
  assertToast(f.calls);
});

test('D3を編集してもA3を読み書きしない', () => {
  const f = fixture({ row: 3, column: 4, header: '' });
  f.run();
  assert.deepEqual(f.calls.ranges, []);
  assert.deepEqual(f.calls.toasts, []);
});

test('例外を外へ出さず、固定文とエラー名だけをログに出す', () => {
  const f = fixture();
  f.sheet.getRange = () => { throw new TypeError(f.event.value + f.event.oldValue); };
  assert.doesNotThrow(() => f.context.onEdit(f.event));
  assert.deepEqual(f.calls.errors, [['A列の見張りで止まりました', 'TypeError']]);
  assert.ok(!JSON.stringify(f.calls.errors).includes(f.event.value));
  assert.ok(!JSON.stringify(f.calls.errors).includes(f.event.oldValue));
});

test('任意のエラー名にも入力値を出さない', () => {
  const f = fixture();
  f.sheet.getRange = () => { throw { name: f.event.value, message: f.event.oldValue }; };
  assert.doesNotThrow(() => f.context.onEdit(f.event));
  assert.deepEqual(f.calls.errors, [['A列の見張りで止まりました', 'Error']]);
});

test('eが無い場合とe.rangeが無い場合は何もしない', () => {
  const f = fixture();
  for (const event of [undefined, null, {}, { range: null }]) {
    assert.doesNotThrow(() => f.context.onEdit(event));
  }
  assert.deepEqual(f.calls.ranges, []);
  assert.deepEqual(f.calls.errors, []);
  assert.deepEqual(f.calls.toasts, []);
});
