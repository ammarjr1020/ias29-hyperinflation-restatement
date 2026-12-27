/*
 * Checks for the restatement engine.
 * Run from the repository folder:  node tests/test-ias29.js
 */
const assert = require('assert');
const path = require('path');
const I = require(path.join(__dirname, '..', 'js', 'ias29.js'));
global.window = {};
require(path.join(__dirname, '..', 'js', 'sample-data.js'));

let passed = 0;
function test(name, fn) {
  fn();
  passed++;
  console.log('ok  ' + name);
}
const near = (a, b, tol = 0.01) => assert.ok(Math.abs(a - b) <= tol, a + ' is not close to ' + b);

test('months are read in many formats', () => {
  assert.strictEqual(I.parseMonth('2026-12'), '2026-12');
  assert.strictEqual(I.parseMonth('2026/3'), '2026-03');
  assert.strictEqual(I.parseMonth('Dec 2026'), '2026-12');
  assert.strictEqual(I.parseMonth('Dec-26'), '2026-12');
  assert.strictEqual(I.parseMonth('31-Dec-2026'), '2026-12');
  assert.strictEqual(I.parseMonth('31/12/2026'), '2026-12');
  assert.strictEqual(I.parseMonth('12/2026'), '2026-12');
  assert.strictEqual(I.parseMonth(46387), '2026-12'); // Excel serial for 31 Dec 2026
  assert.strictEqual(I.parseMonth(new Date(Date.UTC(2026, 11, 31))), '2026-12');
  assert.strictEqual(I.parseMonth('hello'), null);
});

test('numbers are read with commas, brackets and currency', () => {
  assert.strictEqual(I.parseNumber('1,234.5'), 1234.5);
  assert.strictEqual(I.parseNumber('(1,000)'), -1000);
  assert.strictEqual(I.parseNumber('SDG 2,500'), 2500);
  assert.strictEqual(I.parseNumber(''), null);
  assert.strictEqual(I.parseNumber('abc'), null);
});

function tiny(extraBs = [], isRows = null) {
  const index = I.readIndex([['Month', 'Index'], ['2025-12', 100], ['2026-06', 125], ['2026-12', 150]]);
  const bs = I.readBalanceSheet([
    ['Line', 'Section', 'Kind', 'Origin', 'Opening', 'Closing'],
    ['Cash', 'Asset', 'Monetary', '', 100, 100],
    ['Share capital', 'Equity', 'Equity', '2025-12', 100, 100],
  ].concat(extraBs));
  const is = isRows ? I.readIncomeStatement(isRows) : null;
  return I.restate({ index, bs, is, settings: { reportMonth: '2026-12', openingMonth: '2025-12' } });
}

test('holding cash through 50% inflation gives a loss of half the cash', () => {
  const r = tiny();
  near(r.monetary.gainLoss, -50);
  near(r.monetary.estimate, -50);
  const capital = r.balanceSheet.find(b => b.line === 'Share capital');
  near(capital.closingRestated, 150);
  const cash = r.balanceSheet.find(b => b.line === 'Cash');
  near(cash.closingRestated, 100);
  near(cash.openingRestated, 150); // comparative restated to year-end money
});

test('land bought with a loan: the loan gives a gain', () => {
  const r = tiny([
    ['Land', 'Asset', 'Non-monetary', '2025-12', 200, 200],
    ['Loan', 'Liability', 'Monetary', '', 200, 200],
  ]);
  const land = r.balanceSheet.find(b => b.line === 'Land');
  near(land.closingRestated, 300);
  near(r.monetary.gainLoss, -50 + 100); // cash loses 50, loan gains 100
});

test('a sale in June is restated with the June index', () => {
  const r = tiny([], [
    ['Line', 'Type', 'Basis', 'Origin', '2026-06', '2026-12'],
    ['Sales', 'Income', 'Monthly', '', 0, 0],
  ]);
  assert.strictEqual(r.incomeStatement[0].restated, 0);
  const index = I.readIndex([['Month', 'Index'], ['2025-12', 100], ['2026-06', 125], ['2026-12', 150]]);
  const bs = I.readBalanceSheet([
    ['Line', 'Section', 'Kind', 'Origin', 'Opening', 'Closing'],
    ['Cash', 'Asset', 'Monetary', '', 100, 200],
    ['Share capital', 'Equity', 'Equity', '2025-12', 100, 100],
  ]);
  const is = I.readIncomeStatement([
    ['Line', 'Type', 'Basis', 'Origin', '2026-06', '2026-12'],
    ['Sales', 'Income', 'Monthly', '', 100, 0],
  ]);
  const r2 = I.restate({ index, bs, is, settings: { reportMonth: '2026-12', openingMonth: '2025-12' } });
  near(r2.incomeStatement[0].restated, 120); // 100 x 150 / 125
  // cash 100 held all year loses 50; cash from the June sale loses 100 x (150/125 - 1) = 20
  near(r2.monetary.gainLoss, -70);
  near(r2.monetary.estimate, -70);
});

test('a missing index month is reported, not hidden', () => {
  const r = tiny([['Machine', 'Asset', 'Non-monetary', '2024-01', 50, 50], ['Loan', 'Liability', 'Monetary', '', 50, 50]]);
  assert.ok(r.issues.some(i => i.level === 'error' && /2024-01/.test(i.text)));
});

test('sample: restated balance sheet balances and both monetary methods agree', () => {
  const f = I.identifySheets(window.IAS29_SAMPLE.sheets);
  assert.ok(f.index && f.bs && f.is, 'all three sheets found');
  const r = I.restate({ index: I.readIndex(f.index.rows), bs: I.readBalanceSheet(f.bs.rows), is: I.readIncomeStatement(f.is.rows) });
  assert.deepStrictEqual(r.issues, []);
  assert.strictEqual(r.reportMonth, '2026-12');
  const t = r.totals.closingRestated;
  near(t.assets, t.liabilities + t.otherEquity + t.retained);
  near(r.profit.historical, 44900);
  near(r.monetary.gainLoss, r.monetary.estimate, 1);
  near(r.monetary.unexplained, 0, 1);
  near(r.netProfitRestated, r.profit.restated + r.monetary.gainLoss);
  console.log('    restated profit before monetary item', Math.round(r.profit.restated),
    '| monetary gain', Math.round(r.monetary.gainLoss), '| net', Math.round(r.netProfitRestated));
});

console.log('\n' + passed + ' checks passed');
