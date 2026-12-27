/*
 * Builds the Excel download with ExcelJS. Restated figures are written as live
 * Excel formulas (with the tool's own result stored beside them), so a reviewer
 * can click any cell and follow the calculation.
 */
(function (root) {
  'use strict';

  var NUM = '#,##0;(#,##0);"–"';
  var FAC = '0.0000';
  var PCT = '0.0%';
  var BRAND = 'FF7A2E1D';
  var SOFT = 'FFF7EBE7';
  var AMBER = 'FFFFF4D6';
  var PI = "'Price index'!$A:$B";
  var CI = 'Summary!$B$7';
  var OI = 'Summary!$B$8';
  var KIND_TEXT = { monetary: 'Monetary', nonmonetary: 'Non-monetary', current: 'Current value', equity: 'Equity', retained: 'Retained earnings' };
  var MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

  function label(key) { return key ? MONTHS[+key.slice(5, 7) - 1] + ' ' + key.slice(0, 4) : ''; }
  function col(n) { var s = ''; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
  function f(cell, formula, result, fmt) { cell.value = { formula: formula, result: result }; if (fmt) cell.numFmt = fmt; }
  function v(cell, value, fmt) { cell.value = value; if (fmt) cell.numFmt = fmt; }

  function headerRow(ws, rowNo, values) {
    var row = ws.getRow(rowNo);
    values.forEach(function (t, i) {
      var c = row.getCell(i + 1);
      c.value = t;
      c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BRAND } };
      c.alignment = { horizontal: i === 0 ? 'left' : 'center', vertical: 'middle', wrapText: true };
    });
    row.height = 32;
  }
  function title(ws, text, sub) {
    ws.getCell('A1').value = text;
    ws.getCell('A1').font = { bold: true, size: 14, color: { argb: BRAND } };
    if (sub) { ws.getCell('A2').value = sub; ws.getCell('A2').font = { italic: true, color: { argb: 'FF5C6773' } }; }
  }
  function shade(row, n, argb, bold) {
    for (var i = 1; i <= n; i++) {
      var c = row.getCell(i);
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: argb } };
      if (bold) c.font = { bold: true };
    }
  }

  function build(ExcelJS, r, inputs, meta) {
    var wb = new ExcelJS.Workbook();
    wb.creator = 'IAS 29 Hyperinflation Restatement Tool';
    wb.created = new Date();
    var cur = meta.currency || '';
    var sum = wb.addWorksheet('Summary', { views: [{ showGridLines: false }] });
    var wsIdx = wb.addWorksheet('Price index', { views: [{ state: 'frozen', ySplit: 4 }] });
    var wsBs = wb.addWorksheet('Balance sheet', { views: [{ state: 'frozen', ySplit: 4 }] });
    var wsIs = wb.addWorksheet('Income statement', { views: [{ state: 'frozen', ySplit: 5, xSplit: 1 }] });
    var wsNm = wb.addWorksheet('Monetary position', { views: [{ showGridLines: false }] });
    var wsNotes = wb.addWorksheet('Notes', { views: [{ showGridLines: false }] });
    var idxMap = inputs.index.map;

    // ---------- price index ----------
    title(wsIdx, 'General price index', meta.isSample ? 'Sample index, made up for illustration. Not real CPI data.' : '');
    headerRow(wsIdx, 4, ['Month', 'Index', 'Factor to ' + label(r.reportMonth), 'Monthly inflation']);
    inputs.index.months.forEach(function (m, i) {
      var rr = 5 + i;
      v(wsIdx.getCell(rr, 1), m);
      v(wsIdx.getCell(rr, 2), idxMap[m], '#,##0.00');
      f(wsIdx.getCell(rr, 3), CI + '/B' + rr, r.closingIndex / idxMap[m], FAC);
      if (i > 0) f(wsIdx.getCell(rr, 4), 'B' + rr + '/B' + (rr - 1) + '-1', idxMap[m] / idxMap[inputs.index.months[i - 1]] - 1, PCT);
    });
    wsIdx.columns = [{ width: 12 }, { width: 12 }, { width: 16 }, { width: 16 }];

    // ---------- balance sheet ----------
    title(wsBs, 'Statement of financial position, restated (' + cur + ')',
      'Restated columns are in money of ' + label(r.reportMonth) + '. Factor = index at year-end / index for the origin month.');
    headerRow(wsBs, 4, ['Line', 'Section', 'Kind', 'Origin', 'Historical ' + label(r.openingMonth), 'Historical ' + label(r.reportMonth),
      'Factor', 'Restated ' + label(r.reportMonth), 'Factor to ' + label(r.openingMonth) + ' money', 'Comparative ' + label(r.openingMonth) + ' restated']);
    var row = 5;
    var bsRef = {}; // line object -> row
    var subtotal = {};
    var reRow = null;
    var sections = [['asset', 'Assets', 'Total assets'], ['liability', 'Liabilities', 'Total liabilities'], ['equity', 'Equity', 'Total equity']];
    sections.forEach(function (s) {
      var lines = r.balanceSheet.filter(function (b) { return b.section === s[0]; });
      v(wsBs.getCell(row, 1), s[1]);
      wsBs.getCell(row, 1).font = { bold: true, color: { argb: BRAND } };
      row++;
      var first = row;
      lines.forEach(function (b) {
        var R = row;
        v(wsBs.getCell(R, 1), b.line);
        v(wsBs.getCell(R, 2), s[1].replace(/s$/, '').replace(/ie$/, 'y'));
        v(wsBs.getCell(R, 3), KIND_TEXT[b.kind]);
        v(wsBs.getCell(R, 4), b.origin || null);
        if (b.kind === 'retained') {
          reRow = R;
          shade(wsBs.getRow(R), 10, AMBER, true);
        } else {
          v(wsBs.getCell(R, 5), b.opening, NUM);
          v(wsBs.getCell(R, 6), b.closing, NUM);
          var fixed = 'OR(C' + R + '="Monetary",C' + R + '="Current value")';
          f(wsBs.getCell(R, 7), 'IF(' + fixed + ',1,IFERROR(' + CI + '/VLOOKUP(D' + R + ',' + PI + ',2,FALSE),1))', b.factor, FAC);
          f(wsBs.getCell(R, 8), 'F' + R + '*G' + R, b.closingRestated, NUM);
          f(wsBs.getCell(R, 9), 'IF(OR(' + fixed + ',E' + R + '=0),1,IFERROR(' + OI + '/VLOOKUP(D' + R + ',' + PI + ',2,FALSE),1))', b.openingFactor, FAC);
          f(wsBs.getCell(R, 10), 'E' + R + '*I' + R + '*' + CI + '/' + OI, b.openingRestated, NUM);
        }
        bsRef[r.balanceSheet.indexOf(b)] = R;
        row++;
      });
      var last = row - 1;
      subtotal[s[0]] = { row: row, first: first, last: last };
      v(wsBs.getCell(row, 1), s[2]);
      ['E', 'F', 'H', 'J'].forEach(function (c) {
        var key = { E: 'opening', F: 'closing', H: 'closingRestated', J: 'openingRestated' }[c];
        var total = lines.reduce(function (a, b) { return a + b[key]; }, 0);
        f(wsBs.getCell(c + row), 'SUM(' + c + first + ':' + c + last + ')', total, NUM);
      });
      shade(wsBs.getRow(row), 10, SOFT, true);
      row += 2;
    });
    // retained earnings = assets - liabilities - other equity
    if (reRow) {
      var A = subtotal.asset.row, L = subtotal.liability.row, E = subtotal.equity;
      var reLine = r.balanceSheet.filter(function (b) { return b.kind === 'retained'; })[0];
      ['E', 'F', 'H', 'J'].forEach(function (c) {
        var key = { E: 'opening', F: 'closing', H: 'closingRestated', J: 'openingRestated' }[c];
        var others = [];
        for (var k = E.first; k <= E.last; k++) if (k !== reRow) others.push(c + k);
        f(wsBs.getCell(c + reRow), c + A + '-' + c + L + (others.length ? '-' + others.join('-') : ''), reLine[key], NUM);
      });
      v(wsBs.getCell(reRow, 7), 'balancing');
    }
    v(wsBs.getCell(row, 1), 'Total equity and liabilities');
    ['E', 'F', 'H', 'J'].forEach(function (c) {
      var key = { E: 'opening', F: 'closing', H: 'closingRestated', J: 'openingRestated' }[c];
      var total = r.balanceSheet.filter(function (b) { return b.section !== 'asset'; }).reduce(function (a, b) { return a + b[key]; }, 0);
      f(wsBs.getCell(c + row), c + subtotal.liability.row + '+' + c + subtotal.equity.row, total, NUM);
    });
    shade(wsBs.getRow(row), 10, SOFT, true);
    wsBs.columns = [{ width: 40 }, { width: 11 }, { width: 18 }, { width: 10 }, { width: 15 }, { width: 15 }, { width: 10 }, { width: 16 }, { width: 14 }, { width: 18 }];

    // ---------- income statement ----------
    var months = r.months;
    var lastM = 4 + months.length;
    var cH = lastM + 1, cR = lastM + 2, cF = lastM + 3;
    var mRange = function (R) { return col(5) + R + ':' + col(lastM) + R; };
    var facRange = '$' + col(5) + '$5:$' + col(lastM) + '$5';
    title(wsIs, 'Income statement for the year to ' + label(r.reportMonth) + ', restated (' + cur + ')',
      'Months show historical amounts (income +, costs -). Row 5 holds each month\'s factor to year-end money.');
    headerRow(wsIs, 4, ['Line', 'Type', 'Basis', 'Origin'].concat(months).concat(['Historical', 'Restated', 'Factor']));
    v(wsIs.getCell(5, 1), 'Factor to ' + label(r.reportMonth));
    wsIs.getCell(5, 1).font = { italic: true };
    months.forEach(function (m, i) {
      f(wsIs.getCell(5, 5 + i), CI + '/VLOOKUP(' + col(5 + i) + '$4,' + PI + ',2,FALSE)', r.closingIndex / idxMap[m], FAC);
      wsIs.getCell(5, 5 + i).font = { italic: true };
    });
    row = 6;
    var isFirst = row;
    var divRows = [];
    var basisText = { monthly: 'Monthly', origin: 'Origin', inventory: 'Inventory' };
    var invLines = r.balanceSheet.map(function (b, i) { return { b: b, row: bsRef[i] }; })
      .filter(function (x) { return x.b.section === 'asset' && x.b.kind === 'nonmonetary' && /inventor|stock(?!.*shares?)/i.test(x.b.line); });
    r.incomeStatement.forEach(function (l) {
      var R = row;
      var sign = l.type === 'dividend' ? 1 : l.sign;
      v(wsIs.getCell(R, 1), l.line);
      v(wsIs.getCell(R, 2), { income: 'Income', expense: 'Expense', tax: 'Tax', dividend: 'Dividend' }[l.type]);
      v(wsIs.getCell(R, 3), basisText[l.basis]);
      v(wsIs.getCell(R, 4), l.origin || null);
      months.forEach(function (m, i) { v(wsIs.getCell(R, 5 + i), sign * (l.amounts[m] || 0), NUM); });
      f(wsIs.getCell(R, cH), 'SUM(' + mRange(R) + ')', l.historical, NUM);
      var hc = col(cH) + R;
      if (l.basis === 'origin') {
        f(wsIs.getCell(R, cR), hc + '*' + CI + '/VLOOKUP(D' + R + ',' + PI + ',2,FALSE)', l.restated, NUM);
      } else if (l.basis === 'inventory' && invLines.length) {
        var openR = invLines.map(function (x) { return "'Balance sheet'!J" + x.row; }).join('+');
        var closeR = invLines.map(function (x) { return "'Balance sheet'!H" + x.row; }).join('+');
        var openH = invLines.map(function (x) { return "'Balance sheet'!E" + x.row; }).join('+');
        var closeH = invLines.map(function (x) { return "'Balance sheet'!F" + x.row; }).join('+');
        // purchases = cost of sales - opening + closing inventory, restated in the same monthly pattern as cost of sales
        var purchases = '(ABS(' + hc + ')-(' + openH + ')+(' + closeH + '))';
        var pattern = 'ABS(SUMPRODUCT(' + mRange(R) + ',' + facRange + ')/' + hc + ')';
        f(wsIs.getCell(R, cR), '-SIGN(' + hc + ')*-((' + openR + ')+' + purchases + '*' + pattern + '-(' + closeR + '))', l.restated, NUM);
      } else {
        f(wsIs.getCell(R, cR), 'SUMPRODUCT(' + mRange(R) + ',' + facRange + ')', l.restated, NUM);
      }
      f(wsIs.getCell(R, cF), 'IF(' + hc + '=0,1,' + col(cR) + R + '/' + hc + ')', l.factor, FAC);
      if (l.type === 'dividend') divRows.push(R);
      row++;
    });
    var isLast = row - 1;
    var pRow = row;
    var notDiv = function (c) { return 'SUMIF($B$' + isFirst + ':$B$' + isLast + ',"<>Dividend",' + c + isFirst + ':' + c + isLast + ')'; };
    v(wsIs.getCell(pRow, 1), 'Profit before the monetary item');
    f(wsIs.getCell(pRow, cH), notDiv(col(cH)), r.profit.historical, NUM);
    f(wsIs.getCell(pRow, cR), notDiv(col(cR)), r.profit.restated, NUM);
    shade(wsIs.getRow(pRow), cF, SOFT, true);
    var gRow = pRow + 1;
    v(wsIs.getCell(gRow, 1), 'Gain / (loss) on net monetary position');
    f(wsIs.getCell(gRow, cR), "'Monetary position'!B9", r.monetary.gainLoss, NUM);
    shade(wsIs.getRow(gRow), cF, AMBER, true);
    var nRow = gRow + 1;
    v(wsIs.getCell(nRow, 1), 'Profit for the year');
    f(wsIs.getCell(nRow, cH), col(cH) + pRow, r.profit.historical, NUM);
    f(wsIs.getCell(nRow, cR), col(cR) + pRow + '+' + col(cR) + gRow, r.netProfitRestated, NUM);
    shade(wsIs.getRow(nRow), cF, SOFT, true);
    wsIs.getColumn(1).width = 36;
    for (var k = 2; k <= 4; k++) wsIs.getColumn(k).width = 10;
    for (k = 5; k <= lastM; k++) wsIs.getColumn(k).width = 11;
    wsIs.getColumn(cH).width = 14; wsIs.getColumn(cR).width = 14; wsIs.getColumn(cF).width = 9;

    // ---------- monetary position ----------
    var m = r.monetary;
    title(wsNm, 'Gain or loss on the net monetary position (' + cur + ')',
      'Found as the figure that makes restated retained earnings agree, then checked month by month.');
    headerRow(wsNm, 4, ['Retained earnings roll-forward', 'Amount']);
    var divF = divRows.length ? divRows.map(function (d) { return "'Income statement'!" + col(cR) + d; }).join('+') : '0';
    v(wsNm.getCell('A5'), 'Retained earnings at the start of the year, restated');
    f(wsNm.getCell('B5'), reRow ? "'Balance sheet'!J" + reRow : '0', m.reOpeningRestated, NUM);
    v(wsNm.getCell('A6'), 'Add: restated profit before the monetary item');
    f(wsNm.getCell('B6'), "'Income statement'!" + col(cR) + pRow, r.profit.restated, NUM);
    v(wsNm.getCell('A7'), 'Less: dividends, restated');
    f(wsNm.getCell('B7'), '-(' + divF + ')', -r.dividends.restated, NUM);
    v(wsNm.getCell('A8'), 'Retained earnings at the year-end, restated (balancing figure)');
    f(wsNm.getCell('B8'), reRow ? "'Balance sheet'!H" + reRow : '0', m.reClosingRestated, NUM);
    v(wsNm.getCell('A9'), 'Gain / (loss) on net monetary position');
    f(wsNm.getCell('B9'), 'B8-B5-B6-B7', m.gainLoss, NUM);
    shade(wsNm.getRow(9), 2, AMBER, true);

    headerRow(wsNm, 11, ['Month-by-month check', 'Change in position', 'Position at month-end', 'Index', 'Inflation to year-end', 'Gain / (loss)']);
    v(wsNm.getCell('A12'), 'Start of year (' + label(r.openingMonth) + ')');
    v(wsNm.getCell('C12'), m.nmpOpening, NUM);
    f(wsNm.getCell('D12'), 'VLOOKUP("' + r.openingMonth + '",' + PI + ',2,FALSE)', r.openingIndex, '#,##0.00');
    f(wsNm.getCell('E12'), CI + '/D12-1', r.annualInflation, PCT);
    f(wsNm.getCell('F12'), '-C12*E12', m.openingEffect, NUM);
    row = 13;
    m.monthlyPosition.forEach(function (p) {
      v(wsNm.getCell(row, 1), label(p.month));
      v(wsNm.getCell(row, 2), p.flow, NUM);
      v(wsNm.getCell(row, 3), p.position, NUM);
      f(wsNm.getCell(row, 4), 'VLOOKUP("' + p.month + '",' + PI + ',2,FALSE)', idxMap[p.month] || 0, '#,##0.00');
      f(wsNm.getCell(row, 5), CI + '/D' + row + '-1', p.inflationToEnd, PCT);
      f(wsNm.getCell(row, 6), '-B' + row + '*E' + row, p.effect, NUM);
      row++;
    });
    var lastFlow = row - 1;
    if (Math.abs(m.unexplained) > 0.5) {
      v(wsNm.getCell(row, 1), 'Not explained by the flows, spread evenly');
      v(wsNm.getCell(row, 2), m.unexplained, NUM);
      v(wsNm.getCell(row, 5), r.closingIndex / r.averageIndex - 1, PCT);
      f(wsNm.getCell(row, 6), '-B' + row + '*E' + row, m.unexplainedEffect, NUM);
      row++;
    }
    v(wsNm.getCell(row, 1), 'Total');
    f(wsNm.getCell(row, 2), 'SUM(B13:B' + (row - 1) + ')', m.nmpClosing - m.nmpOpening, NUM);
    v(wsNm.getCell(row, 3), m.nmpClosing, NUM);
    f(wsNm.getCell(row, 6), 'SUM(F12:F' + (row - 1) + ')', m.estimate, NUM);
    shade(wsNm.getRow(row), 6, SOFT, true);
    v(wsNm.getCell(row + 1, 1), 'Difference from the roll-forward figure');
    f(wsNm.getCell(row + 1, 6), 'F' + row + '-B9', m.estimate - m.gainLoss, NUM);
    v(wsNm.getCell(row + 3, 1), 'Changes in the position come from sales, costs, tax and dividends (all monetary), purchases of inventory, and new assets or new capital in their origin month. Depreciation moves no money.');
    wsNm.getCell(row + 3, 1).font = { italic: true, color: { argb: 'FF5C6773' } };
    wsNm.columns = [{ width: 58 }, { width: 18 }, { width: 20 }, { width: 11 }, { width: 18 }, { width: 15 }];
    void lastFlow;

    // ---------- summary ----------
    title(sum, 'IAS 29 hyperinflation restatement', (meta.company ? meta.company + ' · ' : '') + cur);
    var rows = [
      ['Company', meta.company || ''],
      ['Currency and unit', cur],
      ['Year-end (reporting date)', r.reportMonth, label(r.reportMonth)],
      ['Start of the year', r.openingMonth, label(r.openingMonth)],
      ['Index at the year-end', { formula: 'VLOOKUP(B5,' + PI + ',2,FALSE)', result: r.closingIndex }],
      ['Index at the start of the year', { formula: 'VLOOKUP(B6,' + PI + ',2,FALSE)', result: r.openingIndex }],
      ['Inflation this year', { formula: 'B7/B8-1', result: r.annualInflation }],
      ['Inflation over 3 years' + (r.cumulative3y !== null ? ' (from ' + label(r.cumulative3yFrom) + ')' : ''), r.cumulative3y !== null
        ? { formula: 'B7/VLOOKUP("' + r.cumulative3yFrom + '",' + PI + ',2,FALSE)-1', result: r.cumulative3y } : 'not enough index history'],
      [],
      ['Profit before the monetary item, historical', { formula: "'Income statement'!" + col(cH) + pRow, result: r.profit.historical }],
      ['Profit before the monetary item, restated', { formula: "'Income statement'!" + col(cR) + pRow, result: r.profit.restated }],
      ['Gain / (loss) on net monetary position', { formula: "'Monetary position'!B9", result: m.gainLoss }],
      ['Profit for the year, restated', { formula: "'Income statement'!" + col(cR) + nRow, result: r.netProfitRestated }],
      ['Month-by-month check of the monetary item', { formula: "'Monetary position'!F" + row, result: m.estimate }]
    ];
    rows.forEach(function (x, i) {
      var R = 3 + i;
      if (!x.length) return;
      sum.getCell(R, 1).value = x[0];
      sum.getCell(R, 2).value = x[1];
      if (x[2]) sum.getCell(R, 3).value = x[2];
      sum.getCell(R, 1).font = { bold: true };
    });
    sum.getCell('B7').numFmt = '#,##0.00';
    sum.getCell('B8').numFmt = '#,##0.00';
    sum.getCell('B9').numFmt = PCT;
    sum.getCell('B10').numFmt = PCT;
    for (k = 12; k <= 16; k++) sum.getCell('B' + k).numFmt = NUM;
    sum.getCell('B5').alignment = sum.getCell('B6').alignment = { horizontal: 'right' };
    var R0 = 19;
    if (meta.isSample) {
      sum.getCell('A' + R0).value = 'Sample data: the company, its figures and the price index are made up for illustration. The index is not real CPI data.';
      sum.getCell('A' + R0).font = { bold: true, color: { argb: 'FFB3261E' } };
      R0 += 2;
    }
    if (r.issues.length) {
      sum.getCell('A' + R0).value = 'Points raised by the tool';
      sum.getCell('A' + R0).font = { bold: true };
      r.issues.forEach(function (iss, i) { sum.getCell('A' + (R0 + 1 + i)).value = (iss.level === 'error' ? 'Fix: ' : 'Check: ') + iss.text; });
    } else {
      sum.getCell('A' + R0).value = 'The tool raised no points on these figures.';
    }
    sum.columns = [{ width: 52 }, { width: 18 }, { width: 14 }];

    // ---------- notes ----------
    var notes = [
      ['How the restatement works', true],
      ['1. Factor for any month = index at the year-end / index for that month (sheet Price index).'],
      ['2. Monetary items (cash, receivables, payables, loans) are already in year-end money and are not changed.'],
      ['3. Non-monetary items at cost are multiplied by the factor for the month they were bought. Accumulated depreciation uses its asset\'s month.'],
      ['4. Items carried at current value at the year-end are not changed.'],
      ['5. Share capital and other equity are multiplied by the factor for the month they were paid in. Retained earnings is the balancing figure.'],
      ['6. Income and expenses are multiplied by the factor for their month; depreciation by its asset\'s factor; cost of sales can be rebuilt from inventory.'],
      ['7. Comparatives are restated into money at the start of the year, then multiplied by index at year-end / index at the start of the year.'],
      ['8. The gain or loss on the net monetary position is the figure that makes restated retained earnings agree, checked month by month.'],
      [''],
      ['Not covered', true],
      ['Deferred tax on restated amounts (IAS 12); impairment of restated assets to recoverable amount; revaluation surpluses;'],
      ['restatement of the statement of cash flows and notes. Index-linked items should be entered at their contractually adjusted amount.'],
      [''],
      ['A learning and working aid, not audit or tax advice. Check the results against your own accounting policies and the full text of IAS 29.']
    ];
    title(wsNotes, 'Notes');
    notes.forEach(function (n, i) { var c = wsNotes.getCell('A' + (3 + i)); c.value = n[0]; if (n[1]) c.font = { bold: true, color: { argb: BRAND } }; });
    wsNotes.getColumn(1).width = 130;

    return wb;
  }

  root.IAS29Export = { build: build };
}(typeof self !== 'undefined' ? self : this));
