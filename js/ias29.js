/*
 * IAS 29 restatement engine.
 * Pure functions with no page code, so the same file runs in the browser
 * (window.IAS29) and in Node for the tests (require('./js/ias29.js')).
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.IAS29 = factory();
}(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];

  // ---------- small helpers ----------

  function clean(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'object' && !(v instanceof Date)) {
      // ExcelJS rich text, formula results and hyperlinks
      if (v.result !== undefined) return clean(v.result);
      if (v.richText) return v.richText.map(function (r) { return r.text; }).join('');
      if (v.text !== undefined) return clean(v.text);
    }
    return v;
  }

  function norm(s) {
    return String(clean(s)).toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
  }

  function pad2(n) { return (n < 10 ? '0' : '') + n; }

  function ym(y, m) { return y + '-' + pad2(m); }

  function addMonths(key, n) {
    var y = +key.slice(0, 4), m = +key.slice(5, 7) - 1 + n;
    y += Math.floor(m / 12);
    m = ((m % 12) + 12) % 12;
    return ym(y, m + 1);
  }

  function monthDiff(a, b) { // b - a in months
    return (+b.slice(0, 4) - +a.slice(0, 4)) * 12 + (+b.slice(5, 7) - +a.slice(5, 7));
  }

  function fullYear(y) {
    y = +y;
    return y < 100 ? 2000 + y : y;
  }

  /** Turns many ways of writing a month into "YYYY-MM". Returns null if it can't. */
  function parseMonth(v) {
    v = clean(v);
    if (v === '' || v === null) return null;
    if (v instanceof Date && !isNaN(v)) return ym(v.getUTCFullYear(), v.getUTCMonth() + 1);
    if (typeof v === 'number') {
      if (v > 20000 && v < 80000) { // Excel date serial
        var d = new Date(Math.round((v - 25569) * 86400000));
        return ym(d.getUTCFullYear(), d.getUTCMonth() + 1);
      }
      return null;
    }
    var s = String(v).trim().toLowerCase();
    var m;
    if ((m = s.match(/^(\d{4})[-\/.](\d{1,2})(?:[-\/.]\d{1,2})?(?:[ t].*)?$/))) {
      if (+m[2] >= 1 && +m[2] <= 12) return ym(+m[1], +m[2]);
    }
    if ((m = s.match(/^(\d{1,2})[-\/.](\d{4})$/))) {
      if (+m[1] >= 1 && +m[1] <= 12) return ym(+m[2], +m[1]);
    }
    if ((m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})$/))) { // dd/mm/yyyy
      if (+m[2] >= 1 && +m[2] <= 12) return ym(fullYear(m[3]), +m[2]);
    }
    if ((m = s.match(/^(?:(\d{1,2})[-\s\/])?([a-z]{3,9})[-\s\/,.']*(\d{2,4})$/))) { // Jan 2026, Jan-26, 31-Jan-2026
      var i = MONTHS.indexOf(m[2].slice(0, 3));
      if (i >= 0) return ym(fullYear(m[3]), i + 1);
    }
    if ((m = s.match(/^(\d{4})[-\s\/]([a-z]{3,9})$/))) { // 2026 Jan
      var j = MONTHS.indexOf(m[2].slice(0, 3));
      if (j >= 0) return ym(+m[1], j + 1);
    }
    return null;
  }

  /** Reads 1,234.50 / (1,234) / -1234 / "SDG 1,234" / blank. Returns null for blank or text. */
  function parseNumber(v) {
    v = clean(v);
    if (typeof v === 'number') return isFinite(v) ? v : null;
    if (v === '' || v === null || v instanceof Date) return null;
    var s = String(v).trim();
    if (s === '' || s === '-' || s === '–') return s === '' ? null : 0;
    var neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    s = s.replace(/[a-z\s]/gi, '').replace(/,/g, '');
    if (/^-/.test(s)) { neg = !neg; s = s.slice(1); }
    if (!/^\d*\.?\d+$/.test(s)) return null;
    var n = parseFloat(s);
    return neg ? -n : n;
  }

  function round(n, d) {
    var f = Math.pow(10, d === undefined ? 2 : d);
    return Math.round(n * f) / f;
  }

  // ---------- reading the three tables ----------

  /** Finds the header row: the first row (of the first 15) that has all the required columns. */
  function findHeader(rows, spec) {
    for (var r = 0; r < Math.min(rows.length, 15); r++) {
      var cols = {};
      var row = rows[r] || [];
      for (var c = 0; c < row.length; c++) {
        var h = norm(row[c]);
        if (!h) continue;
        for (var key in spec) {
          if (cols[key] === undefined && spec[key].some(function (a) { return h === a || h.indexOf(a) === 0; })) {
            cols[key] = c;
            break;
          }
        }
      }
      var ok = Object.keys(spec).every(function (k) { return spec[k].required === false || cols[k] !== undefined; });
      if (ok) return { row: r, cols: cols };
    }
    return null;
  }

  function aliases(list, required) { list.required = required !== false; return list; }

  var INDEX_SPEC = {
    month: aliases(['month', 'period', 'date']),
    index: aliases(['index', 'cpi', 'price index', 'general price index'])
  };

  var BS_SPEC = {
    line: aliases(['line', 'item', 'account', 'description']),
    section: aliases(['section', 'class', 'category']),
    kind: aliases(['kind', 'nature', 'monetary', 'classification']),
    origin: aliases(['origin', 'date of origin', 'acquired', 'acquisition', 'contribution', 'index date'], false),
    opening: aliases(['opening', 'prior year', 'last year', 'comparative']),
    closing: aliases(['closing', 'current year', 'this year', 'year end'])
  };

  var IS_SPEC = {
    line: aliases(['line', 'item', 'account', 'description']),
    type: aliases(['type', 'class', 'category']),
    basis: aliases(['basis', 'timing', 'restate'], false),
    origin: aliases(['origin', 'date of origin', 'acquired', 'acquisition'], false)
  };

  function readIndex(rows) {
    var h = findHeader(rows, INDEX_SPEC);
    if (!h) throw new Error('The price index table needs a Month column and an Index column.');
    var map = {}, issues = [];
    for (var r = h.row + 1; r < rows.length; r++) {
      var row = rows[r] || [];
      var mo = parseMonth(row[h.cols.month]);
      var val = parseNumber(row[h.cols.index]);
      if (!mo && val === null) continue;
      if (!mo) { issues.push({ level: 'warning', text: 'Price index row ' + (r + 1) + ': the month "' + clean(row[h.cols.month]) + '" could not be read, so the row was skipped.' }); continue; }
      if (val === null || val <= 0) { issues.push({ level: 'warning', text: 'Price index for ' + mo + ' is missing or not above zero, so it was skipped.' }); continue; }
      if (map[mo] !== undefined) issues.push({ level: 'warning', text: 'Price index for ' + mo + ' appears twice. The last one was used.' });
      map[mo] = val;
    }
    var months = Object.keys(map).sort();
    if (!months.length) throw new Error('The price index table has no usable rows.');
    for (var i = 1; i < months.length; i++) {
      if (monthDiff(months[i - 1], months[i]) !== 1) {
        issues.push({ level: 'warning', text: 'The price index jumps from ' + months[i - 1] + ' to ' + months[i] + ' with months missing in between.' });
      }
    }
    return { map: map, months: months, issues: issues };
  }

  var SECTION_WORDS = {
    asset: ['asset', 'assets'],
    liability: ['liability', 'liabilities'],
    equity: ['equity', 'capital', 'shareholders equity', 'owners equity']
  };

  function readSection(v) {
    var s = norm(v);
    if (!s) return null;
    for (var k in SECTION_WORDS) {
      if (SECTION_WORDS[k].some(function (w) { return s === w || s.indexOf(w) >= 0; })) return k;
    }
    return null;
  }

  function readKind(v) {
    var s = norm(v);
    if (!s) return null;
    if (/^(retained|accumulated profit|accumulated loss|reserves? balancing)/.test(s)) return 'retained';
    if (/^(non monetary|nonmonetary|non-monetary|nm|no)$/.test(s) || s.indexOf('non monetary') === 0 || s.indexOf('nonmonetary') === 0) return 'nonmonetary';
    if (/^(monetary|m|yes)$/.test(s) || s.indexOf('monetary') === 0) return 'monetary';
    if (s.indexOf('current') === 0 || s.indexOf('fair') === 0 || s.indexOf('market') === 0) return 'current';
    if (s.indexOf('equity') === 0 || s.indexOf('share capital') === 0 || s.indexOf('capital') === 0) return 'equity';
    return null;
  }

  var KIND_LABEL = {
    monetary: 'Monetary',
    nonmonetary: 'Non-monetary',
    current: 'Current value',
    equity: 'Equity',
    retained: 'Retained earnings'
  };

  function readBalanceSheet(rows) {
    var h = findHeader(rows, BS_SPEC);
    if (!h) throw new Error('The balance sheet table needs these columns: Line, Section, Kind, Origin, Opening, Closing.');
    var lines = [], issues = [];
    for (var r = h.row + 1; r < rows.length; r++) {
      var row = rows[r] || [];
      var name = String(clean(row[h.cols.line])).trim();
      var opening = parseNumber(row[h.cols.opening]);
      var closing = parseNumber(row[h.cols.closing]);
      if (!name && opening === null && closing === null) continue;
      if (/^total/i.test(name)) continue;
      var section = readSection(row[h.cols.section]);
      var kind = readKind(row[h.cols.kind]);
      if (!section && kind === 'equity') section = 'equity';
      if (!section && kind === 'retained') section = 'equity';
      if (!section) { issues.push({ level: 'error', text: 'Balance sheet line "' + (name || 'row ' + (r + 1)) + '": the Section must be Asset, Liability or Equity.' }); continue; }
      if (!kind) {
        if (section === 'equity') kind = /retained|accumulated/i.test(name) ? 'retained' : 'equity';
        else { issues.push({ level: 'error', text: 'Balance sheet line "' + (name || 'row ' + (r + 1)) + '": the Kind must be Monetary, Non-monetary or Current value.' }); continue; }
      }
      if (section === 'equity' && (kind === 'nonmonetary')) kind = 'equity';
      var originRaw = h.cols.origin === undefined ? '' : clean(row[h.cols.origin]);
      var origin = parseMonth(originRaw);
      if (originRaw !== '' && !origin) issues.push({ level: 'error', text: 'Balance sheet line "' + name + '": the origin date "' + originRaw + '" could not be read.' });
      lines.push({
        line: name || ('Row ' + (r + 1)),
        section: section,
        kind: kind,
        origin: origin,
        opening: opening || 0,
        closing: closing || 0
      });
    }
    if (!lines.length) throw new Error('The balance sheet table has no usable rows.');
    return { lines: lines, issues: issues };
  }

  function readType(v) {
    var s = norm(v);
    if (/^(income|revenue|sales|other income|gain)/.test(s)) return 'income';
    if (/^(dividend|distribution)/.test(s)) return 'dividend';
    if (/^(tax|income tax)/.test(s)) return 'tax';
    if (/^(expense|cost|expenditure|loss)/.test(s)) return 'expense';
    return null;
  }

  function readIncomeStatement(rows) {
    var h = findHeader(rows, IS_SPEC);
    if (!h) throw new Error('The income statement table needs a Line column, a Type column and one column per month.');
    var header = rows[h.row];
    var monthCols = [];
    for (var c = 0; c < header.length; c++) {
      if (c === h.cols.line || c === h.cols.type || c === h.cols.basis || c === h.cols.origin) continue;
      var mo = parseMonth(header[c]);
      if (mo) monthCols.push({ col: c, month: mo });
    }
    if (!monthCols.length) throw new Error('The income statement needs one column per month, headed like 2026-01 or Jan 2026.');
    var months = monthCols.map(function (m) { return m.month; });
    var lines = [], issues = [];
    for (var r = h.row + 1; r < rows.length; r++) {
      var row = rows[r] || [];
      var name = String(clean(row[h.cols.line])).trim();
      var amounts = {}, total = 0, any = false;
      monthCols.forEach(function (m) {
        var n = parseNumber(row[m.col]);
        if (n !== null) { any = true; amounts[m.month] = n; total += n; } else amounts[m.month] = 0;
      });
      if (!name && !any) continue;
      if (/^(total|net profit|profit for|gross profit)/i.test(name)) continue;
      var type = readType(row[h.cols.type]);
      if (!type) { issues.push({ level: 'error', text: 'Income statement line "' + (name || 'row ' + (r + 1)) + '": the Type must be Income, Expense, Tax or Dividend.' }); continue; }
      var originRaw = h.cols.origin === undefined ? '' : clean(row[h.cols.origin]);
      var origin = parseMonth(originRaw);
      if (originRaw !== '' && !origin) issues.push({ level: 'error', text: 'Income statement line "' + name + '": the origin date "' + originRaw + '" could not be read.' });
      var basisRaw = h.cols.basis === undefined ? '' : norm(row[h.cols.basis]);
      var basis = basisRaw.indexOf('origin') >= 0 || basisRaw.indexOf('acqui') >= 0 ? 'origin'
        : (basisRaw.indexOf('inventor') >= 0 || basisRaw.indexOf('stock') >= 0) ? 'inventory'
        : (basisRaw ? 'monthly' : (origin ? 'origin' : 'monthly'));
      if (basis === 'origin' && !origin) {
        issues.push({ level: 'error', text: 'Income statement line "' + name + '" is restated from its origin date, but no origin date is given.' });
        basis = 'monthly';
      }
      lines.push({ line: name || ('Row ' + (r + 1)), type: type, basis: basis, origin: origin, amounts: amounts, total: total });
    }
    if (!lines.length) throw new Error('The income statement table has no usable rows.');
    return { months: months, lines: lines, issues: issues };
  }

  /** Works out which of the given sheets is which, by its column headings. */
  function identifySheets(sheets) {
    var found = {};
    sheets.forEach(function (sh) {
      var n = norm(sh.name);
      var kind = null;
      if (findHeader(sh.rows, BS_SPEC)) kind = 'bs';
      else if (findHeader(sh.rows, IS_SPEC) && sh.rows.some(function (row) { return (row || []).filter(parseMonth).length >= 2; })) kind = 'is';
      else if (findHeader(sh.rows, INDEX_SPEC)) kind = 'index';
      if (!kind) {
        if (/index|cpi/.test(n)) kind = 'index';
        else if (/balance|position/.test(n)) kind = 'bs';
        else if (/income|profit|p l|pl/.test(n)) kind = 'is';
      }
      if (kind && !found[kind]) found[kind] = sh;
    });
    return found;
  }

  // ---------- the restatement ----------

  var SIGN = { income: 1, expense: -1, tax: -1, dividend: 1 };

  function signed(line) {
    if (line.type === 'income' || line.type === 'dividend') return 1;
    // expenses entered as positive numbers are turned negative; a line already entered as negative is kept
    return line.total < 0 ? 1 : -1;
  }

  /**
   * Main calculation.
   * input: { index: readIndex(), bs: readBalanceSheet(), is: readIncomeStatement(),
   *          settings: { reportMonth: 'YYYY-MM' (optional), openingMonth: 'YYYY-MM' (optional) } }
   */
  function restate(input) {
    var idx = input.index, bs = input.bs, is = input.is;
    var settings = input.settings || {};
    var issues = [].concat(idx.issues || [], bs.issues || [], (is && is.issues) || []);

    var reportMonth = settings.reportMonth || (is && is.months.length ? is.months.slice().sort().pop() : idx.months[idx.months.length - 1]);
    var openingMonth = settings.openingMonth || addMonths(reportMonth, -12);
    if (monthDiff(openingMonth, reportMonth) <= 0) throw new Error('The year-end must come after the start of the year.');

    var CI = idx.map[reportMonth];
    var OI = idx.map[openingMonth];
    if (!CI) throw new Error('There is no price index for the reporting date ' + reportMonth + '.');
    if (!OI) throw new Error('There is no price index for the start of the year (' + openingMonth + ').');

    var missing = {};
    function indexAt(month, where) {
      var v = idx.map[month];
      if (!v) {
        if (!missing[month]) {
          missing[month] = true;
          issues.push({ level: 'error', text: 'No price index for ' + month + ' (needed for ' + where + '). That line was left unrestated.' });
        }
        return null;
      }
      return v;
    }

    // ----- balance sheet -----
    var bsRows = bs.lines.map(function (l) {
      var o = { line: l.line, section: l.section, kind: l.kind, kindLabel: KIND_LABEL[l.kind], origin: l.origin,
        opening: l.opening, closing: l.closing, factor: 1, closingRestated: l.closing,
        openingFactor: 1, openingAtOpen: l.opening, openingRestated: l.opening * CI / OI };
      if (l.kind === 'retained') return o;
      if (l.kind === 'nonmonetary' || l.kind === 'equity') {
        if (!l.origin) {
          issues.push({ level: 'error', text: '"' + l.line + '" is ' + KIND_LABEL[l.kind].toLowerCase() + ' but has no origin date, so it was left unrestated.' });
        } else {
          if (l.closing && monthDiff(l.origin, reportMonth) < 0) {
            issues.push({ level: 'error', text: '"' + l.line + '" has an origin date (' + l.origin + ') after the reporting date.' });
          }
          var io = indexAt(l.origin, l.line);
          if (io) {
            o.factor = CI / io;
            o.closingRestated = l.closing * o.factor;
            if (l.opening) {
              if (monthDiff(l.origin, openingMonth) < 0) {
                issues.push({ level: 'warning', text: '"' + l.line + '" has an opening balance but its origin date (' + l.origin + ') is after the start of the year. Check the date, or split it into two lines.' });
              } else {
                o.openingFactor = OI / io;
                o.openingAtOpen = l.opening * o.openingFactor;
                o.openingRestated = o.openingAtOpen * CI / OI;
              }
            }
          }
        }
      }
      return o;
    });

    function sum(rows, key, filter) {
      return rows.filter(filter).reduce(function (a, r) { return a + r[key]; }, 0);
    }
    function isSec(s) { return function (r) { return r.section === s; }; }
    function notRE(s) { return function (r) { return r.section === s && r.kind !== 'retained'; }; }

    var totals = {};
    ['opening', 'closing', 'closingRestated', 'openingAtOpen', 'openingRestated'].forEach(function (k) {
      var A = sum(bsRows, k, isSec('asset'));
      var L = sum(bsRows, k, isSec('liability'));
      var E = sum(bsRows, k, notRE('equity'));
      totals[k] = { assets: A, liabilities: L, otherEquity: E, retained: A - L - E };
    });

    // historical retained earnings given in the file, if any, versus the balancing figure
    var reGiven = bsRows.filter(function (r) { return r.kind === 'retained'; });
    if (reGiven.length) {
      var gOpen = reGiven.reduce(function (a, r) { return a + r.opening; }, 0);
      var gClose = reGiven.reduce(function (a, r) { return a + r.closing; }, 0);
      if (Math.abs(gClose - totals.closing.retained) > 0.5 || Math.abs(gOpen - totals.opening.retained) > 0.5) {
        issues.push({ level: 'warning', text: 'The historical balance sheet does not balance: retained earnings in the file differ from assets minus liabilities minus other equity by ' +
          round(gClose - totals.closing.retained, 2) + ' (closing) and ' + round(gOpen - totals.opening.retained, 2) + ' (opening). The balancing figure was used.' });
      }
    }

    // show retained earnings as the balancing figure, in place of whatever the file had
    bsRows = bsRows.filter(function (r) { return r.kind !== 'retained'; });
    bsRows.push({ line: 'Retained earnings (balancing figure)', section: 'equity', kind: 'retained', kindLabel: KIND_LABEL.retained,
      origin: null, opening: totals.opening.retained, closing: totals.closing.retained, factor: null,
      closingRestated: totals.closingRestated.retained, openingFactor: null,
      openingAtOpen: totals.openingAtOpen.retained, openingRestated: totals.openingRestated.retained });

    // ----- income statement -----
    var isMonths = is ? is.months.slice() : [];
    isMonths.forEach(function (m) {
      if (monthDiff(openingMonth, m) <= 0 || monthDiff(m, reportMonth) < 0) {
        issues.push({ level: 'warning', text: 'The income statement month ' + m + ' falls outside the year ' + addMonths(openingMonth, 1) + ' to ' + reportMonth + '.' });
      }
    });
    // Cost of sales = opening inventory + purchases - closing inventory, each part restated on its own.
    // Purchases are taken as cost of sales + closing inventory - opening inventory, spread over the
    // months in the same pattern as the cost of sales entered.
    var invRows = bsRows.filter(function (r) { return r.section === 'asset' && r.kind === 'nonmonetary' && /inventor|stock(?!.*shares?)/i.test(r.line); });
    function inventoryCost(l) {
      if (!invRows.length) {
        issues.push({ level: 'warning', text: '"' + l.line + '" is set to be rebuilt from inventory, but no balance sheet line has Inventory or Stock in its name. It was restated month by month instead.' });
        return null;
      }
      var cost = Math.abs(l.total);
      var openHist = invRows.reduce(function (a, r) { return a + r.opening; }, 0);
      var closeHist = invRows.reduce(function (a, r) { return a + r.closing; }, 0);
      var openRest = invRows.reduce(function (a, r) { return a + r.openingRestated; }, 0);
      var closeRest = invRows.reduce(function (a, r) { return a + r.closingRestated; }, 0);
      var purchases = cost - openHist + closeHist;
      if (purchases < 0) issues.push({ level: 'warning', text: 'Purchases worked out for "' + l.line + '" are below zero. Check the inventory lines and the cost of sales.' });
      var weights = isMonths.map(function (m) { return Math.abs(l.amounts[m] || 0); });
      var wsum = weights.reduce(function (a, b) { return a + b; }, 0);
      if (!wsum) { weights = isMonths.map(function () { return 1; }); wsum = weights.length; }
      var purchasesRest = 0;
      isMonths.forEach(function (m, i) {
        var p = purchases * weights[i] / wsum;
        var im = indexAt(m, l.line);
        purchasesRest += im ? p * CI / im : p;
      });
      return { openingHistorical: openHist, openingRestated: openRest, purchasesHistorical: purchases,
        purchasesRestated: purchasesRest, closingHistorical: closeHist, closingRestated: closeRest,
        costRestated: openRest + purchasesRest - closeRest };
    }

    var isRows = (is ? is.lines : []).map(function (l) {
      var s = signed(l);
      var hist = 0, rest = 0;
      var inv = null;
      if (l.basis === 'inventory') {
        inv = inventoryCost(l);
        if (inv) { hist = l.total; rest = inv.costRestated; }
      }
      if (inv) {
        // cost of sales rebuilt from inventory, see inventoryCost()
      } else if (l.basis === 'origin') {
        hist = l.total;
        var io = indexAt(l.origin, l.line);
        rest = io ? l.total * CI / io : l.total;
      } else {
        isMonths.forEach(function (m) {
          var a = l.amounts[m] || 0;
          if (!a) return;
          hist += a;
          var im = indexAt(m, l.line);
          rest += im ? a * CI / im : a;
        });
      }
      return { line: l.line, type: l.type, basis: inv ? 'inventory' : (l.basis === 'inventory' ? 'monthly' : l.basis), origin: l.origin, amounts: l.amounts,
        sign: s, historical: s * hist, restated: s * rest, factor: hist ? rest / hist : 1, inventory: inv };
    });

    var profitRows = isRows.filter(function (r) { return r.type !== 'dividend'; });
    var profitHist = profitRows.reduce(function (a, r) { return a + r.historical; }, 0);
    var profitRest = profitRows.reduce(function (a, r) { return a + r.restated; }, 0);
    var divRows = isRows.filter(function (r) { return r.type === 'dividend'; });
    var divHist = divRows.reduce(function (a, r) { return a + r.historical; }, 0);
    var divRest = divRows.reduce(function (a, r) { return a + r.restated; }, 0);

    // historical retained earnings roll-forward check
    var reRollHist = totals.opening.retained + profitHist - divHist;
    if (is && Math.abs(reRollHist - totals.closing.retained) > Math.max(1, Math.abs(totals.closing.retained) * 0.0005)) {
      issues.push({ level: 'warning', text: 'Historical figures do not tie: opening retained earnings plus profit minus dividends gives ' + round(reRollHist, 2) +
        ', but the closing balance sheet gives ' + round(totals.closing.retained, 2) + '. The difference ends up in the monetary gain or loss.' });
    }

    // ----- gain or loss on the net monetary position -----
    var reOpenRestated = totals.openingRestated.retained; // opening RE in closing currency
    var reCloseRestated = totals.closingRestated.retained;
    var monetary = reCloseRestated - reOpenRestated - profitRest + divRest;

    function nmp(key) {
      return bsRows.filter(function (r) { return r.kind === 'monetary'; }).reduce(function (a, r) {
        return a + (r.section === 'asset' ? r[key] : -r[key]);
      }, 0);
    }
    var nmpOpen = nmp('opening'), nmpClose = nmp('closing');
    var yearMonths = [];
    for (var k = 1; k <= monthDiff(openingMonth, reportMonth); k++) yearMonths.push(addMonths(openingMonth, k));
    var avgIdx = yearMonths.map(function (m) { return idx.map[m]; }).filter(Boolean);
    avgIdx = avgIdx.length ? avgIdx.reduce(function (a, b) { return a + b; }, 0) / avgIdx.length : (CI + OI) / 2;

    // Independent check: rebuild the net monetary position month by month from the flows we can see
    // (sales and costs, purchases, new assets, new capital, dividends) and charge each month's
    // position with the inflation from then to the year-end. Whatever change in the position the
    // flows don't explain is spread evenly over the year.
    var flows = {};
    yearMonths.forEach(function (m) { flows[m] = 0; });
    function addFlow(m, v) { if (flows[m] !== undefined) flows[m] += v; else flows._outside = (flows._outside || 0) + v; }
    isRows.forEach(function (r) {
      var s = r.type === 'dividend' ? -1 : r.sign;
      if (r.basis === 'origin') return; // depreciation: no money moves
      if (r.basis === 'inventory' && r.inventory) {
        var w = isMonths.map(function (m) { return Math.abs(r.amounts[m] || 0); });
        var ws = w.reduce(function (a, b) { return a + b; }, 0) || 1;
        isMonths.forEach(function (m, i) { addFlow(m, -r.inventory.purchasesHistorical * w[i] / ws); });
        return;
      }
      isMonths.forEach(function (m) { addFlow(m, s * (r.amounts[m] || 0)); });
    });
    bsRows.forEach(function (r) {
      if (!r.origin || monthDiff(openingMonth, r.origin) <= 0 || monthDiff(r.origin, reportMonth) < 0) return;
      var change = r.closing - r.opening;
      if (r.kind === 'equity' && change) addFlow(r.origin, change);
      else if (r.kind === 'nonmonetary' && change > 0 && invRows.indexOf(r) < 0) addFlow(r.origin, -change);
    });
    var explained = 0;
    yearMonths.forEach(function (m) { explained += flows[m]; });
    var unexplained = (nmpClose - nmpOpen) - explained;
    var estimate = -nmpOpen * (CI / OI - 1);
    yearMonths.forEach(function (m) { if (idx.map[m]) estimate -= flows[m] * (CI / idx.map[m] - 1); });
    estimate -= unexplained * (CI / avgIdx - 1);
    var monthlyPosition = [];
    var running = nmpOpen;
    var openingEffect = -nmpOpen * (CI / OI - 1);
    var unexplainedEffect = -unexplained * (CI / avgIdx - 1);
    yearMonths.forEach(function (m) {
      running += flows[m] + unexplained / yearMonths.length;
      var inflationToEnd = idx.map[m] ? CI / idx.map[m] - 1 : 0;
      monthlyPosition.push({ month: m, flow: flows[m], position: running, inflationToEnd: inflationToEnd, effect: -flows[m] * inflationToEnd });
    });

    // ----- inflation indicators -----
    var threeBack = addMonths(reportMonth, -36);
    var cum3 = idx.map[threeBack] ? CI / idx.map[threeBack] - 1 : null;
    var monthly = [];
    yearMonths.forEach(function (m) {
      var prev = idx.map[addMonths(m, -1)];
      if (idx.map[m] && prev) monthly.push({ month: m, rate: idx.map[m] / prev - 1 });
    });

    return {
      reportMonth: reportMonth,
      openingMonth: openingMonth,
      closingIndex: CI,
      openingIndex: OI,
      averageIndex: avgIdx,
      annualInflation: CI / OI - 1,
      cumulative3y: cum3,
      cumulative3yFrom: threeBack,
      monthlyInflation: monthly,
      balanceSheet: bsRows,
      totals: totals,
      incomeStatement: isRows,
      months: isMonths,
      profit: { historical: profitHist, restated: profitRest },
      dividends: { historical: divHist, restated: divRest },
      monetary: {
        gainLoss: monetary,
        estimate: estimate,
        unexplained: unexplained,
        unexplainedEffect: unexplainedEffect,
        openingEffect: openingEffect,
        monthlyPosition: monthlyPosition,
        nmpOpening: nmpOpen,
        nmpClosing: nmpClose,
        reOpeningRestated: reOpenRestated,
        reClosingRestated: reCloseRestated
      },
      netProfitRestated: profitRest + monetary,
      issues: issues
    };
  }

  /** Factors table for display: CI / index for every month in the file. */
  function factorTable(index, reportMonth) {
    var CI = index.map[reportMonth];
    return index.months.filter(function (m) { return monthDiff(m, reportMonth) >= 0; }).map(function (m) {
      return { month: m, index: index.map[m], factor: CI / index.map[m] };
    });
  }

  return {
    parseMonth: parseMonth,
    parseNumber: parseNumber,
    addMonths: addMonths,
    monthDiff: monthDiff,
    readIndex: readIndex,
    readBalanceSheet: readBalanceSheet,
    readIncomeStatement: readIncomeStatement,
    identifySheets: identifySheets,
    restate: restate,
    factorTable: factorTable,
    KIND_LABEL: KIND_LABEL,
    round: round
  };
}));
