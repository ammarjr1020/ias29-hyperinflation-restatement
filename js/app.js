/* Page logic: load files, run the IAS 29 engine, show the results, export to Excel. */
(function () {
  'use strict';

  var $ = function (id) { return document.getElementById(id); };
  var MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

  var state = { inputs: null, result: null, isSample: false, fileLabel: '' };

  // ---------- formatting ----------

  function monthLabel(key) {
    if (!key) return '';
    return MONTH_NAMES[+key.slice(5, 7) - 1] + ' ' + key.slice(0, 4);
  }
  var nf0 = new Intl.NumberFormat('en-US', { maximumFractionDigits: 0 });
  function money(n) {
    if (n === null || n === undefined || isNaN(n)) return '';
    var r = Math.round(n);
    if (r === 0) return '–';
    return r < 0 ? '(' + nf0.format(-r) + ')' : nf0.format(r);
  }
  function factor(n) { return n === null || n === undefined ? '' : n.toFixed(4); }
  function pct(n, d) { return n === null || n === undefined ? 'n/a' : (n * 100).toFixed(d === undefined ? 1 : d) + '%'; }
  function esc(s) {
    return String(s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; });
  }
  function gainLoss(n) { return n >= 0 ? 'gain' : 'loss'; }

  // ---------- reading files ----------

  function parseCSV(text) {
    text = text.replace(/^\uFEFF/, '');
    var first = text.split(/\r?\n/)[0] || '';
    var delim = [',', ';', '\t'].map(function (d) { return [d, first.split(d).length]; }).sort(function (a, b) { return b[1] - a[1]; })[0][0];
    var rows = [], row = [], cell = '', q = false;
    for (var i = 0; i < text.length; i++) {
      var ch = text[i];
      if (q) {
        if (ch === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; }
        else cell += ch;
      } else if (ch === '"') q = true;
      else if (ch === delim) { row.push(cell); cell = ''; }
      else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && text[i + 1] === '\n') i++;
        row.push(cell); rows.push(row); row = []; cell = '';
      } else cell += ch;
    }
    if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
    return rows;
  }

  function readXlsx(buffer) {
    var wb = new ExcelJS.Workbook();
    return wb.xlsx.load(buffer).then(function () {
      var sheets = [];
      wb.eachSheet(function (ws) {
        var rows = [];
        ws.eachRow({ includeEmpty: true }, function (row, n) { rows[n - 1] = row.values.slice(1); });
        for (var i = 0; i < rows.length; i++) if (!rows[i]) rows[i] = [];
        sheets.push({ name: ws.name, rows: rows });
      });
      return sheets;
    });
  }

  function readFile(file) {
    var isX = /\.xlsx$/i.test(file.name);
    return new Promise(function (resolve, reject) {
      var fr = new FileReader();
      fr.onerror = function () { reject(new Error('Could not read ' + file.name + '.')); };
      fr.onload = function () {
        if (isX) readXlsx(fr.result).then(resolve, function () { reject(new Error(file.name + ' could not be opened as an Excel workbook. Is it an .xlsx file?')); });
        else resolve([{ name: file.name.replace(/\.[^.]+$/, ''), rows: parseCSV(fr.result) }]);
      };
      if (isX) fr.readAsArrayBuffer(file); else fr.readAsText(file);
    });
  }

  function loadFiles(files) {
    files = Array.prototype.slice.call(files);
    if (!files.length) return;
    $('load-msg').textContent = '';
    $('fname').textContent = files.map(function (f) { return f.name; }).join(', ');
    if (files.some(function (f) { return /\.xls$/i.test(f.name); })) {
      $('load-msg').textContent = 'Old .xls files can\'t be read. In Excel, use File > Save As > Excel Workbook (.xlsx) first.';
      return;
    }
    Promise.all(files.map(readFile)).then(function (lists) {
      var sheets = [].concat.apply([], lists);
      useSheets(sheets, false, files.map(function (f) { return f.name; }).join(', '));
    }).catch(function (e) { $('load-msg').textContent = e.message; });
  }

  function useSheets(sheets, isSample, label, meta) {
    var found = IAS29.identifySheets(sheets);
    var missing = [];
    if (!found.index) missing.push('Price index (columns Month, Index)');
    if (!found.bs) missing.push('Balance sheet (columns Line, Section, Kind, Origin, Opening, Closing)');
    if (!found.is) missing.push('Income statement (columns Line, Type, then one column per month)');
    if (missing.length) {
      $('load-msg').textContent = 'Could not find: ' + missing.join('; ') + '. Download the blank template to see the layout.';
      return;
    }
    try {
      state.inputs = {
        index: IAS29.readIndex(found.index.rows),
        bs: IAS29.readBalanceSheet(found.bs.rows),
        is: IAS29.readIncomeStatement(found.is.rows)
      };
    } catch (e) {
      $('load-msg').textContent = e.message;
      return;
    }
    state.isSample = isSample;
    state.fileLabel = label;
    $('sample-note').hidden = !isSample;
    $('set-company').value = meta && meta.company ? meta.company : (isSample ? '' : label.replace(/\.(xlsx|csv|txt)$/i, ''));
    $('set-currency').value = meta && meta.currency ? meta.currency : ($('set-currency').value || 'SDG');

    // year-end choices: every index month; default to the last month of the income statement
    var months = state.inputs.index.months;
    var isMonths = state.inputs.is.months.slice().sort();
    var report = isMonths.length ? isMonths[isMonths.length - 1] : months[months.length - 1];
    if (months.indexOf(report) < 0) report = months[months.length - 1];
    fillSelect($('set-report'), months, report);
    fillSelect($('set-opening'), months, IAS29.addMonths(report, -12));
    $('step-settings').hidden = false;
    run();
  }

  function fillSelect(sel, months, chosen) {
    sel.innerHTML = months.slice().reverse().map(function (m) {
      return '<option value="' + m + '"' + (m === chosen ? ' selected' : '') + '>' + monthLabel(m) + '</option>';
    }).join('');
    if (months.indexOf(chosen) < 0) {
      var o = document.createElement('option');
      o.value = chosen; o.textContent = monthLabel(chosen) + ' (no index)'; o.selected = true;
      sel.insertBefore(o, sel.firstChild);
    }
  }

  // ---------- running ----------

  function run() {
    if (!state.inputs) return;
    $('load-msg').textContent = '';
    try {
      state.result = IAS29.restate({
        index: state.inputs.index, bs: state.inputs.bs, is: state.inputs.is,
        settings: { reportMonth: $('set-report').value, openingMonth: $('set-opening').value }
      });
    } catch (e) {
      state.result = null;
      $('results').hidden = true;
      $('issues').innerHTML = '<div class="issues err"><strong>' + esc(e.message) + '</strong></div>';
      return;
    }
    render();
  }

  // ---------- rendering ----------

  function render() {
    var r = state.result;
    var cur = esc($('set-currency').value || '');
    renderIssues(r.issues);
    renderKpis(r, cur);
    renderBalanceSheet(r, cur);
    renderIncome(r, cur);
    renderMonetary(r, cur);
    renderIndex(r);
    $('results').hidden = false;
  }

  function renderIssues(issues) {
    var errs = issues.filter(function (i) { return i.level === 'error'; });
    var warns = issues.filter(function (i) { return i.level !== 'error'; });
    var html = '';
    if (errs.length) html += '<div class="issues err"><strong>Fix these in your file, then load it again:</strong><ul>' + errs.map(function (i) { return '<li>' + esc(i.text) + '</li>'; }).join('') + '</ul></div>';
    if (warns.length) html += '<div class="issues warn"><strong>Worth a look:</strong><ul>' + warns.map(function (i) { return '<li>' + esc(i.text) + '</li>'; }).join('') + '</ul></div>';
    $('issues').innerHTML = html;
  }

  function kpi(label, value, sub, cls) {
    return '<div class="kpi ' + (cls || '') + '"><div class="label">' + label + '</div><div class="value">' + value + '</div><div class="sub">' + sub + '</div></div>';
  }

  function renderKpis(r, cur) {
    var cum = r.cumulative3y;
    var cumSub = cum === null ? 'Needs an index from ' + monthLabel(r.cumulative3yFrom) :
      monthLabel(r.cumulative3yFrom) + ' to ' + monthLabel(r.reportMonth) + '<br><span class="badge ' + (cum >= 1 ? 'hi' : 'lo') + '">' +
      (cum >= 1 ? 'At or above the 100% IAS 29 sign' : 'Below the 100% IAS 29 sign') + '</span>';
    var g = r.monetary.gainLoss;
    $('kpis').innerHTML =
      kpi('Inflation this year', pct(r.annualInflation), monthLabel(r.openingMonth) + ' to ' + monthLabel(r.reportMonth)) +
      kpi('Inflation over 3 years', pct(cum, 0), cumSub) +
      kpi('Profit before monetary item', money(r.profit.restated), 'restated, against ' + money(r.profit.historical) + ' historical') +
      kpi('Monetary ' + gainLoss(g), money(g), 'on the net monetary position', g >= 0 ? 'good' : 'bad') +
      kpi('Profit for the year', money(r.netProfitRestated), 'restated, in ' + cur + ' of ' + monthLabel(r.reportMonth), r.netProfitRestated >= 0 ? '' : 'bad');
  }

  var KIND_TAG = { monetary: 'm', nonmonetary: 'nm', current: 'cv', equity: 'eq', retained: '' };

  function renderBalanceSheet(r, cur) {
    var head = '<tr><th>Line</th><th class="l">Kind</th><th>Origin</th>' +
      '<th>Historical<br>' + monthLabel(r.openingMonth) + '</th>' +
      '<th>Historical<br>' + monthLabel(r.reportMonth) + '</th>' +
      '<th>Factor</th>' +
      '<th>Restated<br>' + monthLabel(r.reportMonth) + '</th>' +
      '<th>Comparative<br>' + monthLabel(r.openingMonth) + ' restated</th></tr>';
    var body = '';
    var sections = [['asset', 'Assets', 'Total assets'], ['liability', 'Liabilities', 'Total liabilities'], ['equity', 'Equity', 'Total equity']];
    var sums = {};
    sections.forEach(function (s) {
      var rows = r.balanceSheet.filter(function (b) { return b.section === s[0]; });
      body += '<tr class="sec"><td colspan="8">' + s[1] + '</td></tr>';
      var t = { opening: 0, closing: 0, closingRestated: 0, openingRestated: 0 };
      rows.forEach(function (b) {
        Object.keys(t).forEach(function (k) { t[k] += b[k]; });
        var f = b.kind === 'retained' ? '<span class="muted">balance</span>' : factor(b.factor);
        body += '<tr' + (b.kind === 'retained' ? ' class="hl"' : '') + '><td>' + esc(b.line) + '</td>' +
          '<td class="k">' + (b.kind === 'retained' ? '' : '<span class="tag ' + KIND_TAG[b.kind] + '">' + b.kindLabel + '</span>') + '</td>' +
          '<td class="c">' + (b.origin ? monthLabel(b.origin) : '') + '</td>' +
          '<td class="n">' + money(b.opening) + '</td><td class="n">' + money(b.closing) + '</td>' +
          '<td class="n">' + f + '</td>' +
          '<td class="n">' + money(b.closingRestated) + '</td><td class="n">' + money(b.openingRestated) + '</td></tr>';
      });
      sums[s[0]] = t;
      body += '<tr class="sub"><td colspan="3">' + s[2] + '</td><td class="n">' + money(t.opening) + '</td><td class="n">' + money(t.closing) +
        '</td><td></td><td class="n">' + money(t.closingRestated) + '</td><td class="n">' + money(t.openingRestated) + '</td></tr>';
    });
    var le = {};
    ['opening', 'closing', 'closingRestated', 'openingRestated'].forEach(function (k) { le[k] = sums.liability[k] + sums.equity[k]; });
    body += '<tr class="total"><td colspan="3">Total equity and liabilities</td><td class="n">' + money(le.opening) + '</td><td class="n">' + money(le.closing) +
      '</td><td></td><td class="n">' + money(le.closingRestated) + '</td><td class="n">' + money(le.openingRestated) + '</td></tr>';

    $('tab-bs').innerHTML =
      '<h3>Statement of financial position</h3>' +
      '<p class="small muted">' + cur + '. Restated columns are in money of ' + monthLabel(r.reportMonth) + ' (index ' + r.closingIndex + '). ' +
      'Factor = index at the year-end ÷ index for the origin month. Monetary and current-value lines keep a factor of 1.</p>' +
      '<div class="table-wrap"><table class="fs">' + head + body + '</table></div>';
  }

  function renderIncome(r, cur) {
    var rows = r.incomeStatement.filter(function (l) { return l.type !== 'dividend'; });
    var basisText = { monthly: 'Month by month', origin: 'From origin', inventory: 'From inventory' };
    var body = '';
    rows.forEach(function (l) {
      var cls = l.restated > l.historical ? 'up' : 'down';
      body += '<tr><td>' + esc(l.line) + '</td><td class="c">' + basisText[l.basis] + (l.basis === 'origin' ? ' (' + monthLabel(l.origin) + ')' : '') +
        '</td><td class="n">' + money(l.historical) + '</td><td class="n">' + factor(l.factor) + '</td><td class="n">' + money(l.restated) +
        '</td><td class="n ' + cls + '">' + money(l.restated - l.historical) + '</td></tr>';
      if (l.inventory) {
        var v = l.inventory;
        body += '<tr class="note"><td colspan="6">&nbsp;&nbsp;Restated as opening inventory ' + money(v.openingRestated) + ' + purchases ' + money(v.purchasesRestated) +
          ' (historical ' + money(v.purchasesHistorical) + ') − closing inventory ' + money(v.closingRestated) + '</td></tr>';
      }
    });
    var p = r.profit, g = r.monetary.gainLoss;
    body += '<tr class="sub"><td colspan="2">Profit before the monetary item</td><td class="n">' + money(p.historical) + '</td><td></td><td class="n">' + money(p.restated) + '</td><td class="n">' + money(p.restated - p.historical) + '</td></tr>';
    body += '<tr class="hl"><td colspan="2">' + (g >= 0 ? 'Gain' : 'Loss') + ' on net monetary position</td><td class="n">–</td><td></td><td class="n">' + money(g) + '</td><td class="n">' + money(g) + '</td></tr>';
    body += '<tr class="total"><td colspan="2">Profit for the year</td><td class="n">' + money(p.historical) + '</td><td></td><td class="n">' + money(r.netProfitRestated) + '</td><td class="n">' + money(r.netProfitRestated - p.historical) + '</td></tr>';
    if (r.dividends.historical) {
      body += '<tr class="note"><td colspan="2">Dividends (shown in equity, not in profit)</td><td class="n">' + money(r.dividends.historical) + '</td><td></td><td class="n">' + money(r.dividends.restated) + '</td><td></td></tr>';
    }
    $('tab-is').innerHTML =
      '<h3>Income statement for the year to ' + monthLabel(r.reportMonth) + '</h3>' +
      '<p class="small muted">' + cur + '. Each month\'s amount is multiplied by index at the year-end ÷ index for that month. ' +
      'The factor shown is the overall effect on the line.</p>' +
      '<div class="table-wrap"><table class="fs"><tr><th>Line</th><th class="l">How restated</th><th>Historical</th><th>Factor</th><th>Restated</th><th>Change</th></tr>' + body + '</table></div>';
  }

  function renderMonetary(r, cur) {
    var m = r.monetary, g = m.gainLoss;
    var roll = '<table class="fs" style="max-width:560px">' +
      '<tr><td>Retained earnings at the start of the year, restated</td><td class="n">' + money(m.reOpeningRestated) + '</td></tr>' +
      '<tr><td>Add: restated profit before the monetary item</td><td class="n">' + money(r.profit.restated) + '</td></tr>' +
      (r.dividends.restated ? '<tr><td>Less: dividends, restated</td><td class="n">' + money(-r.dividends.restated) + '</td></tr>' : '') +
      '<tr class="hl"><td>' + (g >= 0 ? 'Add: gain' : 'Less: loss') + ' on net monetary position</td><td class="n">' + money(g) + '</td></tr>' +
      '<tr class="total"><td>Retained earnings at the year-end, restated (balancing figure)</td><td class="n">' + money(m.reClosingRestated) + '</td></tr></table>';

    var diff = m.estimate - g;
    var ok = Math.abs(diff) <= Math.max(1, Math.abs(g) * 0.01);
    var check = '<div class="check ' + (ok ? 'ok' : 'off') + '">' +
      (ok ? '✓ The month-by-month check gives ' + money(m.estimate) + ', which agrees.' :
        'The month-by-month check gives ' + money(m.estimate) + ', a difference of ' + money(diff) + '. ' +
        'A gap usually means a line has the wrong Kind or origin date, the historical figures don\'t tie, or something moved that the tool can\'t see ' +
        '(for example a disposal, a revaluation or a current-value item that changed during the year).') + '</div>';
    if (Math.abs(m.unexplained) > 0.5) {
      check += '<p class="small muted">The flows in your file explain all but ' + money(m.unexplained) + ' of the change in the net monetary position. ' +
        'That part was spread evenly over the year in the check.</p>';
    }

    var rows = '<tr><td>Start of year</td><td class="n"></td><td class="n">' + money(m.nmpOpening) + '</td><td class="n">' + pct(r.annualInflation) + '</td><td class="n">' + money(m.openingEffect) + '</td></tr>';
    m.monthlyPosition.forEach(function (p) {
      rows += '<tr><td>' + monthLabel(p.month) + '</td><td class="n">' + money(p.flow) + '</td><td class="n">' + money(p.position) + '</td><td class="n">' + pct(p.inflationToEnd) + '</td><td class="n">' + money(p.effect) + '</td></tr>';
    });
    if (Math.abs(m.unexplained) > 0.5) rows += '<tr><td>Not explained, spread evenly</td><td class="n">' + money(m.unexplained) + '</td><td></td><td></td><td class="n">' + money(m.unexplainedEffect) + '</td></tr>';
    rows += '<tr class="total"><td>Total</td><td class="n">' + money(m.nmpClosing - m.nmpOpening) + '</td><td class="n">' + money(m.nmpClosing) + '</td><td></td><td class="n">' + money(m.estimate) + '</td></tr>';

    var side = m.nmpOpening >= 0 ? 'more monetary assets than monetary liabilities' : 'more monetary liabilities than monetary assets';
    $('tab-nmp').innerHTML =
      '<h3>Gain or loss on the net monetary position</h3>' +
      '<p>Money loses value as prices rise. A company holding more cash and receivables than it owes loses purchasing power, and one that owes more than it holds gains. ' +
      'At the start of the year this company had ' + side + ' (a net ' + (m.nmpOpening >= 0 ? 'asset' : 'liability') + ' of ' + money(Math.abs(m.nmpOpening)) + '), so the result is a <strong>' + gainLoss(g) + ' of ' + money(Math.abs(g)) + '</strong> ' + cur + '.</p>' +
      '<div class="two-col"><div>' +
      '<h3>How it ties into retained earnings</h3>' + roll + check +
      '</div><div>' +
      '<h3>Net monetary position by month</h3>' + positionChart(m) +
      '<p class="small muted">Monetary assets minus monetary liabilities at each month-end, rebuilt from the flows in your file.</p>' +
      '</div></div>' +
      '<h3>Month-by-month check</h3>' +
      '<p class="small muted">Each change in the position is charged with the inflation from that month to the year-end. Sales, costs, tax and dividends move it; depreciation does not; buying assets or inventory uses up monetary items.</p>' +
      '<div class="table-wrap"><table class="fs"><tr><th>Month</th><th>Change in position</th><th>Position at month-end</th><th>Inflation to year-end</th><th>Gain / (loss)</th></tr>' + rows + '</table></div>';
  }

  // ---------- charts (plain SVG) ----------

  function niceTicks(min, max, count) {
    var span = max - min || Math.abs(max) || 1;
    var step = Math.pow(10, Math.floor(Math.log10(span / count)));
    [1, 2, 2.5, 5, 10].some(function (m) { if (span / (step * m) <= count) { step *= m; return true; } return false; });
    var ticks = [];
    var top = Math.ceil(max / step - 1e-9) * step;
    for (var v = Math.floor(min / step + 1e-9) * step; v <= top + step * 0.001; v += step) ticks.push(v);
    return ticks;
  }
  function short(n) {
    var a = Math.abs(n);
    if (a >= 1e9) return (n / 1e9).toFixed(1).replace(/\.0$/, '') + 'B';
    if (a >= 1e6) return (n / 1e6).toFixed(1).replace(/\.0$/, '') + 'M';
    if (a >= 1e3) return (n / 1e3).toFixed(0) + 'K';
    return String(Math.round(n));
  }

  function positionChart(m) {
    var pts = [{ month: 'start', position: m.nmpOpening }].concat(m.monthlyPosition);
    var W = 460, H = 230, L = 52, R = 10, T = 12, B = 28;
    var vals = pts.map(function (p) { return p.position; });
    var ticks = niceTicks(Math.min(0, Math.min.apply(null, vals)), Math.max(0, Math.max.apply(null, vals)), 5);
    var lo = ticks[0], hi = ticks[ticks.length - 1];
    var y = function (v) { return T + (hi - v) / (hi - lo || 1) * (H - T - B); };
    var bw = (W - L - R) / pts.length;
    var s = '<svg class="chart" viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="Net monetary position by month">';
    ticks.forEach(function (t) { s += '<line class="grid" x1="' + L + '" x2="' + (W - R) + '" y1="' + y(t) + '" y2="' + y(t) + '"/><text x="' + (L - 6) + '" y="' + (y(t) + 4) + '" text-anchor="end">' + short(t) + '</text>'; });
    pts.forEach(function (p, i) {
      var x = L + i * bw + bw * 0.18, w = bw * 0.64, y0 = y(0), y1 = y(p.position);
      s += '<rect class="' + (p.position >= 0 ? 'bar-pos' : 'bar-neg') + '" x="' + x.toFixed(1) + '" y="' + Math.min(y0, y1).toFixed(1) + '" width="' + w.toFixed(1) + '" height="' + Math.max(1, Math.abs(y1 - y0)).toFixed(1) + '"><title>' +
        (p.month === 'start' ? 'Start of year' : monthLabel(p.month)) + ': ' + money(p.position) + '</title></rect>';
      var lab = p.month === 'start' ? 'Start' : MONTH_NAMES[+p.month.slice(5, 7) - 1].charAt(0);
      s += '<text x="' + (L + i * bw + bw / 2).toFixed(1) + '" y="' + (H - 10) + '" text-anchor="middle">' + lab + '</text>';
    });
    s += '<line class="zero" x1="' + L + '" x2="' + (W - R) + '" y1="' + y(0) + '" y2="' + y(0) + '"/></svg>';
    return s;
  }

  function indexChart(r) {
    var all = state.inputs.index.months.filter(function (mm) { return IAS29.monthDiff(mm, r.reportMonth) >= 0; });
    var map = state.inputs.index.map;
    var W = 720, H = 260, L = 56, R = 14, T = 14, B = 30;
    var vals = all.map(function (mm) { return map[mm]; });
    var ticks = niceTicks(0, Math.max.apply(null, vals), 5);
    var hi = ticks[ticks.length - 1];
    var x = function (i) { return L + (all.length > 1 ? i / (all.length - 1) : 0.5) * (W - L - R); };
    var y = function (v) { return T + (hi - v) / hi * (H - T - B); };
    var s = '<svg class="chart" viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="Price index over time">';
    ticks.forEach(function (t) { s += '<line class="grid" x1="' + L + '" x2="' + (W - R) + '" y1="' + y(t) + '" y2="' + y(t) + '"/><text x="' + (L - 6) + '" y="' + (y(t) + 4) + '" text-anchor="end">' + short(t) + '</text>'; });
    var oi = all.indexOf(r.openingMonth);
    if (oi >= 0) s += '<rect x="' + x(oi) + '" y="' + T + '" width="' + (x(all.length - 1) - x(oi)) + '" height="' + (H - T - B) + '" fill="currentColor" opacity=".05"/>';
    var d = all.map(function (mm, i) { return (i ? 'L' : 'M') + x(i).toFixed(1) + ' ' + y(map[mm]).toFixed(1); }).join(' ');
    s += '<path class="area" d="' + d + ' L' + x(all.length - 1).toFixed(1) + ' ' + y(0) + ' L' + x(0).toFixed(1) + ' ' + y(0) + ' Z"/>';
    s += '<path class="line" d="' + d + '"/>';
    all.forEach(function (mm, i) {
      if (+mm.slice(5, 7) === 1 || i === 0) s += '<text x="' + x(i).toFixed(1) + '" y="' + (H - 10) + '" text-anchor="middle">' + (+mm.slice(5, 7) === 1 ? mm.slice(0, 4) : monthLabel(mm)) + '</text>';
      s += '<circle class="dot" cx="' + x(i).toFixed(1) + '" cy="' + y(map[mm]).toFixed(1) + '" r="2.2"><title>' + monthLabel(mm) + ': ' + map[mm] + '</title></circle>';
    });
    s += '</svg>';
    return s;
  }

  function renderIndex(r) {
    var rows = IAS29.factorTable(state.inputs.index, r.reportMonth).filter(function (f) { return IAS29.monthDiff(r.openingMonth, f.month) >= 0; });
    var map = state.inputs.index.map;
    var body = rows.map(function (f) {
      var prev = map[IAS29.addMonths(f.month, -1)];
      return '<tr><td>' + monthLabel(f.month) + '</td><td class="n">' + f.index.toLocaleString('en-US', { maximumFractionDigits: 2 }) + '</td><td class="n">' +
        (prev ? pct(f.index / prev - 1) : '') + '</td><td class="n">' + factor(f.factor) + '</td></tr>';
    }).join('');
    $('tab-index').innerHTML =
      '<h3>General price index</h3>' +
      (state.isSample ? '<p class="small muted">Sample index, made up for illustration. It is not real CPI data.</p>' : '') +
      indexChart(r) +
      '<p class="small muted">The shaded area is the year being restated. Hover over a point to see its value.</p>' +
      '<h3>Conversion factors for the year</h3>' +
      '<div class="table-wrap"><table class="fs" style="max-width:560px"><tr><th>Month</th><th>Index</th><th>Monthly inflation</th><th>Factor to ' + monthLabel(r.reportMonth) + '</th></tr>' + body + '</table></div>' +
      '<p class="small muted">Older months are in the Excel file. Under IAS 29, a cumulative rate over three years that approaches or exceeds 100% is one sign of hyperinflation, alongside how people behave with money and prices.</p>';
  }

  // ---------- export ----------

  function download() {
    if (!state.result) return;
    var btn = $('download');
    btn.disabled = true;
    btn.textContent = 'Building the file…';
    var wb = IAS29Export.build(ExcelJS, state.result, state.inputs, {
      company: $('set-company').value, currency: $('set-currency').value, isSample: state.isSample
    });
    wb.xlsx.writeBuffer().then(function (buf) {
      var blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      var a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = 'IAS29_restatement_' + state.result.reportMonth + '.xlsx';
      document.body.appendChild(a);
      a.click();
      setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
    }).catch(function (e) {
      $('load-msg').textContent = 'The Excel file could not be built: ' + e.message;
    }).then(function () {
      btn.disabled = false;
      btn.textContent = 'Download Excel file';
    });
  }

  // ---------- wiring ----------

  $('file').addEventListener('change', function (e) { loadFiles(e.target.files); e.target.value = ''; });
  $('try-sample').addEventListener('click', function () {
    var s = window.IAS29_SAMPLE;
    $('fname').textContent = 'Sample data';
    useSheets(s.sheets, true, 'Sample data', { company: s.company, currency: s.currency });
  });
  ['set-report', 'set-opening'].forEach(function (id) { $(id).addEventListener('change', run); });
  ['set-currency'].forEach(function (id) { $(id).addEventListener('input', function () { if (state.result) render(); }); });
  $('download').addEventListener('click', download);

  document.querySelectorAll('.tab').forEach(function (t) {
    t.addEventListener('click', function () {
      document.querySelectorAll('.tab').forEach(function (x) { x.classList.toggle('active', x === t); x.setAttribute('aria-selected', x === t); });
      document.querySelectorAll('.panel').forEach(function (p) { p.hidden = p.id !== 'tab-' + t.dataset.tab; });
    });
  });

  var depth = 0;
  document.addEventListener('dragenter', function (e) { e.preventDefault(); depth++; document.body.classList.add('dragging'); });
  document.addEventListener('dragleave', function () { if (--depth <= 0) { depth = 0; document.body.classList.remove('dragging'); } });
  document.addEventListener('dragover', function (e) { e.preventDefault(); });
  document.addEventListener('drop', function (e) {
    e.preventDefault(); depth = 0; document.body.classList.remove('dragging');
    if (e.dataTransfer && e.dataTransfer.files.length) loadFiles(e.dataTransfer.files);
  });
})();
