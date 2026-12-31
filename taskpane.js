/* Excel AI Assistant — task pane logic (Office.js / Excel JavaScript API).
   Reads the active sheet, parses the instruction with commands.js,
   and executes directly on the live workbook with real formulas. */
(function () {
  'use strict';
  var C = window.ExcelAICommands;
  var undoStack = [];
  var uiLang = 'ar';

  var STR = {
    ar: { ready: 'جاهز. اكتب طلبك بالعربي أو الإنجليزي.', noSheet: 'مفيش بيانات في الشيت الحالي. افتح شيت فيه جدول (أول صف عناوين) وجرب تاني.',
      unknown: 'مش فاهم الطلب ده. جرب مثلًا: «اجمالي المبيعات لكل فرع» أو «رتب حسب السعر» أو «ضيف عمود ضريبة 14%».',
      done: 'تمام، خلصت.', undone: 'رجعت آخر خطوة.', noUndo: 'مفيش حاجة أرجعها.',
      needCol: 'مش لاقي العمود المطلوب في الشيت. اكتب اسم العمود زي ما هو في أول صف.',
      error: 'حصلت مشكلة: ' },
    en: { ready: 'Ready. Write your instruction in Arabic or English.', noSheet: 'No data on the active sheet. Open a sheet with a table (headers in row 1) and try again.',
      unknown: 'I did not understand that. Try: "total sales by branch", "sort by price", or "add a 14% tax column".',
      done: 'Done.', undone: 'Undid the last step.', noUndo: 'Nothing to undo.',
      needCol: 'Could not find that column. Use the header name from row 1.',
      error: 'Something went wrong: ' }
  };
  function s(key, lang) { return (STR[lang || uiLang] || STR.ar)[key]; }

  function log(msg, cls) {
    var el = document.getElementById('log');
    var div = document.createElement('div');
    div.className = 'msg ' + (cls || '');
    div.textContent = msg;
    el.prepend(div);
  }

  function setBusy(b) {
    document.getElementById('run').disabled = b;
    document.getElementById('status').textContent = b ? '…' : '';
  }

  // ---- workbook helpers -------------------------------------------------
  function readActiveSheet(ctx) {
    var sheet = ctx.workbook.worksheets.getActiveWorksheet();
    var used = sheet.getUsedRangeOrNullObject();
    used.load(['values', 'formulas', 'rowCount', 'columnCount', 'address']);
    sheet.load('name');
    return ctx.sync().then(function () {
      if (used.isNullObject || !used.values || used.values.length < 2) return null;
      return { sheet: sheet, name: sheet.name, values: used.values,
        formulas: used.formulas, rows: used.values.slice(1),
        headers: used.values[0].map(function (h) { return String(h == null ? '' : h); }) };
    });
  }

  function snapshot(data) {
    undoStack.push({ sheetName: data.name, formulas: JSON.parse(JSON.stringify(data.formulas)) });
    if (undoStack.length > 10) undoStack.shift();
  }

  function uniqueSheetName(ctx, base) {
    var sheets = ctx.workbook.worksheets;
    sheets.load('items/name');
    return ctx.sync().then(function () {
      var names = sheets.items.map(function (x) { return x.name; });
      var name = base, i = 2;
      while (names.indexOf(name) >= 0) { name = base + ' ' + (i++); }
      return name;
    });
  }

  function quoteSheet(name) { return "'" + String(name).replace(/'/g, "''") + "'"; }
  function rangeRef(sheetName, col, firstRow, lastRow) {
    var L = C.colLetter(col);
    return quoteSheet(sheetName) + '!' + L + firstRow + ':' + L + lastRow;
  }

  function writeSheet(ctx, name, grid, numberFormats) {
    var sheet = ctx.workbook.worksheets.add(name);
    var range = sheet.getRangeByIndexes(0, 0, grid.length, grid[0].length);
    range.values = grid.map(function (row) {
      return row.map(function (v) { return (typeof v === 'string' && v.charAt(0) === '=') ? null : v; });
    });
    // formulas separately so strings starting with = become real formulas
    grid.forEach(function (row, r) {
      row.forEach(function (v, c) {
        if (typeof v === 'string' && v.charAt(0) === '=') sheet.getCell(r, c).formulas = [[v]];
      });
    });
    sheet.getRangeByIndexes(0, 0, 1, grid[0].length).format.font.bold = true;
    if (numberFormats) {
      Object.keys(numberFormats).forEach(function (col) {
        var fmt = [];
        for (var fr = 0; fr < grid.length - 1; fr++) fmt.push([numberFormats[col]]);
        sheet.getRangeByIndexes(1, +col, grid.length - 1, 1).numberFormat = fmt;
      });
    }
    sheet.getUsedRange().format.autofitColumns();
    sheet.activate();
    return sheet;
  }

  // ---- operations -------------------------------------------------------
  var ops = {
    summary: function (ctx, data, intent) {
      var last = data.values.length;
      var cols = [];
      data.headers.forEach(function (h, i) { if (C.isNumericColumn(data.rows, i)) cols.push(i); });
      if (intent.column >= 0) cols = [intent.column];
      if (!cols.length) throw new Error(s('needCol', intent.lang));
      return uniqueSheetName(ctx, 'AI Summary').then(function (name) {
        var ar = intent.lang === 'ar';
        var grid = [[ar ? 'العمود' : 'Column', ar ? 'المجموع' : 'Total', ar ? 'المتوسط' : 'Average',
          ar ? 'العدد' : 'Count', ar ? 'الأكبر' : 'Max', ar ? 'الأصغر' : 'Min']];
        cols.forEach(function (col) {
          var ref = rangeRef(data.name, col, 2, last);
          grid.push([data.headers[col], '=SUM(' + ref + ')', '=AVERAGE(' + ref + ')',
            '=COUNT(' + ref + ')', '=MAX(' + ref + ')', '=MIN(' + ref + ')']);
        });
        writeSheet(ctx, name, grid);
        return ar ? 'عملت شيت «' + name + '» فيه المجموع والمتوسط والعدد والأكبر والأصغر بمعادلات حقيقية.'
                  : 'Created sheet "' + name + '" with totals, averages, counts, max and min as live formulas.';
      });
    },

    groupBy: function (ctx, data, intent) {
      var last = data.values.length;
      var g = intent.groupColumn;
      var v = intent.column;
      if (g < 0) g = data.headers.findIndex(function (h, i) { return !C.isNumericColumn(data.rows, i); });
      if (v < 0 || v === g) v = C.firstNumericColumn(data.headers, data.rows, [g]);
      if (g < 0 || v < 0) throw new Error(s('needCol', intent.lang));
      var groups = C.distinctValues(data.rows, g);
      return uniqueSheetName(ctx, 'AI Split').then(function (name) {
        var ar = intent.lang === 'ar';
        var gRef = rangeRef(data.name, g, 2, last), vRef = rangeRef(data.name, v, 2, last);
        var grid = [[data.headers[g], ar ? 'العدد' : 'Count',
          (ar ? 'اجمالي ' : 'Total ') + data.headers[v],
          (ar ? 'متوسط ' : 'Average ') + data.headers[v],
          ar ? 'النسبة' : 'Share']];
        groups.forEach(function (gv, i) {
          var r = i + 2;
          grid.push([gv,
            '=COUNTIF(' + gRef + ',A' + r + ')',
            '=SUMIF(' + gRef + ',A' + r + ',' + vRef + ')',
            '=IFERROR(AVERAGEIF(' + gRef + ',A' + r + ',' + vRef + '),0)',
            '=IFERROR(C' + r + '/SUM(C$2:C$' + (groups.length + 1) + '),0)']);
        });
        grid.push([ar ? 'الاجمالي' : 'Grand total',
          '=SUM(B2:B' + (groups.length + 1) + ')', '=SUM(C2:C' + (groups.length + 1) + ')', '', '=SUM(E2:E' + (groups.length + 1) + ')']);
        writeSheet(ctx, name, grid, { 4: '0.0%' });
        return ar ? 'قسمت «' + data.headers[v] + '» حسب «' + data.headers[g] + '» في شيت «' + name + '» بمعادلات SUMIF/COUNTIF ونسب.'
                  : 'Split "' + data.headers[v] + '" by "' + data.headers[g] + '" into sheet "' + name + '" with SUMIF/COUNTIF formulas and shares.';
      });
    },

    chart: function (ctx, data, intent) {
      var self = this;
      return ops.groupBy.call(self, ctx, data, intent).then(function (msg) {
        var sheet = ctx.workbook.worksheets.getActiveWorksheet(); // the split sheet just created
        var used = sheet.getUsedRange();
        used.load('rowCount');
        return ctx.sync().then(function () {
          var chartType = intent.chartType === 'pie' ? 'Pie' : intent.chartType === 'line' ? 'Line' : 'ColumnClustered';
          var chart = sheet.charts.add(chartType, sheet.getRange('A1:C' + (used.rowCount - 1)), 'Auto');
          chart.title.text = data.headers[intent.column >= 0 ? intent.column : 0] || 'Chart';
          chart.setPosition('G2', 'N20');
          return msg + (intent.lang === 'ar' ? ' وضفت رسم بياني أصلي من إكسيل.' : ' Added a native Excel chart.');
        });
      });
    },

    taxColumn: function (ctx, data, intent) { return percentColumn(ctx, data, intent, 1 + intent.percent / 100, 'Tax'); },
    discountColumn: function (ctx, data, intent) { return percentColumn(ctx, data, intent, 1 - intent.percent / 100, 'Discount'); },

    calcColumn: function (ctx, data, intent) {
      var a = intent.column, b = intent.secondColumn;
      if (a < 0 || b < 0) throw new Error(s('needCol', intent.lang));
      snapshot(data);
      var newCol = data.headers.length;
      var ar = intent.lang === 'ar';
      data.sheet.getCell(0, newCol).values = [[data.headers[a] + ' ' + intent.operator + ' ' + data.headers[b]]];
      for (var r = 2; r <= data.values.length; r++) {
        data.sheet.getCell(r - 1, newCol).formulas =
          [['=' + C.colLetter(a) + r + intent.operator + C.colLetter(b) + r]];
      }
      data.sheet.getUsedRange().format.autofitColumns();
      return Promise.resolve(ar ? 'ضفت عمود حساب بمعادلات حقيقية.' : 'Added a calculated column with live formulas.');
    },

    sort: function (ctx, data, intent) {
      var col = intent.column >= 0 ? intent.column : C.firstNumericColumn(data.headers, data.rows, []);
      if (col < 0) throw new Error(s('needCol', intent.lang));
      snapshot(data);
      var range = data.sheet.getRangeByIndexes(1, 0, data.rows.length, data.headers.length);
      range.sort.apply([{ key: col, ascending: intent.direction === 'asc' }]);
      return Promise.resolve(intent.lang === 'ar'
        ? 'رتبت الجدول حسب «' + data.headers[col] + '» ' + (intent.direction === 'asc' ? 'تصاعدي.' : 'تنازلي.')
        : 'Sorted by "' + data.headers[col] + '" ' + intent.direction + '.');
    },

    filter: function (ctx, data, intent) {
      var col = intent.column >= 0 ? intent.column : C.firstNumericColumn(data.headers, data.rows, []);
      if (col < 0 || intent.value == null) throw new Error(s('needCol', intent.lang));
      var kept = data.rows.filter(function (r) {
        var v = parseFloat(String(r[col]).replace(/,/g, ''));
        return intent.condition === 'less' ? v < intent.value : v > intent.value;
      });
      return uniqueSheetName(ctx, 'AI Filter').then(function (name) {
        writeSheet(ctx, name, [data.headers].concat(kept.length ? kept : [data.headers.map(function () { return '—'; })]));
        return intent.lang === 'ar'
          ? 'طلعت ' + kept.length + ' صف في شيت «' + name + '» (الأصلي زي ما هو).'
          : 'Put ' + kept.length + ' matching rows in sheet "' + name + '" (original untouched).';
      });
    },

    dedupe: function (ctx, data, intent) { return rewriteClean(ctx, data, intent, true); },
    clean: function (ctx, data, intent) { return rewriteClean(ctx, data, intent, false); },

    topN: function (ctx, data, intent) {
      var col = intent.column >= 0 ? intent.column : C.firstNumericColumn(data.headers, data.rows, []);
      if (col < 0) throw new Error(s('needCol', intent.lang));
      var sorted = data.rows.slice().sort(function (x, y) {
        return (parseFloat(y[col]) || 0) - (parseFloat(x[col]) || 0);
      }).slice(0, intent.n || 10);
      return uniqueSheetName(ctx, 'AI Top ' + (intent.n || 10)).then(function (name) {
        writeSheet(ctx, name, [data.headers].concat(sorted));
        return intent.lang === 'ar'
          ? 'أعلى ' + sorted.length + ' حسب «' + data.headers[col] + '» في شيت «' + name + '».'
          : 'Top ' + sorted.length + ' by "' + data.headers[col] + '" in sheet "' + name + '".';
      });
    },

    monthly: function (ctx, data, intent) {
      var dateCol = data.headers.findIndex(function (h, i) {
        return /date|تاريخ/i.test(h) || data.rows.some(function (r) { return r[i] instanceof Date; });
      });
      var v = intent.column >= 0 && intent.column !== dateCol
        ? intent.column : C.firstNumericColumn(data.headers, data.rows, [dateCol]);
      if (dateCol < 0 || v < 0) throw new Error(s('needCol', intent.lang));
      var byMonth = {};
      data.rows.forEach(function (r) {
        var raw = r[dateCol];
        // Office.js returns dates as Excel serial numbers
        var d = raw instanceof Date ? raw
          : (typeof raw === 'number' && raw > 20000) ? new Date(Math.round((raw - 25569) * 86400 * 1000))
          : new Date(raw);
        if (isNaN(d)) return;
        var k = d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
        byMonth[k] = (byMonth[k] || 0) + (parseFloat(String(r[v]).replace(/,/g, '')) || 0);
      });
      var months = Object.keys(byMonth).sort();
      return uniqueSheetName(ctx, 'AI Monthly').then(function (name) {
        var ar = intent.lang === 'ar';
        var grid = [[ar ? 'الشهر' : 'Month', (ar ? 'اجمالي ' : 'Total ') + data.headers[v], ar ? 'النمو' : 'Growth']];
        months.forEach(function (m, i) {
          var r = i + 2;
          grid.push([m, byMonth[m], i === 0 ? 0 : '=IFERROR(B' + r + '/B' + (r - 1) + '-1,0)']);
        });
        writeSheet(ctx, name, grid, { 2: '0.0%' });
        return ar ? 'جمعت «' + data.headers[v] + '» شهريًا مع نسبة النمو في شيت «' + name + '».'
                  : 'Monthly totals of "' + data.headers[v] + '" with growth % in sheet "' + name + '".';
      });
    }
  };

  function percentColumn(ctx, data, intent, factor, label) {
    var col = intent.column >= 0 ? intent.column : C.firstNumericColumn(data.headers, data.rows, []);
    if (col < 0) throw new Error(s('needCol', intent.lang));
    snapshot(data);
    var newCol = data.headers.length;
    var ar = intent.lang === 'ar';
    var title = (intent.op === 'taxColumn'
      ? (ar ? 'بعد ضريبة ' : 'With tax ') : (ar ? 'بعد خصم ' : 'After discount ')) + intent.percent + '%';
    data.sheet.getCell(0, newCol).values = [[title]];
    for (var r = 2; r <= data.values.length; r++) {
      data.sheet.getCell(r - 1, newCol).formulas =
        [['=' + C.colLetter(col) + r + '*' + factor.toFixed(6)]];
    }
    data.sheet.getUsedRange().format.autofitColumns();
    return Promise.resolve(ar
      ? 'ضفت عمود «' + title + '» بمعادلات على «' + data.headers[col] + '».'
      : 'Added column "' + title + '" with formulas on "' + data.headers[col] + '".');
  }

  function rewriteClean(ctx, data, intent, dedupeOnly) {
    snapshot(data);
    var seen = {}, out = [];
    data.rows.forEach(function (r) {
      var cleaned = r.map(function (v) { return typeof v === 'string' ? v.trim() : v; });
      if (cleaned.every(function (v) { return v === '' || v == null; })) return;
      if (dedupeOnly) {
        var k = JSON.stringify(cleaned);
        if (seen[k]) return;
        seen[k] = true;
      }
      out.push(cleaned);
    });
    var removed = data.rows.length - out.length;
    var used = data.sheet.getUsedRange();
    used.clear();
    var grid = [data.headers].concat(out);
    data.sheet.getRangeByIndexes(0, 0, grid.length, data.headers.length).values = grid;
    data.sheet.getUsedRange().format.autofitColumns();
    return Promise.resolve(intent.lang === 'ar'
      ? 'نضفت الجدول وشلت ' + removed + ' صف. تقدر ترجع بزر التراجع.'
      : 'Cleaned the table and removed ' + removed + ' rows. Undo is available.');
  }

  function undo() {
    var snap = undoStack.pop();
    if (!snap) { log(s('noUndo'), 'err'); return; }
    Excel.run(function (ctx) {
      var sheet = ctx.workbook.worksheets.getItem(snap.sheetName);
      sheet.getUsedRange().clear();
      sheet.getRangeByIndexes(0, 0, snap.formulas.length, snap.formulas[0].length).formulas = snap.formulas;
      sheet.activate();
      return ctx.sync();
    }).then(function () { log(s('undone'), 'ok'); })
      .catch(function (e) { log(s('error') + e.message, 'err'); });
  }

  function run() {
    var text = document.getElementById('instruction').value.trim();
    if (!text) return;
    log('› ' + text, 'user');
    setBusy(true);
    Excel.run(function (ctx) {
      return readActiveSheet(ctx).then(function (data) {
        if (!data) { log(s('noSheet', C.detectLang(text)), 'err'); return null; }
        var intent = C.parseInstruction(text, data.headers);
        if (intent.op === 'unknown' || !ops[intent.op]) {
          log(s('unknown', intent.lang), 'err'); return null;
        }
        return ops[intent.op](ctx, data, intent).then(function (msg) {
          return ctx.sync().then(function () { log(msg, 'ok'); });
        });
      });
    }).catch(function (e) { log(s('error', C.detectLang(text)) + (e && e.message ? e.message : e), 'err'); })
      .then(function () { setBusy(false); });
  }

  function applyLang(lang) {
    uiLang = lang;
    document.documentElement.lang = lang;
    document.documentElement.dir = lang === 'ar' ? 'rtl' : 'ltr';
    document.querySelectorAll('[data-ar]').forEach(function (el) {
      el.textContent = lang === 'ar' ? el.getAttribute('data-ar') : el.getAttribute('data-en');
    });
    document.getElementById('instruction').placeholder = lang === 'ar'
      ? 'اكتب طلبك… مثال: اجمالي المبيعات لكل فرع'
      : 'Write your instruction… e.g. total sales by branch';
  }

  Office.onReady(function (info) {
    if (info.host !== Office.HostType.Excel) {
      log('This add-in runs inside Microsoft Excel.', 'err');
    }
    document.getElementById('run').addEventListener('click', run);
    document.getElementById('undo').addEventListener('click', undo);
    document.getElementById('instruction').addEventListener('keydown', function (e) {
      if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) run();
    });
    document.querySelectorAll('.chip').forEach(function (chip) {
      chip.addEventListener('click', function () {
        document.getElementById('instruction').value = chip.getAttribute('data-cmd');
        run();
      });
    });
    document.getElementById('langToggle').addEventListener('click', function () {
      applyLang(uiLang === 'ar' ? 'en' : 'ar');
    });
    applyLang('ar');
    log(s('ready'), 'ok');
  });
})();
