/* Excel AI Assistant — bilingual command engine (pure, testable).
   Parses Arabic (Egyptian dialect) and English instructions into intents.
   No Office.js dependency here; taskpane.js executes intents on the workbook. */
(function (global) {
  'use strict';

  function normalize(s) {
    return String(s == null ? '' : s)
      .toLowerCase()
      .replace(/[ً-ٰٟ]/g, '')          // Arabic diacritics
      .replace(/[إأآا]/g, 'ا')
      .replace(/ة/g, 'ه')
      .replace(/ى/g, 'ي')
      .replace(/ؤ/g, 'و')
      .replace(/ئ/g, 'ي')
      .replace(/[٠-٩]/g, function (d) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(d); })
      .replace(/[%٪]/g, ' % ')
      .replace(/[،,؛;:!?؟."'`()\[\]{}]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function detectLang(text) {
    return /[؀-ۿ]/.test(String(text || '')) ? 'ar' : 'en';
  }

  // Strip the definite article and common prefixes for header matching.
  function stripAl(w) {
    return w.replace(/^ال/, '').replace(/^لل/, '').replace(/^بال/, '');
  }

  function headerTokens(h) {
    return normalize(h).split(' ').map(stripAl).filter(Boolean);
  }

  // Find which header the instruction mentions. Returns index or -1.
  // Prefers longest token overlap; also matches synonyms.
  var SYNONYMS = {
    'مبيعات': ['sales', 'revenue', 'amount', 'total', 'قيمه', 'مبلغ', 'اجمالي'],
    'sales': ['مبيعات', 'revenue', 'amount'],
    'فرع': ['branch', 'store', 'shop', 'محل'],
    'branch': ['فرع', 'store'],
    'منتج': ['product', 'item', 'صنف'],
    'product': ['منتج', 'item'],
    'بائع': ['seller', 'salesperson', 'موظف', 'مندوب'],
    'seller': ['بائع', 'salesperson'],
    'سعر': ['price', 'cost', 'تكلفه'],
    'price': ['سعر', 'cost'],
    'كميه': ['quantity', 'qty', 'عدد'],
    'quantity': ['كميه', 'qty'],
    'تاريخ': ['date', 'يوم', 'شهر'],
    'date': ['تاريخ'],
    'عميل': ['customer', 'client', 'زبون'],
    'customer': ['عميل', 'client'],
    'مدينه': ['city', 'محافظه'],
    'city': ['مدينه'],
    'راتب': ['salary', 'مرتب', 'اجر'],
    'salary': ['راتب', 'مرتب']
  };

  function findColumn(text, headers, exclude) {
    var words = normalize(text).split(' ').map(stripAl);
    var best = -1, bestScore = 0;
    (headers || []).forEach(function (h, i) {
      if (exclude && exclude.indexOf(i) >= 0) return;
      var toks = headerTokens(h);
      var score = 0;
      toks.forEach(function (t) {
        if (words.indexOf(t) >= 0) score += 2;
        var syn = SYNONYMS[t] || [];
        syn.forEach(function (s) { if (words.indexOf(stripAl(normalize(s))) >= 0) score += 1; });
      });
      // also: instruction word is a synonym key pointing at this header
      words.forEach(function (w) {
        var syn = SYNONYMS[w] || [];
        syn.forEach(function (s) { if (toks.indexOf(stripAl(normalize(s))) >= 0) score += 1; });
      });
      if (score > bestScore) { bestScore = score; best = i; }
    });
    return bestScore > 0 ? best : -1;
  }

  function has(text, list) {
    var t = ' ' + normalize(text) + ' ';
    return list.some(function (k) { return t.indexOf(' ' + normalize(k) + ' ') >= 0 || t.indexOf(normalize(k)) >= 0; });
  }

  function firstNumber(text) {
    var m = normalize(text).match(/-?\d+(?:\.\d+)?/);
    return m ? parseFloat(m[0]) : null;
  }

  var KW = {
    chart: ['رسم بياني', 'رسم', 'شارت', 'chart', 'graph', 'plot'],
    group: ['لكل', 'حسب', 'تقسيم', 'قسم', 'مجمع', 'group by', 'group', 'per ', 'by '],
    total: ['اجمالي', 'مجموع', 'جمع', 'total', 'sum'],
    average: ['متوسط', 'average', 'avg', 'mean'],
    count: ['عدد', 'count', 'كام مره', 'how many'],
    minmax: ['اكبر', 'اصغر', 'اعلي', 'اقل قيمه', 'max', 'min', 'highest value', 'lowest'],
    sort: ['رتب', 'ترتيب', 'sort', 'order by'],
    filter: ['فلتر', 'صفي', 'filter', 'بس اللي', 'only where', 'show only'],
    dedupe: ['مكرر', 'تكرار', 'duplicate', 'dedupe', 'unique'],
    clean: ['نضف', 'تنضيف', 'clean', 'فاضي', 'empty rows', 'مسافات'],
    tax: ['ضريبه', 'ضريبة', 'tax', 'vat', 'قيمه مضافه'],
    discount: ['خصم', 'discount'],
    percent: ['نسبه', 'نسبة', 'percent', 'percentage', 'share', '%'],
    top: ['اعلي', 'اكبر', 'top', 'highest', 'افضل'],
    monthly: ['شهري', 'كل شهر', 'monthly', 'per month', 'نمو'],
    growth: ['نمو', 'growth'],
    addColumn: ['عمود', 'column', 'ضيف', 'اضف', 'add'],
    multiply: ['في', 'ضرب', '×', 'x', 'times', 'multiply'],
    divide: ['علي', 'قسمه', '÷', '/', 'divide'],
    greater: ['اكبر من', 'اعلي من', 'greater than', 'more than', '>', 'فوق'],
    less: ['اصغر من', 'اقل من', 'less than', '<', 'تحت'],
    desc: ['تنازلي', 'من الكبير', 'descending', 'desc', 'الاكبر الاول'],
    asc: ['تصاعدي', 'من الصغير', 'ascending', 'asc', 'الاصغر الاول']
  };

  /**
   * parseInstruction(text, headers) -> intent
   * intent: {op, lang, column, groupColumn, percent, n, direction, condition, value, raw}
   * column/groupColumn are header indexes or -1 when unspecified.
   */
  function parseInstruction(text, headers) {
    headers = headers || [];
    var lang = detectLang(text);
    var t = normalize(text);
    var intent = { op: 'unknown', lang: lang, column: -1, groupColumn: -1,
      percent: null, n: null, direction: 'desc', condition: null, value: null, raw: text };

    var num = firstNumber(text);

    // group-by: "لكل فرع" / "by branch" — column after the group marker
    var groupCol = -1;
    var markers = ['لكل', 'حسب', 'group by', 'per', 'by'];
    for (var i = 0; i < markers.length; i++) {
      var idx = t.indexOf(markers[i]);
      if (idx >= 0) {
        groupCol = findColumn(t.slice(idx + markers[i].length), headers);
        if (groupCol >= 0) break;
      }
    }
    var valueCol = findColumn(text, headers, groupCol >= 0 ? [groupCol] : []);

    if (has(text, KW.chart)) {
      intent.op = 'chart';
      intent.groupColumn = groupCol;
      intent.column = valueCol;
      intent.chartType = has(text, ['دائري', 'pie']) ? 'pie'
        : has(text, ['خطي', 'line']) ? 'line' : 'column';
      return intent;
    }
    if (has(text, KW.monthly) && (has(text, KW.growth) || has(text, KW.total) || has(text, KW.group))) {
      intent.op = 'monthly';
      intent.column = valueCol;
      return intent;
    }
    if (has(text, KW.tax) || has(text, KW.discount)) {
      intent.op = has(text, KW.tax) ? 'taxColumn' : 'discountColumn';
      intent.percent = num != null ? num : (intent.op === 'taxColumn' ? 14 : 10);
      intent.column = valueCol;
      return intent;
    }
    if (has(text, KW.dedupe)) { intent.op = 'dedupe'; return intent; }
    if (has(text, KW.clean)) { intent.op = 'clean'; return intent; }
    if (has(text, KW.top) && num != null && num <= 1000 && !has(text, KW.greater)) {
      intent.op = 'topN'; intent.n = Math.round(num); intent.column = valueCol;
      return intent;
    }
    if (has(text, KW.sort)) {
      intent.op = 'sort'; intent.column = valueCol >= 0 ? valueCol : groupCol;
      intent.direction = has(text, KW.asc) ? 'asc' : 'desc';
      return intent;
    }
    if (has(text, KW.filter) || has(text, KW.greater) || has(text, KW.less)) {
      intent.op = 'filter'; intent.column = valueCol; intent.value = num;
      intent.condition = has(text, KW.less) ? 'less' : 'greater';
      return intent;
    }
    if (groupCol >= 0 && (has(text, KW.total) || has(text, KW.group) || has(text, KW.average) || has(text, KW.count))) {
      intent.op = 'groupBy';
      intent.groupColumn = groupCol;
      intent.column = valueCol;
      intent.withAverage = has(text, KW.average);
      intent.withShare = true;
      return intent;
    }
    if (has(text, KW.addColumn) && (has(text, KW.multiply) || has(text, KW.divide))) {
      // "عمود السعر في الكمية" / "add column price times quantity"
      var first = findColumn(text, headers);
      var second = findColumn(text, headers, first >= 0 ? [first] : []);
      intent.op = 'calcColumn';
      intent.column = first; intent.secondColumn = second;
      intent.operator = has(text, KW.divide) && !has(text, ['ضرب', 'times', 'multiply']) ? '/' : '*';
      return intent;
    }
    if (has(text, KW.average)) { intent.op = 'summary'; intent.stat = 'average'; intent.column = valueCol; return intent; }
    if (has(text, KW.count)) { intent.op = 'summary'; intent.stat = 'count'; intent.column = valueCol; return intent; }
    if (has(text, KW.minmax)) { intent.op = 'summary'; intent.stat = 'minmax'; intent.column = valueCol; return intent; }
    if (has(text, KW.percent) && groupCol >= 0) {
      intent.op = 'groupBy'; intent.groupColumn = groupCol; intent.column = valueCol; intent.withShare = true;
      return intent;
    }
    if (has(text, KW.total) || has(text, KW.percent)) {
      intent.op = 'summary'; intent.stat = 'total'; intent.column = valueCol;
      return intent;
    }
    return intent;
  }

  function colLetter(idx) { // 0-based -> A, B, ... AA
    var s = '', n = idx + 1;
    while (n > 0) { var r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  function isNumericColumn(rows, col) {
    var seen = 0, numeric = 0;
    for (var i = 0; i < rows.length; i++) {
      var v = rows[i][col];
      if (v === '' || v == null) continue;
      seen++;
      if (typeof v === 'number' || !isNaN(parseFloat(String(v).replace(/,/g, '')))) numeric++;
    }
    return seen > 0 && numeric / seen >= 0.7;
  }

  function firstNumericColumn(headers, rows, exclude) {
    for (var i = 0; i < headers.length; i++) {
      if (exclude && exclude.indexOf(i) >= 0) continue;
      if (isNumericColumn(rows, i)) return i;
    }
    return -1;
  }

  function distinctValues(rows, col) {
    var seen = {}, out = [];
    rows.forEach(function (r) {
      var v = r[col];
      if (v === '' || v == null) return;
      var k = String(v);
      if (!seen[k]) { seen[k] = true; out.push(v); }
    });
    return out;
  }

  var api = { normalize: normalize, detectLang: detectLang, findColumn: findColumn,
    parseInstruction: parseInstruction, colLetter: colLetter,
    isNumericColumn: isNumericColumn, firstNumericColumn: firstNumericColumn,
    distinctValues: distinctValues };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  global.ExcelAICommands = api;
})(typeof window !== 'undefined' ? window : globalThis);
