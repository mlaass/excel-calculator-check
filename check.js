/* excel-calculator-check: can this Excel workbook run as a plain web calculator?
   Takes a workbook parsed by SheetJS (XLSX.read with cellFormula: true, bookVBA: true) and returns a verdict
   plus the reasons. No network, no file writes: it only looks at the parsed formulas.
   Works in the browser (window.excelCalculatorCheck) and in node (require('./check')). MIT licence. */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.excelCalculatorCheck = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  // Functions a hand-written or generated JavaScript version can reproduce exactly.
  var OK = ('ABS ACOS ACOSH AND ASIN ASINH ATAN ATAN2 ATANH AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS CEILING CEILING.MATH CHAR CHOOSE CLEAN CODE ' +
    'COLUMN COLUMNS CONCAT CONCATENATE COS COSH COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS CUMIPMT CUMPRINC DATE DATEDIF DATEVALUE DAY DAYS DB DDB DEGREES ' +
    'EDATE EFFECT EOMONTH EVEN EXACT EXP FACT FIND FIXED FLOOR FLOOR.MATH FV HLOOKUP HOUR IF IFERROR IFNA IFS INDEX INT IPMT IRR ISBLANK ISERROR ' +
    'ISEVEN ISLOGICAL ISNA ISNUMBER ISODD ISTEXT LARGE LEFT LEN LN LOG LOG10 LOOKUP LOWER MATCH MAX MAXA MAXIFS MEDIAN MID MIN MINA MINIFS MINUTE MOD ' +
    'MONTH MROUND N NETWORKDAYS NOMINAL NOT NPER NPV ODD OR PI PMT POWER PPMT PRODUCT PROPER PV RADIANS RANK RANK.EQ RATE REPLACE REPT RIGHT ROUND ' +
    'ROUNDDOWN ROUNDUP ROW ROWS SEARCH SECOND SIGN SIN SINH SLN SMALL SQRT STDEV STDEV.P STDEV.S SUBSTITUTE SUM SUMIF SUMIFS SUMPRODUCT SUMSQ SWITCH ' +
    'SYD T TAN TANH TEXT TIME TRIM TRUE FALSE TRUNC UPPER VALUE VAR VAR.P VAR.S VLOOKUP WEEKDAY WEEKNUM WORKDAY XIRR XNPV XOR YEAR YEARFRAC').split(' ');
  // Dynamic-array and newer functions: doable, but worth checking by hand.
  var NEWER = 'XLOOKUP XMATCH FILTER SORT SORTBY UNIQUE SEQUENCE LET TEXTJOIN TEXTSPLIT CHOOSECOLS CHOOSEROWS VSTACK HSTACK TAKE DROP TOCOL TOROW'.split(' ');
  // Volatile: the result changes on every recalculation, so tests have to pin them.
  var VOLATILE = 'NOW TODAY RAND RANDBETWEEN RANDARRAY OFFSET INDIRECT CELL INFO'.split(' ');
  // Need live data, Python, pivots or user-defined lambdas: no plain static calculator.
  var STOP = 'LAMBDA MAP REDUCE SCAN MAKEARRAY BYROW BYCOL WEBSERVICE FILTERXML STOCKHISTORY GETPIVOTDATA RTD CUBEVALUE CUBEMEMBER CUBESET PY IMAGE'.split(' ');

  function has(list, x) { return list.indexOf(x) >= 0; }

  function check(wb, fileName, opts) {
    opts = opts || {};
    var maxSheets = opts.maxSheets || 3, hardMaxSheets = opts.hardMaxSheets || 5, bigFormulaCount = opts.bigFormulaCount || 3000;
    var fn = {}, formulas = 0, formulaSheets = 0, external = 0;
    wb.SheetNames.forEach(function (sn) {
      var ws = wb.Sheets[sn], count = 0;
      Object.keys(ws).forEach(function (addr) {
        if (addr[0] === '!') return;
        var f = ws[addr] && ws[addr].f; if (!f) return;
        count++; formulas++;
        if (/\[\d+\]|\.xls[xmb]?\b|https?:\/\//i.test(f)) external++;
        var m, re = /([A-Z][A-Z0-9.]*)\s*\(/gi;
        while ((m = re.exec(f))) { var u = m[1].toUpperCase().replace(/^_XLFN\.|^_XLWS\./, ''); fn[u] = (fn[u] || 0) + 1; }
      });
      if (count) formulaSheets++;
    });
    var names = Object.keys(fn).sort(), unknown = [], volatile = [], newer = [], stopFns = [];
    names.forEach(function (n) {
      if (has(STOP, n)) stopFns.push(n); else if (has(VOLATILE, n)) volatile.push(n);
      else if (has(NEWER, n)) newer.push(n); else if (!has(OK, n)) unknown.push(n);
    });
    var stops = [], warnings = [];
    if (wb.vbaraw || /\.xls[mb]$/i.test(fileName || '')) stops.push('Contains VBA macros (or is a macro-enabled format). Macros do not run in a web page.');
    if (external) stops.push(external + ' formula(s) point to another file or a web address. A web calculator has to be self-contained.');
    if (stopFns.length) stops.push('Functions that need live data, Python, pivots or lambdas: ' + stopFns.join(', ') + '.');
    if (formulaSheets > hardMaxSheets) stops.push(formulaSheets + ' sheets contain formulas. That is an application, not a calculator.');
    if (!formulas) stops.push('No formulas found. Is this the calculator, or a copy saved with values only?');
    if (formulaSheets > maxSheets && formulaSheets <= hardMaxSheets) warnings.push(formulaSheets + ' sheets contain formulas (more than ' + maxSheets + ').');
    if (formulas > bigFormulaCount) warnings.push(formulas + ' formula cells: large.');
    if (volatile.length) warnings.push('Volatile functions: ' + volatile.join(', ') + '. Tests must fix their values.');
    if (newer.length) warnings.push('Newer Excel functions: ' + newer.join(', ') + '. Check the web version by hand.');
    if (unknown.length) warnings.push('Functions not on the standard list: ' + unknown.join(', ') + '.');
    return {
      verdict: stops.length ? 'not a fit' : warnings.length ? 'needs a look' : 'fits',
      sheets: wb.SheetNames.length, formulaSheets: formulaSheets, formulas: formulas,
      functions: fn, stops: stops, warnings: warnings
    };
  }

  return { check: check, lists: { ok: OK, newer: NEWER, volatile: VOLATILE, stop: STOP } };
});
