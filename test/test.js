const assert = require('assert');
const path = require('path');
const XLSX = require('xlsx');
const { check } = require('../check');

const read = (f) => XLSX.readFile(path.join(__dirname, '..', 'examples', f), { cellFormula: true, sheetStubs: true, bookVBA: true });

const good = check(read('solar-payback.xlsx'), 'solar-payback.xlsx');
assert.strictEqual(good.verdict, 'fits', JSON.stringify(good));
assert.ok(good.formulas > 0);

const bad = check(read('not-a-fit.xlsx'), 'not-a-fit.xlsx');
assert.strictEqual(bad.verdict, 'not a fit', JSON.stringify(bad));
assert.ok(bad.stops.some((s) => /another file/.test(s)), 'flags the external link');
assert.ok(bad.stops.some((s) => /LAMBDA/.test(s)), 'flags LAMBDA');

// A macro-enabled name is refused even without parsed VBA.
const macro = check({ SheetNames: ['S'], Sheets: { S: { A1: { f: 'SUM(B1:B2)' } } } }, 'quote.xlsm');
assert.strictEqual(macro.verdict, 'not a fit');

console.log('ok: solar-payback fits, not-a-fit refused, .xlsm refused');
