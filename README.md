# excel-calculator-check

Can this Excel workbook run as a plain web calculator? This small check reads an `.xlsx` (or `.xlsm`, `.xls`, `.ods`)
with [SheetJS](https://sheetjs.com), lists every function its formulas use, and flags what a static HTML/JavaScript
version can't carry over: VBA macros, links to other files or URLs, functions that need live data, volatile functions,
newer dynamic-array functions and size. It runs locally. Nothing is uploaded anywhere.

It answers the question you have before you rebuild a quote, ROI or loan calculator for a website: is this a
weekend of formulas, or is it an application?

## Use it

```sh
npx excel-calculator-check path/to/calculator.xlsx          # human-readable
npx excel-calculator-check path/to/calculator.xlsx --json   # for scripts
```

Or from a clone:

```sh
git clone https://github.com/mlaass/excel-calculator-check
cd excel-calculator-check
npm install
node cli.js path/to/calculator.xlsx          # human-readable
node cli.js path/to/calculator.xlsx --json   # for scripts
```

Exit code: `0` fits, `1` needs a look, `2` not a fit (or the file couldn't be read), so you can run it over a folder in CI.

In the browser, load SheetJS and `check.js`, then:

```js
const wb = XLSX.read(arrayBuffer, { type: 'array', cellFormula: true, bookVBA: true });
const result = excelCalculatorCheck.check(wb, file.name);
// { verdict: 'fits' | 'needs a look' | 'not a fit', sheets, formulaSheets, formulas, functions, stops, warnings }
```

## Sample output

The two workbooks in `examples/`:

```
examples/not-a-fit.xlsx: not a fit
  1 sheet(s), 1 with formulas, 5 formula cells
  functions: LAMBDA (1), PMT (1), TODAY (1), XLOOKUP (1)
  not a fit: 1 formula(s) point to another file or a web address. A web calculator has to be self-contained.
  not a fit: Functions that need live data, Python, pivots or lambdas: LAMBDA.
  look at:   Volatile functions: TODAY. Tests must fix their values.
  look at:   Newer Excel functions: XLOOKUP. Check the web version by hand.
examples/solar-payback.xlsx: fits
  1 sheet(s), 1 with formulas, 56 formula cells
  functions: COUNTIF (2), IF (1)
```

## The rules

**Not a fit** (any one of these):
- VBA macros, or a macro-enabled file type (`.xlsm`, `.xlsb`). Macros don't run in a web page.
- A formula that points to another workbook (`[1]Sheet!A1`, `other.xlsx`) or a URL.
- `LAMBDA`, `MAP`, `REDUCE`, `SCAN`, `MAKEARRAY`, `BYROW`, `BYCOL`, `WEBSERVICE`, `FILTERXML`, `STOCKHISTORY`, `GETPIVOTDATA`,
  `RTD`, the `CUBE*` functions, `PY`, `IMAGE`.
- More than 5 sheets with formulas.
- No formulas at all (usually a values-only copy).

**Needs a look:**
- 4 or 5 sheets with formulas, or more than 3,000 formula cells.
- Volatile functions (`NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `RANDARRAY`, `OFFSET`, `INDIRECT`, `CELL`, `INFO`): they work, but a test
  has to pin their values.
- Newer functions (`XLOOKUP`, `FILTER`, `LET`, `TEXTSPLIT`, …): doable, check by hand.
- Any function not on the standard list in `check.js`.

**Fits:** everything else. The standard list (160 functions) covers the maths, financial (`PMT`, `NPV`, `IRR`, `RATE`, …),
lookup, date, text and conditional functions that calculators use. The limits (3 and 5 sheets, 3,000 cells) are options:
`check(wb, name, { maxSheets, hardMaxSheets, bigFormulaCount })`.

"Fits" means the formulas can be reproduced in JavaScript, not that a converted version is correct. Test it: recalculate the
original workbook (for example with headless LibreOffice) on boundary values and a few hundred random inputs, and compare every
result with the web version.

## Licence and credits

MIT, see `LICENSE`. Uses SheetJS Community Edition (Apache-2.0). Made by Top Focus LLC; code and text written with AI help
and tested on the example workbooks.

The same check runs in the browser at [sheetproof.netlify.app/check.html](https://sheetproof.netlify.app/check.html?utm_source=github-own&utm_medium=content&utm_campaign=027-sheetproof-excel-calculator).
We use it for [Sheetproof](https://sheetproof.netlify.app/?utm_source=github-own&utm_medium=content&utm_campaign=027-sheetproof-excel-calculator),
which converts Excel calculators into web calculators by hand, with a test report against the spreadsheet.
