#!/usr/bin/env node
/* Usage: node cli.js <workbook.xlsx> [more files…] [--json]
   Exit code: 0 = every file fits, 1 = at least one needs a look, 2 = at least one is not a fit (or unreadable). */
const XLSX = require('xlsx');
const path = require('path');
const { check } = require('./check');

const args = process.argv.slice(2);
const json = args.includes('--json');
const files = args.filter((a) => a !== '--json');
if (!files.length) {
  console.error('usage: excel-calculator-check <workbook.xlsx> [more files] [--json]');
  process.exit(2);
}

let worst = 0;
const results = [];
for (const file of files) {
  let r;
  try {
    const wb = XLSX.readFile(file, { cellFormula: true, sheetStubs: true, bookVBA: true, cellStyles: false });
    r = check(wb, path.basename(file));
  } catch (e) {
    r = { verdict: 'unreadable', error: String(e.message || e) };
  }
  worst = Math.max(worst, r.verdict === 'fits' ? 0 : r.verdict === 'needs a look' ? 1 : 2);
  results.push({ file, ...r });
}

if (json) {
  console.log(JSON.stringify(files.length === 1 ? results[0] : results, null, 2));
} else {
  for (const r of results) {
    console.log(`${r.file}: ${r.verdict}`);
    if (r.error) { console.log(`  ${r.error}`); continue; }
    console.log(`  ${r.sheets} sheet(s), ${r.formulaSheets} with formulas, ${r.formulas} formula cells`);
    const fns = Object.keys(r.functions).sort().map((n) => `${n} (${r.functions[n]})`).join(', ');
    console.log(`  functions: ${fns || 'none'}`);
    for (const s of r.stops) console.log(`  not a fit: ${s}`);
    for (const w of r.warnings) console.log(`  look at:   ${w}`);
  }
}
process.exit(worst);
