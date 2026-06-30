#!/usr/bin/env node
// Template-preserving populate with xlsx-populate.
// Loads a delivery template, writes already-rounded VALUES into a data sheet so the
// template's pre-built charts stay consistent with the table, formats zeros as a dash,
// and saves to a NEW file (never overwrites the template).
//
//   npm install xlsx-populate
//   node template-populate.cjs <template.xlsx> <out.xlsx>

// --- shared helpers (reuse the SAME ones for table and chart-source values) ---------
const truncYen = (v) => {
  if (v == null || v === '') return 0;
  const n = Number(v);
  return Number.isFinite(n) ? Math.trunc(n) : 0; // 端数切り捨て; NaN/Infinity → 0
};
const ZERO_DASH = '#,##0;-#,##0;"-"'; // positive;negative;zero → zero shows "-"

// data1 (monthly): 1 row = 1 month, data starts at row 4. Adjust per template profile.
const DATA_SHEET = 'data1';
const FIRST_ROW = 4;

async function populate(templatePath, outPath, rows) {
  const XlsxPopulate = require('xlsx-populate');
  const wb = await XlsxPopulate.fromFileAsync(templatePath); // formatting + charts preserved
  const sheet = wb.sheet(DATA_SHEET);

  rows.forEach((cols, i) => {
    const r = FIRST_ROW + i;
    cols.forEach((raw, c) => {
      const cell = sheet.row(r).cell(c + 1);
      const isNumber = typeof raw === 'number';
      cell.value(isNumber ? truncYen(raw) : raw); // round once, in code → chart matches table
      if (isNumber) cell.style('numberFormat', ZERO_DASH);
    });
  });

  await wb.toFileAsync(outPath); // new file; template untouched
  return outPath;
}

// --- self-check (no template file needed): the rounding/format contract -------------
function demo() {
  const assert = require('assert');
  assert.strictEqual(truncYen(123.99), 123);     // 切り捨て, not round
  assert.strictEqual(truncYen(-1.5), -1);         // toward zero
  assert.strictEqual(truncYen(null), 0);          // missing → 0 sentinel
  assert.strictEqual(truncYen(''), 0);
  assert.strictEqual(truncYen(NaN), 0);           // non-finite → 0, not NaN
  assert.strictEqual(truncYen(Infinity), 0);
  // zero renders as dash only via the 3rd format section, value stays numeric (for charts)
  assert.strictEqual(ZERO_DASH.split(';').length, 3);
  assert.strictEqual(ZERO_DASH.split(';')[2], '"-"');
  console.log('ok');
}

if (require.main === module) {
  const [, , tpl, out] = process.argv;
  if (!tpl) { demo(); }
  else {
    populate(tpl, out || 'out.xlsx', [[ 'contract-001', 12345, 0, 67.9 ]])
      .then((p) => console.log('wrote', p))
      .catch((e) => { console.error(e); process.exit(1); });
  }
}

module.exports = { populate, truncYen, ZERO_DASH };
