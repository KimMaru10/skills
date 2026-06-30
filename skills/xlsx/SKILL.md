---
name: xlsx
description: "Use this skill whenever an .xlsx/.xlsm file is the primary input or output — especially editing or producing an EXISTING delivery template that already contains charts, merged cells, and styling that must survive untouched. Trigger when the user references a spreadsheet by name/path and wants data written into it, a report generated from a template, formatting/number formats fixed, or chart sheets shown/hidden. The deliverable is a spreadsheet file. Default engine is xlsx-populate (JS), which preserves the original workbook byte-for-byte; openpyxl is avoided for template work because it silently drops embedded charts and drawings. Do NOT trigger when the deliverable is a Word doc, a standalone script, a DB pipeline, or Google Sheets API."
license: MIT (see repo LICENSE). Methodology credits in README.
---

# XLSX — template-preserving edit & report generation (xlsx-populate first)

## Overview

Create, edit, and fix `.xlsx`/`.xlsm` files. The default workflow loads an existing
**delivery template**, writes data into its data sheets, and lets the template's
**pre-built charts and formatting render automatically** — without rebuilding anything.

The hard part of real client work is not authoring a workbook from scratch; it is
**not destroying** the one the client already designed. So the engine choice matters:

| Engine | Use for | Template charts/drawings on save |
|--------|---------|----------------------------------|
| **xlsx-populate (JS)** ← default | edit existing templates, write report data, fix formats | **preserved** (edits in place) |
| openpyxl (Python) | create-from-scratch only, no embedded charts to keep | **dropped/mangled** — do NOT use on templates |
| pandas | bulk read / analysis only | n/a (read) |

> Rule of thumb: if a chart, a merged cell, or a styled header already exists in the
> file, reach for **xlsx-populate**. openpyxl load→save is a known way to lose them.

## When to use / not

Use when: editing an existing `.xlsx` template, writing API/report data into data
sheets, fixing number formats (e.g. zeros → `-`), showing/hiding chart sheets,
splitting output into multiple files, adding formulas or styles to an existing file.

Don't use when: you only need to *read* values (use `xlsx`/SheetJS or pandas — faster),
or the deliverable is a Word/PDF/HTML doc or a Google Sheets API job.

## Quick start (xlsx-populate)

```bash
npm install xlsx-populate
```

```javascript
const XlsxPopulate = require('xlsx-populate');

// Load template — ALL original formatting, charts, merged cells are preserved.
const wb = await XlsxPopulate.fromFileAsync('templates/report_v1.xlsx');
const data = wb.sheet('data1');

data.cell('A4').value('contract-001');
data.cell('B4').value(12345);

// Never overwrite the source template — write a new file.
await wb.toFileAsync(`${stamp}_概要.xlsx`);
```

## CRITICAL decision — formulas vs pre-computed values

This is the one judgment that breaks deliverables when wrong. The common advice
"always use formulas, never hardcode" is **correct only for standalone models**.

- **New / standalone model** → use Excel formulas (`=SUM(...)`, `=(C5-B5)/B5`). Keeps it
  recalculable. Run a recalc/validate pass afterward (see Verification).
- **Delivery template whose charts must match an on-screen table** → write
  **pre-computed, already-rounded VALUES**, not formulas. The chart in the template
  reads straight from the data sheet, so writing the rounded value makes table and
  chart agree automatically. If you instead let Excel recompute, or round the table
  but feed the chart raw values, **table and chart diverge** — a real, recurring
  client-facing bug. Round once, in code, with a shared helper, and write that.

> Put the rounding in ONE shared helper and run every number through it before
> writing. Reusing the same helper for the table values and the chart-source values
> is what keeps them identical. (Rounding the table but feeding the chart raw values
> is a real, recurring defect class — round once, feed both from the same value.)

## Number formatting

Match the existing template's conventions first; they always override defaults.
Common rules:

- **Zeros shown as a dash**: number format `#,##0;-#,##0;"-"` (3rd section = zero).
  Use the dash glyph the template uses (`-` vs full-width `－`).
- **Currency**: `#,##0` and state units in the header (`Revenue (¥)`), negatives in
  parentheses `#,##0;(#,##0)`.
- **Percent**: one decimal `0.0%`. **Years**: text, not `2,024`.

```javascript
sheet.cell('B4').style('numberFormat', '#,##0;-#,##0;"-"');
```

## Template preservation rules

- Load → write only the cells you own → save to a NEW file. Never re-save over the source.
- Study and exactly match existing fonts, fills, column widths, and number formats.
  Existing template conventions override every guideline here.
- Write data into the documented data sheet/row offset (templates often start data a
  few rows down; e.g. row 4). Don't shift rows the charts depend on.
- For non-applicable / missing fields, write the template's sentinel (often `0` or `-`),
  not a blank — blanks can break chart series or downstream parsing.

## Charts

- Template charts are **fed by data-sheet ranges**. You don't author them in code; you
  write the ranges and they update. Keep the range shape (rows/cols) intact.
- **Show/hide chart sheets** by category instead of deleting them:
  ```javascript
  wb.sheet('chart_usage').hidden(true);   // true | false | 'very'
  ```
- Do NOT round the table and leave the chart on raw values — see the CRITICAL section.

## Multi-file / conditional output

Some business rules require splitting one logical report into several files (e.g. a
mid-period contract-type change → an old-format file and a new-format file, with the
shared totals placed only in the new file and `-` in the old, plus a note file
explaining the split). Drive this from the data, name files deterministically
(`{YYYYMMDD}_{screen}.xlsx`), and emit any companion note as a sibling `.txt`.

## Verification (mandatory before delivery)

1. **Zero formula errors**: open the output and confirm no `#REF! #DIV/0! #VALUE!
   #N/A #NAME?`. If the file uses formulas, recalculate with LibreOffice and scan —
   `anthropics/skills` ships a `scripts/recalc.py` that recalcs all sheets and returns
   JSON of error locations; reuse it as the verify step.
2. **Charts render**: reopen the saved file and confirm every template chart still
   exists and points at populated ranges (this is the openpyxl-regression check).
3. **Table == chart**: spot-check that a rounded table value equals its charted value.
4. **Sentinels**: non-applicable fields carry the template's `0`/`-`, not blanks.

## Client / template profiles (the generic part stays generic)

Everything above is **client-agnostic** and applies to any spreadsheet. The parts that
differ per client — template file path, which data sheet to write, the row offset,
column↔field mapping, rounding policy, sentinels — live in their own profile file under
`references/`, so the core skill never hard-codes one client's layout.

- Copy `references/_TEMPLATE-profile.md` to `references/<client>-profile.md` and fill it
  in when onboarding a new template.
- Load the matching profile when the task names a client/template; otherwise apply the
  generic defaults here and ask for the template's data-sheet/row offset.

No profiles ship with this skill — copy `references/_TEMPLATE-profile.md` and fill it in
for each template you onboard.

## Code style

- Minimal, concise JS. No verbose comments or stray prints.
- Comment the *spreadsheet* (cell notes) for non-obvious assumptions and data sources,
  not the script.
- One shared rounding/format helper, reused everywhere a number is written.
