# <Client/Template> profile

Copy this file to `references/<client>-profile.md` and fill in. Keep client-specific
facts here so the core `SKILL.md` stays generic. Delete sections that don't apply.

## Template & data sheets

- Template file: `<path/to/template.xlsx>` (does it already contain charts? yes/no)
- Sheet(s) to write, with **row/column offset** where data starts:
  - `<sheet name>` — 1 row = `<unit>`, `<N>` columns, data starts at **row `<R>`**.
- Output file name pattern: `<e.g. {YYYYMMDD}_{screen}.xlsx>`

## Column ↔ field mapping

- Source of truth for the mapping: `<doc / ticket / file>`
- Notable groups / wide areas (far-right columns often hold period data): `<...>`

## Value rules

- Values vs formulas: `<write pre-rounded values | use formulas>` and **why**.
- Rounding policy + shared helper: `<truncate / round half-up, to how many decimals>`.
- Sentinel for missing / non-applicable fields: `<0 | "-" | blank>`.
- Zeros display: `<number format, e.g. #,##0;-#,##0;"-">`.

## Charts

- Are charts embedded in the template (auto-fed by ranges)? `<yes/no>`
- Show/hide rules per category/selection: `<...>`

## Conditional / multi-file output

- Any rule that splits one report into multiple files, and the companion notes: `<...>`

## Gotchas / triage

- Known data-origin vs code-bug pitfalls, API limits, edge cases: `<...>`
