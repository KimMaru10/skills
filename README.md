# skills

My personal Agent Skills, managed like [`anthropics/skills`](https://github.com/anthropics/skills):
one directory per skill under `skills/<name>/`, each with a `SKILL.md` plus any
`scripts/` and `references/` it needs.

## Layout

```
skills/
└── <name>/
    ├── SKILL.md          # the skill: when to trigger + how to do it
    ├── scripts/          # runnable helpers/examples (optional)
    └── references/       # deep-dive docs, per-client profiles (optional)
```

## Skills

| Skill | What it does |
|-------|--------------|
| [`xlsx`](skills/xlsx/SKILL.md) | Edit/produce `.xlsx` while **preserving existing templates and charts** (xlsx-populate / JS first). Generic core + pluggable per-client profiles in `references/`. |
| [`xlsx-charts`](skills/xlsx-charts/SKILL.md) | Author **native, editable Excel charts** (column/line/pie/scatter/area/radar/bubble/combo) and **conditional-formatting visuals** (data bars, color scales, icon sets) + image embedding, with openpyxl (Python). Fills the chart/visual gap that data-and-formula skills leave out. |

## xlsx — notes

General-purpose, **not** tied to one client. The core methodology (template
preservation, formulas-vs-pre-computed-values, number formats, chart consistency,
verification) is client-agnostic; client-specific template layouts live as profile
files under `skills/xlsx/references/` (copy `_TEMPLATE-profile.md` to add one).

### Credits / influences

- [`anthropics/skills`](https://github.com/anthropics/skills) `xlsx` — number-format
  conventions, "zero formula errors" discipline, `recalc.py`/validate verification step.
- [`zgldh/xlsx-populate-skill`](https://github.com/zgldh/xlsx-populate-skill) (MIT) —
  the xlsx-populate template-preserving approach.

This repo's own content is MIT (see [LICENSE](LICENSE)).
