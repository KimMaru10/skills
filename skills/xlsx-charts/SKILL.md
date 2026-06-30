---
name: xlsx-charts
description: "Use this skill to add native, editable charts and visual formatting to .xlsx files with openpyxl (Python): bar/column, line, pie/doughnut, scatter, area, radar, bubble, and combo charts with secondary axes; plus conditional-formatting visuals (data bars, color scales, icon sets) and embedded images. Trigger when the user wants a chart or graph IN a spreadsheet, wants a table turned into a visual, or wants heatmap/data-bar/icon highlighting. The charts stay live and editable in Excel (not flattened images). Do NOT use for arbitrary shapes/SmartArt/text boxes (openpyxl cannot author these), for rendering a chart to PNG (use matplotlib), or when the deliverable is a Word/PDF/HTML doc."
license: MIT (see repo LICENSE).
---

# XLSX charts & visual formatting (openpyxl)

## Overview

Author **native Excel charts** and **visual conditional formatting** with openpyxl. The
output stays *live and editable* in Excel — a real chart object bound to cell ranges, so
when the data changes the chart updates. This is different from dumping a matplotlib PNG
into a cell (use that only when you explicitly want a static picture).

Scope = the things openpyxl does well and that plain data/formula work leaves out:

- **Charts**: column/bar, line, pie/doughnut, scatter, area, radar, bubble, **combo**
  (e.g. columns + a line on a secondary axis), with titles, axis labels, legend, series
  colors, and data labels.
- **Conditional-formatting visuals**: data bars, color scales (heatmaps), icon sets, and
  rule-driven fills.
- **Images**: embed a PNG/JPEG and anchor it to a cell.

### Out of scope (be honest)

- **Shapes / SmartArt / text boxes / WordArt** — openpyxl can't author these. If truly
  required, edit the raw OOXML (`xl/drawings/*.xml`) by hand and validate against the
  DrawingML schema; that's a separate, heavier task.
- **Sparklines** — not supported by openpyxl's writer. Emulate with a tiny in-cell
  data-bar conditional format, or note the limitation.
- **PNG rendering of a chart** — use matplotlib/plotly, then embed the image (below).

## Charts — the openpyxl model

Every chart follows the same three moves: build a chart object, hand it a `Reference`
range for the values, hand it a `Reference` for the category labels, then add it to the
sheet at an anchor cell.

```python
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference, Series

wb = Workbook(); ws = wb.active
ws.append(["Month", "Sales", "Target"])
for r in [("Jan", 100, 90), ("Feb", 120, 110), ("Mar", 95, 115)]:
    ws.append(r)

data = Reference(ws, min_col=2, max_col=3, min_row=1, max_row=4)  # includes header row
cats = Reference(ws, min_col=1, min_row=2, max_row=4)             # labels, no header

chart = BarChart()
chart.type = "col"          # "col" = vertical, "bar" = horizontal
chart.grouping = "clustered"  # or "stacked" / "percentStacked"
chart.add_data(data, titles_from_data=True)   # first row of `data` becomes series names
chart.set_categories(cats)
chart.title = "Sales vs Target"
chart.x_axis.title = "Month"; chart.y_axis.title = "¥"
ws.add_chart(chart, "E2")   # anchor top-left at E2
wb.save("out.xlsx")
```

Key rules:

- `Reference` indices are **1-based** and inclusive. Include the header row in `data` and
  set `titles_from_data=True` so series get names; do **not** include the header in `cats`.
- Anchor with a cell string (`"E2"`); the chart floats over the grid from there.
- `chart.width` / `chart.height` are in **centimeters**.

### Chart types (import from `openpyxl.chart`)

| Need | Class | Notes |
|------|-------|-------|
| Column / bar | `BarChart` | `.type = "col"｜"bar"`, `.grouping = "clustered"｜"stacked"｜"percentStacked"` |
| Line | `LineChart` | `.smooth` per series; trend over time |
| Pie / doughnut | `PieChart` / `DoughnutChart` | one series; add `DataLabelList` for % |
| Scatter | `ScatterChart` | build `Series(yvals, xvals)`; X is numeric, not categories |
| Area | `AreaChart` | `.grouping = "stacked"` for cumulative |
| Radar | `RadarChart` | `.type = "filled"｜"marker"` |
| Bubble | `BubbleChart` | `Series` + `bubble_size` reference |
| Combo (2 plots / 2 axes) | build two charts, then `bar += line` | see below |

### Combo chart with a secondary axis

```python
from openpyxl.chart import BarChart, LineChart, Reference
bar = BarChart()
bar.add_data(Reference(ws, min_col=2, min_row=1, max_row=4), titles_from_data=True)
bar.set_categories(Reference(ws, min_col=1, min_row=2, max_row=4))
bar.y_axis.axId = 100                  # primary axis id, distinct from the secondary below

line = LineChart()
line.add_data(Reference(ws, min_col=3, min_row=1, max_row=4), titles_from_data=True)
line.y_axis.axId = 200                 # distinct secondary axis id
line.y_axis.title = "Rate"
line.y_axis.crosses = "max"            # draw secondary axis on the right
bar += line                            # overlay onto one plot area
ws.add_chart(bar, "E2")
```

### Styling

```python
from openpyxl.chart.label import DataLabelList

chart.legend.position = "b"            # t｜b｜l｜r｜tr ; or chart.legend = None
chart.dataLabels = DataLabelList(); chart.dataLabels.showVal = True
chart.series[0].graphicalProperties.solidFill = "4472C4"  # series fill (hex, no '#')
chart.series[0].graphicalProperties.line.noFill = True
```

## Conditional-formatting visuals

These render in-cell, no chart object needed. Add a rule to a range.

```python
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, IconSetRule, CellIsRule
from openpyxl.styles import PatternFill

# Heatmap (3-color scale)
ws.conditional_formatting.add("B2:B100", ColorScaleRule(
    start_type="min", start_color="F8696B",
    mid_type="percentile", mid_value=50, mid_color="FFEB84",
    end_type="max", end_color="63BE7B"))

# Data bars (in-cell magnitude)
ws.conditional_formatting.add("C2:C100",
    DataBarRule(start_type="min", end_type="max", color="638EC6"))

# Icon set (arrows / traffic lights)
ws.conditional_formatting.add("D2:D100",
    IconSetRule(icon_style="3TrafficLights1", type="percent",
                values=[0, 33, 67], showValue=True))

# Rule-driven fill (highlight negatives)
ws.conditional_formatting.add("E2:E100", CellIsRule(
    operator="lessThan", formula=["0"],
    fill=PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")))
```

## Embedding an image

```python
from openpyxl.drawing.image import Image
img = Image("logo.png"); img.anchor = "A1"
ws.add_image(img)
```

(Requires Pillow installed for non-PNG handling.)

## Verification (before delivery)

1. **Charts point at real ranges**: confirm each `Reference` covers populated cells; a
   range over blanks/`#REF!` yields an empty or broken chart.
2. **Recalc first if the charted cells hold formulas**: openpyxl writes formula strings
   but does not compute them, so a chart bound to formula cells may show stale/zero values
   until Excel/LibreOffice recalculates. Recalculate, then the chart reflects real numbers.
3. **Reopen and check**: load the saved file and assert charts/conditional formats exist
   (`ws._charts`, `ws.conditional_formatting`) — see `scripts/examples/charts_and_formatting.py`.
4. **Don't drop existing charts**: openpyxl `load_workbook` → save can lose charts/drawings
   it doesn't fully model. If you must add a chart to an *existing template that already
   has charts*, prefer editing the data and keeping the template engine (e.g. the sibling
   `xlsx` skill / xlsx-populate); use this skill for charts you author from scratch.

## Gotchas

- `Reference` is 1-based and inclusive; off-by-one here is the #1 chart bug.
- Series fill colors are bare hex (`"4472C4"`), no leading `#`.
- `Workbook()` ships one default sheet — rename or remove it instead of leaving "Sheet".
- Pie/Radar take a single series; passing multi-column data silently looks wrong.
- Scatter needs numeric X via `Series(yvals, xvals)`, not `set_categories`.

## Code style

Minimal, concise Python. No verbose comments or stray prints. One helper per repeated
chart pattern; don't re-type the Reference dance five times.
