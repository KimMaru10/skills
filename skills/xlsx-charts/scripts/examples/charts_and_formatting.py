#!/usr/bin/env python3
"""Author native Excel charts + conditional-formatting visuals with openpyxl.

Builds a workbook with sample data, adds a clustered column + line combo chart and a
pie chart, and applies data-bar / color-scale / icon-set conditional formatting. The
charts stay live and editable in Excel.

    pip install openpyxl
    python charts_and_formatting.py [out.xlsx]      # write a real file
    python charts_and_formatting.py                 # run the self-check
"""
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, IconSetRule

ROWS = [("Jan", 100, 90, 10), ("Feb", 120, 110, 10), ("Mar", 95, 115, -20), ("Apr", 140, 120, 20)]


def build(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "data"
    ws.append(["Month", "Sales", "Target", "Var"])
    for r in ROWS:
        ws.append(r)
    last = ws.max_row

    # Combo: clustered columns (Sales) + line (Target) on a secondary axis.
    bar = BarChart()
    bar.type = "col"
    bar.grouping = "clustered"
    bar.add_data(Reference(ws, min_col=2, min_row=1, max_row=last), titles_from_data=True)
    bar.set_categories(Reference(ws, min_col=1, min_row=2, max_row=last))
    bar.title = "Sales vs Target"
    bar.series[0].graphicalProperties.solidFill = "4472C4"
    bar.y_axis.axId = 100  # primary axis — keep distinct from the secondary axis below

    line = LineChart()
    line.add_data(Reference(ws, min_col=3, min_row=1, max_row=last), titles_from_data=True)
    line.y_axis.axId = 200
    line.y_axis.crosses = "max"
    bar += line
    ws.add_chart(bar, "E2")

    # Pie with % data labels.
    pie = PieChart()
    pie.add_data(Reference(ws, min_col=2, min_row=1, max_row=last), titles_from_data=True)
    pie.set_categories(Reference(ws, min_col=1, min_row=2, max_row=last))
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    pie.title = "Sales share"
    ws.add_chart(pie, "E20")

    # Conditional-formatting visuals on the Sales column.
    rng = f"B2:B{last}"
    ws.conditional_formatting.add(rng, ColorScaleRule(
        start_type="min", start_color="F8696B",
        mid_type="percentile", mid_value=50, mid_color="FFEB84",
        end_type="max", end_color="63BE7B"))
    ws.conditional_formatting.add(f"C2:C{last}",
        DataBarRule(start_type="min", end_type="max", color="638EC6"))
    ws.conditional_formatting.add(f"D2:D{last}",
        IconSetRule(icon_style="3TrafficLights1", type="percent", values=[0, 33, 67], showValue=True))

    wb.save(path)
    return path


def demo():
    """Self-check: build to a temp file, reopen, assert charts + CF survived the round-trip."""
    import os, tempfile
    from openpyxl import load_workbook

    path = os.path.join(tempfile.mkdtemp(), "demo.xlsx")
    build(path)
    wb = load_workbook(path)
    ws = wb["data"]
    # ws._charts is openpyxl's internal list — no public API for chart count; may shift across versions.
    assert len(ws._charts) == 2, f"expected 2 charts, got {len(ws._charts)}"
    # NOTE: round-trip can't verify the secondary axis split — confirm the combo visually in Excel.
    # conditional_formatting is iterable over the ranges that have rules
    cf_ranges = list(ws.conditional_formatting)
    assert len(cf_ranges) >= 3, f"expected >=3 CF ranges, got {len(cf_ranges)}"
    os.remove(path)
    print("ok")


if __name__ == "__main__":
    import sys
    if len(sys.argv) > 1:
        print("wrote", build(sys.argv[1]))
    else:
        demo()
