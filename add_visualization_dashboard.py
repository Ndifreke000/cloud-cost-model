#!/usr/bin/env python3
"""Add the dashboard sheet, with a key figures table and four charts, to both workbooks."""

from pathlib import Path

from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Font

from add_enhanced_samples import SAMPLE_NAME
from create_enhanced_hybrid_model import (
    ANALYSIS_SHEET, BENEFIT_ROWS, BENEFIT_SHEET, BENEFITS, BLUE, BOLD, COST_SHEET,
    GRAND_TOTAL_ROW, METRIC_ROWS, METRIC_VIEWS, NAIRA, SECTION_TOTAL_ROWS,
    TEMPLATE_NAME, YEARS, fit_to_page, set_widths)

DASHBOARD = "Dashboard & Charts"
AXIS_MILLIONS = '#,##0,,"m"'
SHOWN_METRICS = ["Legacy cost over five years", "Digital cost over five years, with setup",
                 "Net gain", "Setup cost (what was invested)", "ROI (net gain / setup cost)",
                 "Cost reduction (cost saved / legacy cost)", "Payback time"]


def _table(ws, title, title_row, headers, rows):
    """Write a chart's title and data. Return the header row and the last row."""
    ws[f"A{title_row}"] = title
    ws[f"A{title_row}"].font = Font(bold=True, size=12)
    top = title_row + 2
    for r, values in enumerate([headers] + rows, start=top):
        for col, value in zip("ABC", values):
            ws[f"{col}{r}"] = value
            if r == top:
                ws[f"{col}{r}"].font = BOLD
            elif col != "A":
                ws[f"{col}{r}"].number_format = NAIRA
    return top, top + len(rows)


def _place(ws, chart, title, top, last, anchor, columns=1):
    chart.title = title
    chart.title.overlay = False  # keep the title above the plot, not on it
    chart.add_data(Reference(ws, min_col=2, max_col=1 + columns, min_row=top, max_row=last),
                   titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=top + 1, max_row=last))
    chart.height, chart.width = 9, 17
    if not isinstance(chart, PieChart):
        # openpyxl 3.1 hides both axes unless told not to.
        chart.x_axis.delete = chart.y_axis.delete = False
        chart.y_axis.title = "Naira, millions"
        chart.y_axis.number_format = AXIS_MILLIONS
        chart.y_axis.numFmt.sourceLinked = False
        if columns == 1:
            chart.legend = None
        else:
            chart.legend.position = "b"
    ws.add_chart(chart, anchor)


def add_dashboard(path):
    wb = load_workbook(path)
    if DASHBOARD in wb.sheetnames:  # replace it, so the script can run twice
        del wb[DASHBOARD]
    ws = wb.create_sheet(DASHBOARD, 0)

    ws["A1"] = "COST-BENEFIT ANALYSIS DASHBOARD"
    ws["A1"].font, ws["A1"].fill = Font(bold=True, size=16, color="FFFFFF"), BLUE
    ws["A1"].alignment = Alignment(vertical="center")
    ws.merge_cells("A1:X1")
    ws.row_dimensions[1].height = 30

    ws["A3"] = "KEY FIGURES OVER FIVE YEARS"
    ws["A3"].font = Font(bold=True, size=14)
    analysis = wb[ANALYSIS_SHEET]
    for col, title in zip("ABCD", ["Measure"] + METRIC_VIEWS):
        ws[f"{col}4"] = title
        ws[f"{col}4"].font = BOLD
        ws[f"{col}4"].alignment = Alignment(wrap_text=True, vertical="center")
    for r, name in enumerate(SHOWN_METRICS, start=5):
        ws[f"A{r}"] = name
        ws[f"A{r}"].font = BOLD
        for col in "BCD":
            source = f"{col}{METRIC_ROWS[name]}"
            ws[f"{col}{r}"] = f"='{ANALYSIS_SHEET}'!{source}"
            ws[f"{col}{r}"].number_format = analysis[source].number_format
            ws[f"{col}{r}"].alignment = Alignment(horizontal="right")

    top, last = _table(ws, "CHART 1: Yearly cost, legacy and digital", 14, ["System", "Annual cost"], [
        ["Legacy System", f"='{COST_SHEET}'!C{GRAND_TOTAL_ROW}"],
        ["Digital/Cloud", f"='{COST_SHEET}'!D{GRAND_TOTAL_ROW}"]])
    _place(ws, BarChart(), "Yearly cost, legacy and digital", top, last, "F3")

    top, last = _table(ws, "CHART 2: Cumulative saving after setup cost", 20,
                       ["Year", "Costs only", "With extra benefits"],
                       [[f"Year {n}", f"='{ANALYSIS_SHEET}'!{col}6", f"='{ANALYSIS_SHEET}'!{col}9"]
                        for n, col in zip(range(YEARS + 1), "BCDEFG")])
    line = LineChart()
    line.x_axis.tickLblPos = "low"
    _place(ws, line, "Cumulative saving after setup cost", top, last, "P3", columns=2)

    top, last = _table(ws, "CHART 3: Where the legacy cost goes", 30, ["Category", "Annual cost"],
                       [[name, f"='{COST_SHEET}'!C{row}"] for name, row in SECTION_TOTAL_ROWS.items()])
    pie = PieChart()
    pie.dataLabels = DataLabelList(showPercent=True, showVal=False, showSerName=False,
                                   showCatName=False, showLegendKey=False)
    _place(ws, pie, "Where the legacy cost goes", top, last, "F23")

    top, last = _table(ws, "CHART 4: Extra benefits, not in any cost line", 39,
                       ["Benefit", "Counted per year"],
                       [[name, f"='{BENEFIT_SHEET}'!C{BENEFIT_ROWS[name]}"]
                        for name, _, cost_line in BENEFITS if not cost_line])
    bars = BarChart()
    bars.type = "bar"
    bars.x_axis.scaling.orientation = "maxMin"  # first benefit on top
    bars.y_axis.crosses = "max"  # with its scale still at the bottom
    _place(ws, bars, "Extra benefits per year", top, last, "P23")

    set_widths(ws, {"A": 42, "B": 20, "C": 20, "D": 20, "E": 3})
    ws.row_dimensions[4].height = 32
    fit_to_page(ws)
    ws.page_setup.fitToHeight = 1
    wb.active = 0
    for sheet in wb:
        sheet.sheet_view.tabSelected = sheet.title == DASHBOARD
    wb.save(path)
    return path


if __name__ == "__main__":
    for name in (TEMPLATE_NAME, SAMPLE_NAME):
        print(f"Added dashboard to {add_dashboard(Path(name))}")
