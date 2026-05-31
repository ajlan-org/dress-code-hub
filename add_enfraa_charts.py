from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference

path = "/Users/ajlan/Documents/excel/outputs/enfraa_growth_os_2026/Enfraa_Growth_OS_2026.xlsx"
wb = load_workbook(path)

def clear_charts(ws):
    ws._charts = []

def add_bar(ws, title, data_range, cats_range, anchor, y_axis_title=None):
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = title
    chart.y_axis.title = y_axis_title or ""
    chart.x_axis.title = ""
    chart.add_data(data_range, titles_from_data=True)
    chart.set_categories(cats_range)
    chart.height = 8
    chart.width = 15
    ws.add_chart(chart, anchor)

def add_line(ws, title, data_range, cats_range, anchor, y_axis_title=None):
    chart = LineChart()
    chart.style = 13
    chart.title = title
    chart.y_axis.title = y_axis_title or ""
    chart.x_axis.title = ""
    chart.add_data(data_range, titles_from_data=True)
    chart.set_categories(cats_range)
    chart.height = 8
    chart.width = 15
    ws.add_chart(chart, anchor)

ws = wb["KPI Dashboard"]
clear_charts(ws)
add_line(
    ws,
    "Revenue Trend",
    Reference(ws, min_col=2, min_row=17, max_row=29),
    Reference(ws, min_col=1, min_row=18, max_row=29),
    "D17",
    "Revenue",
)

ws = wb["Revenue Tracker"]
clear_charts(ws)
add_bar(
    ws,
    "Monthly Revenue",
    Reference(ws, min_col=13, min_row=4, max_row=16),
    Reference(ws, min_col=12, min_row=5, max_row=16),
    "H11",
    "Revenue",
)
add_line(
    ws,
    "Revenue Trend",
    Reference(ws, min_col=13, min_row=4, max_row=16),
    Reference(ws, min_col=12, min_row=5, max_row=16),
    "H28",
    "Revenue",
)

ws = wb["Partner Management"]
clear_charts(ws)
add_bar(
    ws,
    "Partner Customers Closed",
    Reference(ws, min_col=11, min_row=5, max_row=9),
    Reference(ws, min_col=10, min_row=6, max_row=9),
    "I12",
    "Customers",
)

ws = wb["Daily Activity Tracker"]
clear_charts(ws)
add_line(
    ws,
    "Weekly Growth Activity",
    Reference(ws, min_col=19, min_row=5, max_col=21, max_row=17),
    Reference(ws, min_col=18, min_row=6, max_row=17),
    "I20",
)

ws = wb["90-Day Growth Roadmap"]
clear_charts(ws)
add_bar(
    ws,
    "90-Day Completion by Target",
    Reference(ws, min_col=11, min_row=22, max_row=31),
    Reference(ws, min_col=10, min_row=23, max_row=31),
    "J4",
    "Completion",
)

ws = wb["Kerala Expansion Tracker"]
clear_charts(ws)
add_bar(
    ws,
    "District Expansion Performance",
    Reference(ws, min_col=2, min_row=4, max_col=6, max_row=12),
    Reference(ws, min_col=1, min_row=5, max_row=12),
    "A15",
)

ws = wb["Goals Dashboard"]
clear_charts(ws)
add_bar(
    ws,
    "Goal Progress Snapshot",
    Reference(ws, min_col=7, min_row=5, max_col=8, max_row=10),
    Reference(ws, min_col=6, min_row=6, max_row=10),
    "A13",
)

wb.save(path)

total_charts = sum(len(ws._charts) for ws in wb.worksheets)
print(f"Saved {path}")
print(f"Sheets: {len(wb.worksheets)}")
print(f"Charts: {total_charts}")
