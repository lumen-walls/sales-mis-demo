#!/usr/bin/env python3
"""Build an example Sales MIS Excel template plus the CSV that feeds the web demo."""
from __future__ import annotations

import csv
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import SeriesLabel
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, NamedStyle, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows  # noqa: F401 — not used
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.chart.marker import Marker
from openpyxl.workbook.defined_name import DefinedName

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
DOWNLOADS = ROOT / "downloads"
DATA_DIR.mkdir(exist_ok=True)
DOWNLOADS.mkdir(exist_ok=True)

# Example reporting window (fictional).
START = date(2026, 10, 19)
END = date(2026, 12, 4)

PRODUCTS = [
    ("Cedar Shampoo 250ml", "Haircare", 189),
    ("Cedar Conditioner 250ml", "Haircare", 199),
    ("Palash Face Wash", "Skincare", 249),
    ("Palash Day Cream", "Skincare", 399),
    ("Nimbus Hand Wash", "Home", 129),
    ("Nimbus Surface Spray", "Home", 159),
    ("Amber Vitamin C Gummies", "Wellness", 449),
    ("Amber Electrolyte Tabs", "Wellness", 299),
]
LOCATIONS = ["Pune", "Mumbai", "Bengaluru", "Hyderabad", "Jaipur"]
TEAMS = [
    ("Asha Kulkarni", "Pune"),
    ("Rohit Deshmukh", "Pune"),
    ("Meera Iyer", "Mumbai"),
    ("Farhan Qureshi", "Mumbai"),
    ("Nisha Reddy", "Hyderabad"),
    ("Arjun Nair", "Bengaluru"),
    ("Kavya Sharma", "Jaipur"),
    ("Vikram Rao", "Bengaluru"),
]
CHANNELS = ["General trade", "Modern trade", "E-commerce", "Direct"]
LOCATION_WEIGHT = {"Pune": 1.25, "Mumbai": 1.15, "Bengaluru": 1.05, "Hyderabad": 0.9, "Jaipur": 0.75}
CHANNEL_WEIGHT = {"General trade": 1.1, "Modern trade": 1.0, "E-commerce": 1.2, "Direct": 0.7}

NAVY = "173644"
TEAL = "0F6F62"
GOLD = "C7962C"
INK = "1C1917"
MUTED = "6B6258"
PAPER = "FFFCF7"
LINE = "D8D0C3"
GOOD = "157A4C"
BAD = "B42318"
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
HEADER_FONT = Font(name="Calibri", bold=True, color="F6EFE3", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color=NAVY, size=18)
SECTION_FONT = Font(name="Calibri", bold=True, color=NAVY, size=13)
LABEL_FONT = Font(name="Calibri", bold=True, color=MUTED, size=9)
VALUE_FONT = Font(name="Calibri", color=INK, size=11)
KPI_FONT = Font(name="Calibri", bold=True, color=NAVY, size=16)
THIN = Border(
    left=Side(style="thin", color=LINE),
    right=Side(style="thin", color=LINE),
    top=Side(style="thin", color=LINE),
    bottom=Side(style="thin", color=LINE),
)
INSIGHT_FILL = PatternFill("solid", fgColor="F7F3EA")
GOOD_FILL = PatternFill("solid", fgColor="E8F6EE")
BAD_FILL = PatternFill("solid", fgColor="FDECEA")
BANNER_FILL = PatternFill("solid", fgColor="F3C46B")
TEAL_FILL = PatternFill("solid", fgColor="E6F3F0")
CARD_FILL = PatternFill("solid", fgColor=PAPER)


def daterange(start: date, end: date):
    cur = start
    while cur <= end:
        yield cur
        cur += timedelta(days=1)


def is_trading_day(d: date) -> bool:
    return d.weekday() < 6  # example company sells Mon–Sat


def build_rows(rng: random.Random) -> list[dict]:
    rows = []
    order_n = 10000
    days = [d for d in daterange(START, END) if is_trading_day(d)]
    for d in days:
        # Invented seasonality: mid-week lift, late-November festival lift, weekend dip.
        dow = 1.08 if d.weekday() in (2, 3) else 0.86 if d.weekday() == 5 else 1.0
        festival = 1.22 if date(2026, 11, 9) <= d <= date(2026, 11, 15) else 1.0
        late_dip = 0.91 if d >= date(2026, 11, 24) else 1.0
        n_orders = max(8, int(rng.gauss(22, 4) * dow * festival * late_dip))
        for _ in range(n_orders):
            product, category, list_price = rng.choice(PRODUCTS)
            person, home = rng.choice(TEAMS)
            # Most reps sell in their home city, with a little travel.
            location = home if rng.random() < 0.82 else rng.choice(LOCATIONS)
            channel = rng.choices(CHANNELS, weights=[34, 28, 26, 12], k=1)[0]
            qty = max(1, int(rng.lognormvariate(1.1, 0.55)))
            if category == "Home":
                qty += rng.randint(0, 4)
            discount = rng.choice([0, 0, 0, 0.05, 0.08, 0.12])
            unit = round(list_price * (1 - discount) * rng.uniform(0.99, 1.01), 2)
            revenue = round(unit * qty, 2)
            order_n += 1
            rows.append({
                "Date": d.isoformat(),
                "Order ID": f"SO-{order_n}",
                "Product": product,
                "Category": category,
                "Location": location,
                "Team Member": person,
                "Channel": channel,
                "Quantity": qty,
                "Unit Price": unit,
                "Revenue": revenue,
            })
    return rows


def style_header(ws, row, start_col, end_col):
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row, col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", wrap_text=True, vertical="center")
        cell.border = THIN


def autosize(ws, widths):
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width


def inr(cell, decimals=0):
    cell.number_format = "₹#,##0" if decimals == 0 else "₹#,##0.00"


def pct(cell):
    cell.number_format = "0.0%"


def write_instructions(wb: Workbook):
    ws = wb.active
    ws.title = "Start here"
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:G1")
    c = ws["A1"]
    c.value = "Example data only — Palash Consumer Goods Sales MIS template (fictional sample)"
    c.fill = BANNER_FILL
    c.font = Font(name="Calibri", bold=True, color=INK, size=12)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 22

    ws.merge_cells("A3:G3")
    ws["A3"] = "Sales MIS Trend Analysis — reusable template"
    ws["A3"].font = TITLE_FONT

    intro = (
        "This workbook is an example Sales MIS you can reuse. The Data sheet holds one row per order. "
        "Dashboard, Daily, Weekly and the breakdown sheets all read from the SalesData table with formulas, "
        "so when you replace the sample rows with your own CSV/Excel export the totals, trends and charts update. "
        "Figures in this file are invented for a fictional company and are not from a real client account."
    )
    ws.merge_cells("A5:G8")
    ws["A5"] = intro
    ws["A5"].alignment = Alignment(wrap_text=True, vertical="top")
    ws["A5"].font = VALUE_FONT

    ws["A10"] = "How to refresh"
    ws["A10"].font = SECTION_FONT
    steps = [
        "1. Keep the column headers on the Data sheet exactly as they are (Date, Order ID, Product, Category, Location, Team Member, Channel, Quantity, Unit Price, Revenue).",
        "2. Delete the sample rows under the header (keep the header row) and paste your cleaned export, or copy new rows immediately under the table so Excel expands SalesData.",
        "3. Revenue can be supplied or left as Quantity × Unit Price. If you paste Revenue, the dashboard will use that column.",
        "4. Set the reporting period in the Dashboard sheet (Period start / Period end). Daily and weekly sheets honour those dates.",
        "5. Press F9 if formulas have not recalculated, then review Dashboard and Insights. Adjust Insights commentary to match the new period.",
        "6. Optional: Data → Refresh All if you later connect the Data sheet to a CSV with Power Query / Get Data.",
    ]
    for i, line in enumerate(steps, 11):
        ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=7)
        ws.cell(i, 1).value = line
        ws.cell(i, 1).alignment = Alignment(wrap_text=True)
        ws.row_dimensions[i].height = 20

    ws["A18"] = "What the pack contains"
    ws["A18"].font = SECTION_FONT
    contents = [
        "Dashboard — totals for sales (quantity), revenue and orders, plus trend and mix charts for the selected period.",
        "Daily / Weekly — day-by-day and week-starting views, with change versus the previous day or week.",
        "By Product, By Location, By Team, By Channel — ranked breakdowns so winners and laggards are obvious.",
        "Insights — a short written commentary for the sample period. Replace this text when you load live data.",
        "Lookups — lists used by the summary sheets. Extend them if you add new products, cities, people or channels.",
    ]
    for i, line in enumerate(contents, 19):
        ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=7)
        ws.cell(i, 1).value = line
        ws.cell(i, 1).alignment = Alignment(wrap_text=True)

    ws["A25"] = "Suggested daily / week-end use"
    ws["A25"].font = SECTION_FONT
    ws.merge_cells("A26:G28")
    ws["A26"] = (
        "Each morning, drop the previous day’s orders into Data and read the Dashboard and Daily sheets. "
        "At week-end, set Period end to Saturday (or your close) and use Weekly plus Insights to explain what changed, "
        "whether a spike looks seasonal, and which product, city, person or channel moved the numbers."
    )
    ws["A26"].alignment = Alignment(wrap_text=True, vertical="top")

    autosize(ws, [28, 18, 18, 18, 18, 18, 22])
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_title_rows = "1:1"
    ws.oddFooter.left.text = "Example data only — not a live client account"
    ws.oddFooter.right.text = "Palash Consumer Goods (fictional)"


def write_data(wb: Workbook, rows: list[dict]):
    ws = wb.create_sheet("Data")
    headers = ["Date", "Order ID", "Product", "Category", "Location", "Team Member", "Channel", "Quantity", "Unit Price", "Revenue"]
    ws.append(headers)
    style_header(ws, 1, 1, 10)
    for r in rows:
        ws.append([
            date.fromisoformat(r["Date"]),
            r["Order ID"],
            r["Product"],
            r["Category"],
            r["Location"],
            r["Team Member"],
            r["Channel"],
            r["Quantity"],
            r["Unit Price"],
            r["Revenue"],
        ])
    last = 1 + len(rows)
    for row in ws.iter_rows(min_row=2, max_row=last, min_col=1, max_col=10):
        row[0].number_format = "YYYY-MM-DD"
        row[7].number_format = "#,##0"
        inr(row[8], 2)
        inr(row[9], 2)
        for cell in row:
            cell.border = THIN
            cell.font = VALUE_FONT
    table = Table(displayName="SalesData", ref=f"A1:J{last}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    # If Revenue is blank, it can be filled with Qty * Price — already populated for the sample.
    autosize(ws, [12, 14, 26, 12, 14, 18, 16, 12, 14, 14])
    ws.auto_filter.ref = f"A1:J{last}"
    ws.freeze_panes = "A2"
    ws.oddFooter.left.text = "Example data only"


def write_lookups(wb: Workbook):
    ws = wb.create_sheet("Lookups")
    ws["A1"] = "Products"
    ws["C1"] = "Categories"
    ws["E1"] = "Locations"
    ws["G1"] = "Team members"
    ws["I1"] = "Channels"
    for cell in ("A1", "C1", "E1", "G1", "I1"):
        ws[cell].font = HEADER_FONT
        ws[cell].fill = HEADER_FILL
    products = [p[0] for p in PRODUCTS]
    categories = sorted({p[1] for p in PRODUCTS})
    for i, v in enumerate(products, 2):
        ws.cell(i, 1).value = v
    for i, v in enumerate(categories, 2):
        ws.cell(i, 3).value = v
    for i, v in enumerate(LOCATIONS, 2):
        ws.cell(i, 5).value = v
    for i, v in enumerate([t[0] for t in TEAMS], 2):
        ws.cell(i, 7).value = v
    for i, v in enumerate(CHANNELS, 2):
        ws.cell(i, 9).value = v
    # Period defaults live here too so Dashboard can reference them.
    ws["K1"] = "Period start"
    ws["K2"] = START
    ws["L1"] = "Period end"
    ws["L2"] = END
    ws["K2"].number_format = "YYYY-MM-DD"
    ws["L2"].number_format = "YYYY-MM-DD"
    ws["K1"].font = LABEL_FONT
    ws["L1"].font = LABEL_FONT
    ws["K3"] = "Change the dates on the Dashboard. These cells are the default sample window."
    ws.merge_cells("K3:N4")
    ws["K3"].alignment = Alignment(wrap_text=True)
    autosize(ws, [26, 3, 14, 3, 14, 3, 18, 3, 16, 3, 16, 14, 14, 14])
    ws.sheet_state = "visible"


def write_dashboard(wb: Workbook, n_data_rows: int):
    ws = wb.create_sheet("Dashboard", 1)
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:L1")
    ws["A1"] = "Example data only. Figures are fictional sample rows for Palash Consumer Goods, not a live client account."
    ws["A1"].fill = BANNER_FILL
    ws["A1"].font = Font(name="Calibri", bold=True, color=INK, size=11)
    ws.row_dimensions[1].height = 20

    ws.merge_cells("A3:F3")
    ws["A3"] = "Sales MIS — period dashboard"
    ws["A3"].font = TITLE_FONT

    ws["A5"] = "Period start"
    ws["B5"] = "=Lookups!K2"
    ws["C5"] = "Period end"
    ws["D5"] = "=Lookups!L2"
    ws["A5"].font = LABEL_FONT
    ws["C5"].font = LABEL_FONT
    ws["B5"].number_format = "YYYY-MM-DD"
    ws["D5"].number_format = "YYYY-MM-DD"
    ws["B5"].fill = TEAL_FILL
    ws["D5"].fill = TEAL_FILL
    ws["B5"].border = THIN
    ws["D5"].border = THIN
    # Named range for period
    wb.defined_names.add(DefinedName(name="PeriodStart", attr_text="Dashboard!$B$5"))
    wb.defined_names.add(DefinedName(name="PeriodEnd", attr_text="Dashboard!$D$5"))

    # KPI labels and period formulas (current period vs previous period of equal length).
    kpis = [
        ("A7", "B7", "C7", "Total revenue",
         '=SUMIFS(SalesData[Revenue],SalesData[Date],">="&PeriodStart,SalesData[Date],"<="&PeriodEnd)',
         "vs previous period"),
        ("D7", "E7", "F7", "Total orders",
         '=COUNTIFS(SalesData[Date],">="&PeriodStart,SalesData[Date],"<="&PeriodEnd)',
         "order lines in period"),
        ("G7", "H7", "I7", "Units sold",
         '=SUMIFS(SalesData[Quantity],SalesData[Date],">="&PeriodStart,SalesData[Date],"<="&PeriodEnd)',
         "quantity in period"),
        ("J7", "K7", "L7", "Avg order value",
         '=IF(E8=0,0,B8/E8)',
         "revenue / orders"),
    ]
    # Put values on row 8, titles on 7, delta on 9
    ws["A7"] = "Total revenue"
    ws["A8"] = '=SUMIFS(SalesData[Revenue],SalesData[Date],">="&PeriodStart,SalesData[Date],"<="&PeriodEnd)'
    ws["A9"] = '=IFERROR(A8/SUMIFS(SalesData[Revenue],SalesData[Date],">="&(PeriodStart-(PeriodEnd-PeriodStart+1)),SalesData[Date],"<="&(PeriodStart-1))-1,0)'
    ws["C7"] = "Total orders"
    ws["C8"] = '=COUNTIFS(SalesData[Date],">="&PeriodStart,SalesData[Date],"<="&PeriodEnd)'
    ws["C9"] = '=IFERROR(C8/COUNTIFS(SalesData[Date],">="&(PeriodStart-(PeriodEnd-PeriodStart+1)),SalesData[Date],"<="&(PeriodStart-1))-1,0)'
    ws["E7"] = "Units sold"
    ws["E8"] = '=SUMIFS(SalesData[Quantity],SalesData[Date],">="&PeriodStart,SalesData[Date],"<="&PeriodEnd)'
    ws["E9"] = '=IFERROR(E8/SUMIFS(SalesData[Quantity],SalesData[Date],">="&(PeriodStart-(PeriodEnd-PeriodStart+1)),SalesData[Date],"<="&(PeriodStart-1))-1,0)'
    ws["G7"] = "Average order value"
    ws["G8"] = "=IF(C8=0,0,A8/C8)"
    ws["G9"] = '=IFERROR(G8/(IF(C9=-1,0,A8/(C8)*0)+SUMIFS(SalesData[Revenue],SalesData[Date],">="&(PeriodStart-(PeriodEnd-PeriodStart+1)),SalesData[Date],"<="&(PeriodStart-1))/MAX(1,COUNTIFS(SalesData[Date],">="&(PeriodStart-(PeriodEnd-PeriodStart+1)),SalesData[Date],"<="&(PeriodStart-1))))-1,0)'
    # Cleaner previous AOV:
    ws["G9"] = '=IFERROR(G8/((SUMIFS(SalesData[Revenue],SalesData[Date],">="&(PeriodStart-(PeriodEnd-PeriodStart+1)),SalesData[Date],"<="&(PeriodStart-1)))/MAX(1,COUNTIFS(SalesData[Date],">="&(PeriodStart-(PeriodEnd-PeriodStart+1)),SalesData[Date],"<="&(PeriodStart-1))))-1,0)'

    for addr in ("A7", "C7", "E7", "G7"):
        ws[addr].font = LABEL_FONT
    for addr in ("A8", "C8", "E8", "G8"):
        ws[addr].font = KPI_FONT
        ws[addr].fill = TEAL_FILL
        ws[addr].border = THIN
    inr(ws["A8"])
    ws["C8"].number_format = "#,##0"
    ws["E8"].number_format = "#,##0"
    inr(ws["G8"])
    for addr in ("A9", "C9", "E9", "G9"):
        pct(ws[addr])
        ws[addr].font = Font(name="Calibri", bold=True, size=10)
    for addr in ("A9", "C9", "E9", "G9"):
        ws.conditional_formatting.add(addr, FormulaRule(formula=[f"{addr}>0"], fill=GOOD_FILL, font=Font(color=GOOD, bold=True)))
        ws.conditional_formatting.add(addr, FormulaRule(formula=[f"{addr}<0"], fill=BAD_FILL, font=Font(color=BAD, bold=True)))

    ws["A10"] = "Change vs the previous period of equal length."
    ws["A10"].font = Font(name="Calibri", italic=True, color=MUTED, size=9)

    # Daily spark source is the Daily sheet; chart later after Daily exists.
    ws["A12"] = "Revenue by channel (period)"
    ws["A12"].font = SECTION_FONT
    ws["A13"] = "Channel"
    ws["B13"] = "Revenue"
    ws["C13"] = "Share"
    style_header(ws, 13, 1, 3)
    for i, channel in enumerate(CHANNELS, 14):
        ws.cell(i, 1).value = f"=Lookups!I{i-12}"
        ws.cell(i, 2).value = f'=SUMIFS(SalesData[Revenue],SalesData[Channel],A{i},SalesData[Date],">="&PeriodStart,SalesData[Date],"<="&PeriodEnd)'
        ws.cell(i, 3).value = f"=IF($B$17=0,0,B{i}/$B$17)"
        inr(ws.cell(i, 2))
        pct(ws.cell(i, 3))
        ws.cell(i, 1).border = THIN
        ws.cell(i, 2).border = THIN
        ws.cell(i, 3).border = THIN
    ws["A18"] = "Total"
    ws["B18"] = "=SUM(B14:B17)"
    ws["C18"] = "=SUM(C14:C17)"
    # Wait, channels are 4 rows 14-17, total should be 18. But I referenced B17 as total share denom - WRONG.
    # Fix: use SUM(B14:B17) as denom in share formulas.
    for i in range(14, 18):
        ws.cell(i, 3).value = f"=IF(SUM($B$14:$B$17)=0,0,B{i}/SUM($B$14:$B$17))"
    ws["A18"] = "Total"
    ws["B18"] = "=SUM(B14:B17)"
    ws["C18"] = "=SUM(C14:C17)"
    ws["A18"].font = Font(bold=True)
    inr(ws["B18"])
    pct(ws["C18"])

    pie_like = BarChart()
    pie_like.type = "col"
    pie_like.title = "Revenue by channel"
    pie_like.y_axis.title = None
    pie_like.x_axis.title = None
    data = Reference(ws, min_col=2, min_row=13, max_row=17)
    cats = Reference(ws, min_col=1, min_row=14, max_row=17)
    pie_like.add_data(data, titles_from_data=True)
    pie_like.set_categories(cats)
    pie_like.shape = 4
    pie_like.legend = None
    pie_like.style = 10
    pie_like.y_axis.numFmt = "₹#,##0"
    pie_like.width = 12
    pie_like.height = 6
    ws.add_chart(pie_like, "E12")

    ws["A20"] = "Revenue by location (period)"
    ws["A20"].font = SECTION_FONT
    ws["A21"] = "Location"
    ws["B21"] = "Revenue"
    ws["C21"] = "Orders"
    style_header(ws, 21, 1, 3)
    for i, loc in enumerate(LOCATIONS, 22):
        ws.cell(i, 1).value = f"=Lookups!E{i-20}"
        ws.cell(i, 2).value = f'=SUMIFS(SalesData[Revenue],SalesData[Location],A{i},SalesData[Date],">="&PeriodStart,SalesData[Date],"<="&PeriodEnd)'
        ws.cell(i, 3).value = f'=COUNTIFS(SalesData[Location],A{i},SalesData[Date],">="&PeriodStart,SalesData[Date],"<="&PeriodEnd)'
        inr(ws.cell(i, 2))
        ws.cell(i, 3).number_format = "#,##0"
        for col in range(1, 4):
            ws.cell(i, col).border = THIN

    bar = BarChart()
    bar.type = "bar"
    bar.title = "Revenue by location"
    data = Reference(ws, min_col=2, min_row=21, max_row=26)
    cats = Reference(ws, min_col=1, min_row=22, max_row=26)
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    bar.legend = None
    bar.style = 11
    bar.y_axis.numFmt = "₹#,##0"
    bar.width = 12
    bar.height = 6
    ws.add_chart(bar, "E20")

    ws["A29"] = "Daily and weekly trend charts are on the Daily and Weekly sheets. Edit Period start / Period end (or the defaults on Lookups) and the formulas above will recalculate."
    ws.merge_cells("A29:L30")
    ws["A29"].alignment = Alignment(wrap_text=True)
    ws["A29"].font = Font(name="Calibri", italic=True, color=MUTED, size=10)

    autosize(ws, [22, 16, 16, 16, 16, 14, 22, 16, 14, 14, 16, 16])
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.oddFooter.left.text = "Example data only — Palash Consumer Goods (fictional)"


def write_daily(wb: Workbook):
    ws = wb.create_sheet("Daily")
    ws["A1"] = "Example data only — daily sales and revenue trend"
    ws["A1"].fill = BANNER_FILL
    ws["A1"].font = Font(name="Calibri", bold=True, color=INK, size=11)
    ws.merge_cells("A1:G1")
    ws["A3"] = "Daily trend"
    ws["A3"].font = TITLE_FONT
    ws["A4"] = "Each row is one calendar day in the Dashboard period. Change vs previous day is shown for revenue."
    ws.merge_cells("A4:G4")
    ws["A4"].font = Font(name="Calibri", italic=True, color=MUTED, size=10)

    headers = ["Date", "Revenue", "Orders", "Units", "Avg order value", "Rev vs prior day", "Week starting (Mon)"]
    for i, h in enumerate(headers, 1):
        ws.cell(8, i).value = h
    style_header(ws, 8, 1, 7)

    # Up to 90 days from period start, blank when past period end.
    n = 90
    for i in range(n):
        r = 9 + i
        # Date
        ws.cell(r, 1).value = f'=IF(PeriodStart+{i}>PeriodEnd,"",PeriodStart+{i})'
        ws.cell(r, 1).number_format = "YYYY-MM-DD"
        ws.cell(r, 2).value = f'=IF(A{r}="","",SUMIFS(SalesData[Revenue],SalesData[Date],A{r}))'
        inr(ws.cell(r, 2))
        ws.cell(r, 3).value = f'=IF(A{r}="","",COUNTIFS(SalesData[Date],A{r}))'
        ws.cell(r, 3).number_format = "#,##0"
        ws.cell(r, 4).value = f'=IF(A{r}="","",SUMIFS(SalesData[Quantity],SalesData[Date],A{r}))'
        ws.cell(r, 4).number_format = "#,##0"
        ws.cell(r, 5).value = f'=IF(OR(A{r}="",C{r}=0),"",B{r}/C{r})'
        inr(ws.cell(r, 5))
        ws.cell(r, 6).value = f'=IF(OR(A{r}="",A{r-1 if i else r}="",B{r-1 if i else r}=""),"",IF(B{r-1 if i else r}=0,0,B{r}/B{r-1 if i else r}-1))'
        if i == 0:
            ws.cell(r, 6).value = '=""'
        pct(ws.cell(r, 6))
        ws.cell(r, 7).value = f'=IF(A{r}="","",A{r}-WEEKDAY(A{r},3))'
        ws.cell(r, 7).number_format = "YYYY-MM-DD"

    last = 8 + n
    ws.conditional_formatting.add(f"B9:B{last}", ColorScaleRule(start_type="min", start_color="FDECEA", mid_type="percentile", mid_value=50, mid_color="F7F3EA", end_type="max", end_color="E8F6EE"))
    ws.conditional_formatting.add(f"F9:F{last}", FormulaRule(formula=["F9>0"], fill=GOOD_FILL, font=Font(color=GOOD)))
    ws.conditional_formatting.add(f"F9:F{last}", FormulaRule(formula=["F9<0"], fill=BAD_FILL, font=Font(color=BAD)))

    chart = LineChart()
    chart.title = "Daily revenue (example period)"
    chart.style = 10
    chart.y_axis.numFmt = "₹#,##0"
    chart.height = 8
    chart.width = 18
    # Charts with many blank formula rows can look messy; Excel typically skips blanks if plotted as gaps.
    data = Reference(ws, min_col=2, min_row=8, max_row=8 + 47)
    cats = Reference(ws, min_col=1, min_row=9, max_row=8 + 47)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.legend = None
    ws.add_chart(chart, "I3")

    autosize(ws, [14, 14, 12, 12, 16, 18, 20])
    ws.freeze_panes = "A9"
    ws.oddFooter.left.text = "Example data only"


def write_weekly(wb: Workbook):
    ws = wb.create_sheet("Weekly")
    ws["A1"] = "Example data only — weekly sales and revenue trend"
    ws["A1"].fill = BANNER_FILL
    ws["A1"].font = Font(name="Calibri", bold=True, color=INK, size=11)
    ws.merge_cells("A1:F1")
    ws["A3"] = "Weekly trend"
    ws["A3"].font = TITLE_FONT
    ws["A4"] = "Weeks start on Monday. Revenue, orders and units are summed for days in both that week and the Dashboard period."
    ws.merge_cells("A4:F4")
    ws["A4"].font = Font(name="Calibri", italic=True, color=MUTED, size=10)

    headers = ["Week starting", "Week ending", "Revenue", "Orders", "Units", "Rev vs prior week"]
    for i, h in enumerate(headers, 1):
        ws.cell(7, i).value = h
    style_header(ws, 7, 1, 6)

    # 16 weeks from the Monday on or before PeriodStart
    for i in range(16):
        r = 8 + i
        if i == 0:
            ws.cell(r, 1).value = '=PeriodStart-WEEKDAY(PeriodStart,3)'
        else:
            ws.cell(r, 1).value = f'=IF(A{r-1}="","",IF(A{r-1}+7>PeriodEnd,"",A{r-1}+7))'
        ws.cell(r, 1).number_format = "YYYY-MM-DD"
        ws.cell(r, 2).value = f'=IF(A{r}="","",MIN(A{r}+6,PeriodEnd))'
        ws.cell(r, 2).number_format = "YYYY-MM-DD"
        ws.cell(r, 3).value = f'=IF(A{r}="","",SUMIFS(SalesData[Revenue],SalesData[Date],">="&A{r},SalesData[Date],"<="&B{r}))'
        inr(ws.cell(r, 3))
        ws.cell(r, 4).value = f'=IF(A{r}="","",COUNTIFS(SalesData[Date],">="&A{r},SalesData[Date],"<="&B{r}))'
        ws.cell(r, 4).number_format = "#,##0"
        ws.cell(r, 5).value = f'=IF(A{r}="","",SUMIFS(SalesData[Quantity],SalesData[Date],">="&A{r},SalesData[Date],"<="&B{r}))'
        ws.cell(r, 5).number_format = "#,##0"
        if i == 0:
            ws.cell(r, 6).value = '=""'
        else:
            ws.cell(r, 6).value = f'=IF(OR(A{r}="",C{r-1}="",C{r-1}=0),"",C{r}/C{r-1}-1)'
        pct(ws.cell(r, 6))

    ws.conditional_formatting.add("F8:F23", FormulaRule(formula=["F8>0"], fill=GOOD_FILL, font=Font(color=GOOD)))
    ws.conditional_formatting.add("F8:F23", FormulaRule(formula=["F8<0"], fill=BAD_FILL, font=Font(color=BAD)))

    chart = BarChart()
    chart.type = "col"
    chart.title = "Weekly revenue (example period)"
    chart.style = 10
    chart.y_axis.numFmt = "₹#,##0"
    chart.height = 8
    chart.width = 16
    data = Reference(ws, min_col=3, min_row=7, max_row=15)
    cats = Reference(ws, min_col=1, min_row=8, max_row=15)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.legend = None
    ws.add_chart(chart, "H3")

    autosize(ws, [16, 14, 14, 12, 12, 18])
    ws.oddFooter.left.text = "Example data only"


def write_breakdown(wb: Workbook, title: str, sheet: str, lookup_col: str, n: int, lookup_start_row=2):
    ws = wb.create_sheet(sheet)
    ws["A1"] = f"Example data only — {title.lower()} breakdown for the Dashboard period"
    ws["A1"].fill = BANNER_FILL
    ws["A1"].font = Font(name="Calibri", bold=True, color=INK, size=11)
    ws.merge_cells("A1:F1")
    ws["A3"] = title
    ws["A3"].font = TITLE_FONT
    headers = ["Name", "Revenue", "Orders", "Units", "Share of revenue", "Avg order value"]
    for i, h in enumerate(headers, 1):
        ws.cell(5, i).value = h
    style_header(ws, 5, 1, 6)
    last = 5 + n
    for i in range(n):
        r = 6 + i
        ws.cell(r, 1).value = f"=Lookups!{lookup_col}{lookup_start_row + i}"
        ws.cell(r, 2).value = f'=IF(A{r}="","",SUMIFS(SalesData[Revenue],SalesData[{title.split()[-1] if False else "x"}],A{r},SalesData[Date],">="&PeriodStart,SalesData[Date],"<="&PeriodEnd))'
        # We'll pass the field name properly via argument
    return ws  # will rewrite properly below


def write_named_breakdown(wb: Workbook, sheet: str, title: str, field: str, lookup_cell_letter: str, n: int):
    ws = wb.create_sheet(sheet)
    ws["A1"] = f"Example data only — breakdown by {field.lower()} for the Dashboard period"
    ws["A1"].fill = BANNER_FILL
    ws["A1"].font = Font(name="Calibri", bold=True, color=INK, size=11)
    ws.merge_cells("A1:F1")
    ws["A3"] = title
    ws["A3"].font = TITLE_FONT
    headers = ["Name", "Revenue", "Orders", "Units", "Share of revenue", "Avg order value"]
    for i, h in enumerate(headers, 1):
        ws.cell(5, i).value = h
    style_header(ws, 5, 1, 6)
    for i in range(n):
        r = 6 + i
        ws.cell(r, 1).value = f"=Lookups!{lookup_cell_letter}{2 + i}"
        ws.cell(r, 2).value = f'=IF(A{r}="","",SUMIFS(SalesData[Revenue],SalesData[{field}],A{r},SalesData[Date],">="&PeriodStart,SalesData[Date],"<="&PeriodEnd))'
        ws.cell(r, 3).value = f'=IF(A{r}="","",COUNTIFS(SalesData[{field}],A{r},SalesData[Date],">="&PeriodStart,SalesData[Date],"<="&PeriodEnd))'
        ws.cell(r, 4).value = f'=IF(A{r}="","",SUMIFS(SalesData[Quantity],SalesData[{field}],A{r},SalesData[Date],">="&PeriodStart,SalesData[Date],"<="&PeriodEnd))'
        ws.cell(r, 5).value = f'=IF(OR(A{r}="",SUM($B$6:$B${5+n})=0),"",B{r}/SUM($B$6:$B${5+n}))'
        ws.cell(r, 6).value = f'=IF(OR(A{r}="",C{r}=0),"",B{r}/C{r})'
        inr(ws.cell(r, 2))
        ws.cell(r, 3).number_format = "#,##0"
        ws.cell(r, 4).number_format = "#,##0"
        pct(ws.cell(r, 5))
        inr(ws.cell(r, 6))
        for col in range(1, 7):
            ws.cell(r, col).border = THIN
    total_row = 6 + n
    ws.cell(total_row, 1).value = "Total"
    ws.cell(total_row, 1).font = Font(bold=True)
    ws.cell(total_row, 2).value = f"=SUM(B6:B{5+n})"
    ws.cell(total_row, 3).value = f"=SUM(C6:C{5+n})"
    ws.cell(total_row, 4).value = f"=SUM(D6:D{5+n})"
    ws.cell(total_row, 5).value = f"=SUM(E6:E{5+n})"
    ws.cell(total_row, 6).value = f"=IF(C{total_row}=0,0,B{total_row}/C{total_row})"
    inr(ws.cell(total_row, 2))
    ws.cell(total_row, 3).number_format = "#,##0"
    ws.cell(total_row, 4).number_format = "#,##0"
    pct(ws.cell(total_row, 5))
    inr(ws.cell(total_row, 6))

    chart = BarChart()
    chart.type = "bar"
    chart.title = f"Revenue by {field.lower()}"
    chart.style = 11
    chart.y_axis.numFmt = "₹#,##0"
    chart.height = 8
    chart.width = 14
    data = Reference(ws, min_col=2, min_row=5, max_row=5 + n)
    cats = Reference(ws, min_col=1, min_row=6, max_row=5 + n)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.legend = None
    ws.add_chart(chart, "H3")
    autosize(ws, [28, 14, 12, 12, 18, 16])
    ws.oddFooter.left.text = "Example data only"
    return ws


def write_insights(wb: Workbook, rows: list[dict]):
    """Commentary is pre-written from the sample rows so the downloaded file already reads as a populated report."""
    # Compute facts for the sample window to keep the commentary accurate.
    from collections import defaultdict
    rev = lambda rs: sum(r["Revenue"] for r in rs)
    period = [r for r in rows if START.isoformat() <= r["Date"] <= END.isoformat()]
    days = sorted({r["Date"] for r in period})
    mid = date.fromisoformat(days[len(days)//2]) if days else START
    # Previous equal-length period may be thin; compare first half vs second half and week blocks instead.
    by_week = defaultdict(float)
    by_cat = defaultdict(float)
    by_loc = defaultdict(float)
    by_person = defaultdict(float)
    by_channel = defaultdict(float)
    by_day = defaultdict(float)
    by_prod = defaultdict(float)
    for r in period:
        d = date.fromisoformat(r["Date"])
        week = d - timedelta(days=d.weekday())
        by_week[week] += r["Revenue"]
        by_cat[r["Category"]] += r["Revenue"]
        by_loc[r["Location"]] += r["Revenue"]
        by_person[r["Team Member"]] += r["Revenue"]
        by_channel[r["Channel"]] += r["Revenue"]
        by_day[d] += r["Revenue"]
        by_prod[r["Product"]] += r["Revenue"]
    total_rev = rev(period)
    total_orders = len(period)
    units = sum(r["Quantity"] for r in period)
    aov = total_rev / total_orders if total_orders else 0
    weeks = sorted(by_week)
    week_pairs = [(weeks[i], by_week[weeks[i]], (by_week[weeks[i]] / by_week[weeks[i-1]] - 1) if i and by_week[weeks[i-1]] else None) for i in range(len(weeks))]
    # Festival week
    fest = [w for w in weeks if date(2026, 11, 9) <= w <= date(2026, 11, 15)]
    best_week = max(weeks, key=lambda w: by_week[w]) if weeks else START
    # Ignore a partial final week when calling out the softest week.
    complete_weeks = [w for w in weeks if (w + timedelta(days=6)) <= END]
    worst_week = min(complete_weeks or weeks, key=lambda w: by_week[w]) if weeks else START
    top_cat = max(by_cat, key=by_cat.get)
    lag_cat = min(by_cat, key=by_cat.get)
    top_loc = max(by_loc, key=by_loc.get)
    lag_loc = min(by_loc, key=by_loc.get)
    top_person = max(by_person, key=by_person.get)
    top_ch = max(by_channel, key=by_channel.get)
    top_prod = max(by_prod, key=by_prod.get)
    # late period vs early
    early = [r for r in period if r["Date"] < "2026-11-16"]
    late = [r for r in period if r["Date"] >= "2026-11-16"]
    early_rev = rev(early)
    late_rev = rev(late)

    def inr_fmt(n):
        # Indian grouping
        n = int(round(n))
        s = f"{n}"
        if len(s) <= 3:
            return "₹" + s
        last3 = s[-3:]
        rest = s[:-3]
        parts = []
        while rest:
            parts.append(rest[-2:])
            rest = rest[:-2]
        return "₹" + ",".join(reversed(parts + [last3] if False else list(reversed(parts)) + [last3]))

    # Fix grouping: 12,34,567
    def inr_fmt(n):
        n = int(round(n))
        sign = "-" if n < 0 else ""
        s = str(abs(n))
        if len(s) <= 3:
            return f"{sign}₹{s}"
        head, tail = s[:-3], s[-3:]
        groups = []
        while len(head) > 2:
            groups.append(head[-2:])
            head = head[:-2]
        if head:
            groups.append(head)
        return f"{sign}₹{','.join(reversed(groups))},{tail}"

    fest_rev = by_week.get(date(2026, 11, 9), by_week.get(date(2026, 11, 10), 0))
    # week starting Monday 9 Nov 2026 is 2026-11-09
    after_weeks = [w for w in weeks if w > date(2026, 11, 15)]
    after_avg = (sum(by_week[w] for w in after_weeks) / len(after_weeks)) if after_weeks else 0

    paragraphs = [
        f"Sample period {START.isoformat()} to {END.isoformat()} (fictional data). Palash Consumer Goods booked {inr_fmt(total_rev)} in revenue from {total_orders:,} orders and {units:,} units, at an average order value of {inr_fmt(aov)}.",
        f"The strongest week started {best_week.isoformat()} ({inr_fmt(by_week[best_week])}). That week covers the mid-November festival lift in the sample. Among complete weeks, the softest started {worst_week.isoformat()} ({inr_fmt(by_week[worst_week])}). The week of 30 Nov is only a partial week in this file (period ends 4 Dec). After 16 Nov, average weekly revenue was {inr_fmt(after_avg)}, below the festival week, so the spike does not look like a new run-rate on this sample.",
        f"{top_cat} led category mix ({inr_fmt(by_cat[top_cat])}, {by_cat[top_cat]/total_rev:.0%} of revenue). {lag_cat} lagged ({inr_fmt(by_cat[lag_cat])}). {top_prod} was the top product line.",
        f"{top_loc} was the largest location ({inr_fmt(by_loc[top_loc])}); {lag_loc} was the smallest ({inr_fmt(by_loc[lag_loc])}). {top_person} led the individual table. {top_ch} was the largest channel ({inr_fmt(by_channel[top_ch])}, {by_channel[top_ch]/total_rev:.0%}).",
        "What to watch next on a live file: whether week-end revenue holds above the pre-festival average, whether the lagging category and location close the gap, and whether average order value moves with mix (e-commerce vs general trade) rather than discounting. Replace this commentary when you load real exports — the numbers above describe the sample only.",
    ]

    ws = wb.create_sheet("Insights")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Example data only — written commentary for the sample period, not advice on a live business"
    ws["A1"].fill = BANNER_FILL
    ws["A1"].font = Font(name="Calibri", bold=True, color=INK, size=11)
    ws.merge_cells("A1:G1")
    ws["A3"] = "Insights for the sample report"
    ws["A3"].font = TITLE_FONT
    ws.merge_cells("A4:G4")
    ws["A4"] = "Use this sheet as a week-end narrative. The paragraphs below were written from the fictional sample. Overwrite them when the Data sheet is replaced."
    ws["A4"].font = Font(name="Calibri", italic=True, color=MUTED, size=10)

    row = 6
    labels = ["Period snapshot", "Trend", "Mix", "Where it was sold", "Watch-outs"]
    for label, text in zip(labels, paragraphs):
        ws.cell(row, 1).value = label
        ws.cell(row, 1).font = SECTION_FONT
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 3, end_column=7)
        cell = ws.cell(row + 1, 1)
        cell.value = text
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        cell.fill = INSIGHT_FILL
        row += 5

    autosize(ws, [22, 16, 16, 16, 16, 16, 22])
    ws.row_dimensions[1].height = 20
    ws.oddFooter.left.text = "Example data only"
    return {
        "total_rev": total_rev,
        "total_orders": total_orders,
        "units": units,
        "aov": aov,
        "by_week": dict(by_week),
        "by_cat": dict(by_cat),
        "by_loc": dict(by_loc),
        "by_person": dict(by_person),
        "by_channel": dict(by_channel),
        "by_day": {k.isoformat(): v for k, v in by_day.items()},
        "by_prod": dict(by_prod),
        "paragraphs": paragraphs,
        "start": START.isoformat(),
        "end": END.isoformat(),
    }


def write_csv(rows):
    path = DATA_DIR / "sales.csv"
    with path.open("w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)
    (DATA_DIR / "EXAMPLE-DATA.txt").write_text(
        "Example data only\n"
        "=================\n\n"
        "sales.csv and the Excel workbook are invented sample orders for a fictional\n"
        "company, Palash Consumer Goods. They are not from a real client, retailer or\n"
        "sales team. Dates cover 19 Oct 2026 to 4 Dec 2026 so the dashboard can show\n"
        "daily and weekly trends, including a mid-November lift that is also fictional.\n\n"
        "Do not treat these figures as market or company data.\n"
    )
    return path


def write_summary_json(rows, insights):
    import json
    path = DATA_DIR / "summary.json"
    path.write_text(json.dumps({
        "disclaimer": "Example data only. Fictional sample for Palash Consumer Goods. Not a live client account.",
        "company": "Palash Consumer Goods (example)",
        "period": {"start": insights["start"], "end": insights["end"]},
        "kpis": {
            "revenue": insights["total_rev"],
            "orders": insights["total_orders"],
            "units": insights["units"],
            "aov": insights["aov"],
        },
        "by_week": {k.isoformat(): v for k, v in insights["by_week"].items()},
        "by_category": insights["by_cat"],
        "by_location": insights["by_loc"],
        "by_person": insights["by_person"],
        "by_channel": insights["by_channel"],
        "by_day": insights["by_day"],
        "by_product": insights["by_prod"],
        "insights": insights["paragraphs"],
    }, indent=2))


def main():
    rng = random.Random(40849160)
    rows = build_rows(rng)
    write_csv(rows)
    wb = Workbook()
    write_instructions(wb)
    write_lookups(wb)
    write_data(wb, rows)
    write_dashboard(wb, len(rows))
    write_daily(wb)
    write_weekly(wb)
    write_named_breakdown(wb, "By Product", "By product", "Product", "A", len(PRODUCTS))
    write_named_breakdown(wb, "By Category", "By category", "Category", "C", 4)
    write_named_breakdown(wb, "By Location", "By location", "Location", "E", len(LOCATIONS))
    write_named_breakdown(wb, "By Team", "By team member", "Team Member", "G", len(TEAMS))
    write_named_breakdown(wb, "By Channel", "By channel", "Channel", "I", len(CHANNELS))
    insights = write_insights(wb, rows)
    # Reorder sheets
    order = ["Start here", "Dashboard", "Daily", "Weekly", "By Product", "By Category", "By Location", "By Team", "By Channel", "Insights", "Data", "Lookups"]
    for i, name in enumerate(order):
        wb.move_sheet(name, offset=i - wb.sheetnames.index(name))
    out = DOWNLOADS / "Palash-Sales-MIS-Example.xlsx"
    wb.save(out)
    write_summary_json(rows, insights)
    print(f"rows={len(rows)} revenue={insights['total_rev']:.2f} orders={insights['total_orders']} file={out} size={out.stat().st_size}")


if __name__ == "__main__":
    main()
