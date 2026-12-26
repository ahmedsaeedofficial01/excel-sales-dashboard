#!/usr/bin/env python3
"""Build the Excel Sales Dashboard project.

Generates a deterministic, fictional sales dataset and a formula-driven
Excel workbook with genuine native PivotTables. openpyxl cannot create
PivotTable parts, so after saving, this script injects valid
pivotCacheDefinition / pivotCacheRecords / pivotTable XML parts (plus the
required relationships and content types) into the workbook package.
The PivotTables sheet also carries cached result cells so the values are
visible before the first refresh. No real company or private data is used.
"""
import csv
import random
import zipfile
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape as xml_escape

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parents[1]
DATA_CSV = ROOT / "data" / "sample-sales-data.csv"
WORKBOOK = ROOT / "excel-sales-dashboard.xlsx"

SEED = 20261226
YEAR = 2026

PRODUCTS = [
    # product, category, base unit price PKR, cost ratio, popularity weight
    ("Wireless Earbuds", "Electronics", 6499, 0.62, 10),
    ("Smart Watch", "Electronics", 11999, 0.66, 7),
    ("Mechanical Keyboard", "Electronics", 8999, 0.64, 6),
    ("Monitor Light Bar", "Electronics", 7499, 0.60, 4),
    ("Laptop Stand", "Office", 4499, 0.55, 7),
    ("Ergonomic Office Chair", "Office", 28999, 0.70, 3),
    ("Desk Lamp", "Office", 3999, 0.52, 6),
    ("Notebook Set", "Office", 1299, 0.48, 9),
    ("Insulated Water Bottle", "Lifestyle", 2199, 0.50, 8),
    ("Travel Backpack", "Lifestyle", 6999, 0.58, 6),
    ("Ceramic Mug Set", "Lifestyle", 2499, 0.54, 5),
    ("Yoga Mat", "Lifestyle", 3499, 0.53, 5),
]

REGIONS = [
    ("Punjab", ["Lahore", "Faisalabad", "Rawalpindi", "Multan"], 34),
    ("Sindh", ["Karachi", "Hyderabad", "Sukkur"], 26),
    ("Khyber Pakhtunkhwa", ["Peshawar", "Mardan", "Abbottabad"], 16),
    ("Islamabad Capital Territory", ["Islamabad"], 14),
    ("Balochistan", ["Quetta", "Gwadar"], 10),
]

CHANNELS = [("Online Store", 42), ("Marketplace", 28), ("Retail Store", 20), ("Corporate", 10)]

# Monthly demand index: growth through the year with seasonal peaks.
MONTH_INDEX = [0.82, 0.86, 0.95, 1.00, 1.04, 0.98, 0.94, 1.02, 1.10, 1.16, 1.28, 1.38]

GREEN = "14532D"
GREEN_LIGHT = "E7F2EA"
GREEN_MID = "2E7D4F"
INK = "17202A"
MUTED = "5B6774"
BORDER_GREY = "DDE3E8"
WHITE = "FFFFFF"
AMBER = "FFF4D6"

thin_border = Border(
    left=Side(style="thin", color=BORDER_GREY),
    right=Side(style="thin", color=BORDER_GREY),
    top=Side(style="thin", color=BORDER_GREY),
    bottom=Side(style="thin", color=BORDER_GREY),
)

PKR = '"PKR" #,##0'
PKR_M = '"PKR" #,##0'
PCT = '0.0%'
INT_FMT = '#,##0'


def weighted_choice(rng, items, weight_index=-1):
    total = sum(i[weight_index] for i in items)
    pick = rng.uniform(0, total)
    upto = 0
    for item in items:
        upto += item[weight_index]
        if pick <= upto:
            return item
    return items[-1]


def generate_rows():
    rng = random.Random(SEED)
    rows = []
    order_no = 1001
    for month in range(1, 13):
        # ~58 base transactions/month scaled by seasonal index
        count = round(105 * MONTH_INDEX[month - 1])
        for _ in range(count):
            day = rng.randint(1, 28)
            order_date = date(YEAR, month, day)
            product, category, base_price, cost_ratio, _w = weighted_choice(rng, PRODUCTS, 4)
            region, cities, _rw = weighted_choice(rng, REGIONS, 2)
            city = rng.choice(cities)
            channel = weighted_choice(rng, CHANNELS, 1)[0]
            if channel == "Corporate":
                units = rng.randint(4, 12)
            elif channel == "Retail Store":
                units = rng.randint(1, 5)
            else:
                units = rng.randint(1, 8)
            # Small deterministic price variation (+/- 6%), rounded to nearest rupee.
            unit_price = round(base_price * rng.uniform(0.94, 1.06))
            unit_cost = round(unit_price * cost_ratio * rng.uniform(0.97, 1.03))
            revenue = units * unit_price
            cost = units * unit_cost
            profit = revenue - cost
            rows.append({
                "Order ID": f"ORD-{order_no}",
                "Date": order_date,
                "Region": region,
                "City": city,
                "Channel": channel,
                "Category": category,
                "Product": product,
                "Units Sold": units,
                "Unit Price (PKR)": unit_price,
                "Unit Cost (PKR)": unit_cost,
                "Revenue (PKR)": revenue,
                "Cost (PKR)": cost,
                "Profit (PKR)": profit,
                "Profit Margin": round(profit / revenue, 4) if revenue else 0,
            })
            order_no += 1
    rows.sort(key=lambda r: (r["Date"], r["Order ID"]))
    return rows


def write_csv(rows):
    DATA_CSV.parent.mkdir(parents=True, exist_ok=True)
    fields = list(rows[0].keys())
    with DATA_CSV.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=fields)
        writer.writeheader()
        for r in rows:
            out = dict(r)
            out["Date"] = r["Date"].isoformat()
            writer.writerow(out)


def aggregates(rows):
    agg = {}
    agg["revenue"] = sum(r["Revenue (PKR)"] for r in rows)
    agg["profit"] = sum(r["Profit (PKR)"] for r in rows)
    agg["cost"] = sum(r["Cost (PKR)"] for r in rows)
    agg["orders"] = len(rows)
    agg["units"] = sum(r["Units Sold"] for r in rows)
    agg["aov"] = agg["revenue"] / agg["orders"]
    agg["margin"] = agg["profit"] / agg["revenue"]

    def group(key):
        g = defaultdict(lambda: {"revenue": 0, "profit": 0, "units": 0, "orders": 0})
        for r in rows:
            k = r[key] if not callable(key) else key(r)
            g[k]["revenue"] += r["Revenue (PKR)"]
            g[k]["profit"] += r["Profit (PKR)"]
            g[k]["units"] += r["Units Sold"]
            g[k]["orders"] += 1
        return dict(g)

    agg["by_region"] = group("Region")
    agg["by_category"] = group("Category")
    agg["by_product"] = group("Product")
    agg["by_channel"] = group("Channel")
    agg["by_month"] = group(lambda r: r["Date"].month)
    return agg


def style_header_row(ws, row, cols, fill=GREEN):
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = Font(name="Calibri", bold=True, color=WHITE, size=11)
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border


def title_block(ws, title, subtitle, width_cols=10):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=width_cols)
    c = ws.cell(row=1, column=1, value=title)
    c.font = Font(name="Calibri", bold=True, size=18, color=GREEN)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 28
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=width_cols)
    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = Font(name="Calibri", size=11, color=MUTED, italic=True)
    c2.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 30


def build_workbook(rows, agg):
    wb = Workbook()
    n = len(rows)
    last = n + 1  # Data header row 1

    # ---------------- README sheet ----------------
    ws = wb.active
    ws.title = "README"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 95
    title_block(ws, "Excel Sales Dashboard — Instructions",
                "Fictional demonstration data only. No real company or private data is used in this workbook.", 2)
    info = [
        ("Purpose", "Analyse one year of sample sales to practise business data analysis in Microsoft Excel: KPIs, trends, regional and product performance, and evidence-based recommendations."),
        ("Data warning", "ALL data is synthetic and fictional, generated for learning. Product names are generic, prices are illustrative, and results must not be presented as real business performance."),
        ("Dashboard", "Start here for headline KPIs, charts and top insights. Every KPI is a live formula linked to the Data sheet — change a value in Data and the dashboard updates."),
        ("Data", "The structured Excel Table (SalesData) with filters. Revenue, Cost, Profit and Margin are formula columns. Add rows inside the table and formulas/filters extend."),
        ("Analysis", "Formula-driven summary tables (SUMIFS / COUNTIFS / AVERAGEIFS) for monthly trend and growth, region, category, product and channel performance."),
        ("Insights", "Business insights and recommendations calculated from this dataset, with the supporting numbers."),
        ("PivotTables", "Two genuine native PivotTables (Region x Category, and Channel) built on the Data sheet. Right-click a PivotTable and choose Refresh after changing Data (LibreOffice Calc: right-click > Refresh), or drag fields such as Product or City into Rows/Columns to explore. The Dashboard and Analysis summaries remain formula-driven and update automatically."),
        ("Try it", "Use the Focus Region dropdown on the Dashboard; sort/filter the Data table; check a KPI formula in the formula bar to see how it is calculated."),
        ("Author", "Ahmed Saeed — BBA student, PMAS-AAUR. Developed with AI assistance; requirements and review by Ahmed."),
    ]
    r = 4
    for label, text in info:
        a = ws.cell(row=r, column=1, value=label)
        a.font = Font(name="Calibri", bold=True, color=GREEN)
        a.fill = PatternFill("solid", fgColor=GREEN_LIGHT)
        a.alignment = Alignment(vertical="top", wrap_text=True)
        a.border = thin_border
        b = ws.cell(row=r, column=2, value=text)
        b.font = Font(name="Calibri", size=11, color=INK)
        b.alignment = Alignment(vertical="top", wrap_text=True)
        b.border = thin_border
        ws.row_dimensions[r].height = 42
        r += 1
    ws.sheet_properties.tabColor = GREEN

    # ---------------- Data sheet ----------------
    data = wb.create_sheet("Data")
    headers = list(rows[0].keys())
    data.append(headers)
    style_header_row(data, 1, len(headers))
    data.row_dimensions[1].height = 32
    for row in rows:
        data.append([row[h] for h in headers])
    # Formula columns: K Revenue = H*I, L Cost = H*J, M Profit = K-L, N Margin = M/K
    for i in range(2, last + 1):
        data.cell(row=i, column=11, value=f"=H{i}*I{i}")
        data.cell(row=i, column=12, value=f"=H{i}*J{i}")
        data.cell(row=i, column=13, value=f"=K{i}-L{i}")
        data.cell(row=i, column=14, value=f'=IF(K{i}=0,0,M{i}/K{i})')
        data.cell(row=i, column=2).number_format = "yyyy-mm-dd"
        for col in (9, 10, 11, 12, 13):
            data.cell(row=i, column=col).number_format = PKR
        data.cell(row=i, column=8).number_format = INT_FMT
        data.cell(row=i, column=14).number_format = PCT
    widths = [12, 12, 24, 14, 15, 13, 24, 11, 15, 15, 15, 15, 15, 12]
    for idx, w in enumerate(widths, start=1):
        data.column_dimensions[get_column_letter(idx)].width = w
    table = Table(displayName="SalesData", ref=f"A1:{get_column_letter(len(headers))}{last}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
    data.add_table(table)
    data.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last}"
    data.freeze_panes = "A2"
    data.sheet_properties.pageSetUpPr.fitToPage = True
    data.page_setup.orientation = "landscape"
    data.page_setup.paperSize = data.PAPERSIZE_A4
    data.page_setup.fitToWidth = 1
    data.page_setup.fitToHeight = 0
    data.print_title_rows = "1:1"
    data.sheet_properties.tabColor = GREEN_MID
    # Conditional formatting: highlight low-margin rows' margin cells.
    data.conditional_formatting.add(f"N2:N{last}",
        CellIsRule(operator="lessThan", formula=["0.25"],
                   fill=PatternFill("solid", fgColor=AMBER)))

    # ---------------- Analysis sheet ----------------
    an = wb.create_sheet("Analysis")
    an.sheet_properties.tabColor = GREEN_MID
    title_block(an, "Analysis — formula-driven summary tables",
                "All values are live SUMIFS / COUNTIFS formulas linked to the Data sheet. Fictional demonstration data.", 9)
    for col, w in zip("ABCDEFGHI", [26, 18, 18, 14, 12, 14, 14, 16, 16]):
        an.column_dimensions[col].width = w

    def section_heading(row, text):
        an.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
        c = an.cell(row=row, column=1, value=text)
        c.font = Font(name="Calibri", bold=True, size=13, color=WHITE)
        c.fill = PatternFill("solid", fgColor=GREEN)
        c.alignment = Alignment(vertical="center")
        an.row_dimensions[row].height = 24
        return row + 1

    # Monthly table starting row 5 (heading 4)
    r = section_heading(4, "Monthly trend")
    month_header_row = r
    for c, h in enumerate(["Month", "Revenue (PKR)", "Profit (PKR)", "Orders", "Units", "Growth %"], start=1):
        an.cell(row=r, column=c, value=h)
    style_header_row(an, r, 6, fill=GREEN_MID)
    r += 1
    month_start = r
    month_names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    for m in range(1, 13):
        first = date(YEAR, m, 1)
        nxt = date(YEAR + (m == 12), 1 if m == 12 else m + 1, 1)
        an.cell(row=r, column=1, value=f"{month_names[m-1]} {YEAR}")
        crit = (f'Data!$B$2:$B${last},">="&DATE({first.year},{first.month},1),'
                f'Data!$B$2:$B${last},"<"&DATE({nxt.year},{nxt.month},1)')
        an.cell(row=r, column=2, value=f"=SUMIFS(Data!$K$2:$K${last},{crit})")
        an.cell(row=r, column=3, value=f"=SUMIFS(Data!$M$2:$M${last},{crit})")
        an.cell(row=r, column=4, value=f"=COUNTIFS({crit})")
        an.cell(row=r, column=5, value=f"=SUMIFS(Data!$H$2:$H${last},{crit})")
        if m == 1:
            an.cell(row=r, column=6, value=None)
        else:
            an.cell(row=r, column=6, value=f'=IF(B{r-1}=0,0,B{r}/B{r-1}-1)')
        for c in (2, 3):
            an.cell(row=r, column=c).number_format = PKR
        for c in (4, 5):
            an.cell(row=r, column=c).number_format = INT_FMT
        an.cell(row=r, column=6).number_format = PCT
        for c in range(1, 7):
            an.cell(row=r, column=c).border = thin_border
        r += 1
    month_end = r - 1
    an.cell(row=r, column=1, value="Total").font = Font(bold=True, color=GREEN)
    for c, col in [(2, "B"), (3, "C"), (4, "D"), (5, "E")]:
        cell = an.cell(row=r, column=c, value=f"=SUM({col}{month_start}:{col}{month_end})")
        cell.font = Font(bold=True)
        cell.number_format = PKR if c in (2, 3) else INT_FMT
        cell.border = thin_border
    month_total_row = r
    r += 2

    def group_table(heading, labels, data_col_letter):
        nonlocal r
        r = section_heading(r, heading)
        header = r
        for c, h in enumerate([heading.split(" performance")[0], "Revenue (PKR)", "Profit (PKR)",
                               "Orders", "Units", "Margin", "Revenue share"], start=1):
            an.cell(row=r, column=c, value=h)
        style_header_row(an, r, 7, fill=GREEN_MID)
        r += 1
        start = r
        for label in labels:
            an.cell(row=r, column=1, value=label)
            crit = f'Data!${data_col_letter}$2:${data_col_letter}${last},$A{r}'
            an.cell(row=r, column=2, value=f"=SUMIFS(Data!$K$2:$K${last},{crit})")
            an.cell(row=r, column=3, value=f"=SUMIFS(Data!$M$2:$M${last},{crit})")
            an.cell(row=r, column=4, value=f"=COUNTIF({crit})")
            an.cell(row=r, column=5, value=f"=SUMIFS(Data!$H$2:$H${last},{crit})")
            an.cell(row=r, column=6, value=f'=IF(B{r}=0,0,C{r}/B{r})')
            an.cell(row=r, column=7, value=f'=IF(SUM(Data!$K$2:$K${last})=0,0,B{r}/SUM(Data!$K$2:$K${last}))')
            for c in (2, 3):
                an.cell(row=r, column=c).number_format = PKR
            for c in (4, 5):
                an.cell(row=r, column=c).number_format = INT_FMT
            for c in (6, 7):
                an.cell(row=r, column=c).number_format = PCT
            for c in range(1, 8):
                an.cell(row=r, column=c).border = thin_border
            r += 1
        end = r - 1
        an.conditional_formatting.add(f"B{start}:B{end}",
            DataBarRule(start_type="num", start_value=0,
                        end_type="max", color=GREEN_MID))
        an.conditional_formatting.add(f"F{start}:F{end}",
            ColorScaleRule(start_type="min", start_color="F8D7DA",
                           end_type="max", end_color="D4EDDA"))
        r += 1
        return start, end

    region_labels = [x[0] for x in REGIONS]
    region_start, region_end = group_table("Region performance", region_labels, "C")
    category_labels = ["Electronics", "Office", "Lifestyle"]
    cat_start, cat_end = group_table("Category performance", category_labels, "F")
    product_labels = [p[0] for p in PRODUCTS]
    prod_start, prod_end = group_table("Product performance", product_labels, "G")
    channel_labels = [c[0] for c in CHANNELS]
    chan_start, chan_end = group_table("Channel performance", channel_labels, "E")

    an.freeze_panes = "A4"
    an.sheet_properties.pageSetUpPr.fitToPage = True
    an.page_setup.orientation = "landscape"
    an.page_setup.paperSize = an.PAPERSIZE_A4
    an.page_setup.fitToWidth = 1
    an.page_setup.fitToHeight = 0
    an.print_title_rows = "1:2"

    # ---------------- PivotTables sheet (cached results) ----------------
    # Genuine native PivotTable parts are injected after saving (see
    # add_native_pivottables). The cells written here are the cached
    # PivotTable results, matching the pivot definitions exactly:
    #   PivotTable 1 "RegionCategoryPivot" at A4:C25
    #     Rows: Region (subtotals on top) > Category
    #     Values: Sum of Revenue (PKR), Sum of Profit (PKR)
    #   PivotTable 2 "ChannelPivot" at A29:D34
    #     Rows: Channel
    #     Values: Sum of Revenue, Sum of Profit, Count of Order ID
    # Blank rows 26-27 and 35-36 are buffers: LibreOffice Calc renders an
    # extra "Data" header row for each pivot, expanding it by one row.
    region_order = sorted(agg["by_region"],
                          key=lambda k: agg["by_region"][k]["revenue"], reverse=True)
    category_order = sorted(agg["by_category"],
                            key=lambda k: agg["by_category"][k]["revenue"], reverse=True)
    channel_order = sorted(agg["by_channel"],
                           key=lambda k: agg["by_channel"][k]["revenue"], reverse=True)
    region_category = defaultdict(lambda: {"revenue": 0, "profit": 0})
    for row in rows:
        cell_agg = region_category[(row["Region"], row["Category"])]
        cell_agg["revenue"] += row["Revenue (PKR)"]
        cell_agg["profit"] += row["Profit (PKR)"]

    pv = wb.create_sheet("PivotTables")
    pv.sheet_properties.tabColor = GREEN_MID
    title_block(pv, "PivotTables — native Excel PivotTables",
                "Fictional demonstration data only. These are genuine PivotTables linked to the Data sheet: "
                "right-click and choose Refresh after changing Data, or drag fields (Product, City, Channel...) "
                "into Rows/Columns to explore.", 6)
    pv.row_dimensions[2].height = 42
    for col, w in zip("ABCDEF", [36, 22, 22, 20, 18, 18]):
        pv.column_dimensions[col].width = w

    def pivot_heading(row, text):
        pv.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        c = pv.cell(row=row, column=1, value=text)
        c.font = Font(name="Calibri", bold=True, size=13, color=WHITE)
        c.fill = PatternFill("solid", fgColor=GREEN)
        c.alignment = Alignment(vertical="center")
        pv.row_dimensions[row].height = 24

    def pivot_header(row, labels):
        for c, label in enumerate(labels, start=1):
            cell = pv.cell(row=row, column=c, value=label)
            cell.font = Font(name="Calibri", bold=True, color=WHITE)
            cell.fill = PatternFill("solid", fgColor=GREEN_MID)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border
        pv.row_dimensions[row].height = 30

    def pivot_row(row, label, values, formats, bold=False, indent=0, fill=None, font_color=INK):
        cell = pv.cell(row=row, column=1, value=label)
        cell.font = Font(name="Calibri", bold=bold, color=font_color)
        cell.alignment = Alignment(vertical="center", indent=indent)
        cell.border = thin_border
        if fill:
            cell.fill = PatternFill("solid", fgColor=fill)
        for c, (value, fmt) in enumerate(zip(values, formats), start=2):
            vcell = pv.cell(row=row, column=c, value=value)
            vcell.number_format = fmt
            vcell.font = Font(name="Calibri", bold=bold, color=font_color)
            vcell.border = thin_border
            if fill:
                vcell.fill = PatternFill("solid", fgColor=fill)

    pivot_heading(3, "PivotTable 1 — Revenue and profit by Region and Category (fictional data)")
    pivot_header(4, ["Row Labels", "Sum of Revenue (PKR)", "Sum of Profit (PKR)"])
    r = 5
    for region in region_order:
        reg = agg["by_region"][region]
        pivot_row(r, region, [reg["revenue"], reg["profit"]], [PKR, PKR],
                  bold=True, fill=GREEN_LIGHT, font_color=GREEN)
        r += 1
        for category in category_order:
            rc = region_category[(region, category)]
            pivot_row(r, category, [rc["revenue"], rc["profit"]], [PKR, PKR], indent=1)
            r += 1
    pivot_row(25, "Grand Total", [agg["revenue"], agg["profit"]], [PKR, PKR],
              bold=True, fill=GREEN, font_color=WHITE)
    assert r == 25, f"PivotTable 1 layout drifted: grand total row {r}, expected 25"

    pivot_heading(28, "PivotTable 2 — Revenue, profit and orders by Channel (fictional data)")
    pivot_header(29, ["Row Labels", "Sum of Revenue (PKR)", "Sum of Profit (PKR)",
                      "Count of Order ID"])
    r = 30
    for channel in channel_order:
        ch = agg["by_channel"][channel]
        pivot_row(r, channel, [ch["revenue"], ch["profit"], ch["orders"]],
                  [PKR, PKR, INT_FMT])
        r += 1
    pivot_row(34, "Grand Total", [agg["revenue"], agg["profit"], agg["orders"]],
              [PKR, PKR, INT_FMT], bold=True, fill=GREEN, font_color=WHITE)
    assert r == 34, f"PivotTable 2 layout drifted: grand total row {r}, expected 34"

    notes = [
        "How to refresh: change any value on the Data sheet, then right-click a PivotTable and choose "
        "Refresh (Excel: PivotTable Analyze > Refresh, or Data > Refresh All; LibreOffice Calc: "
        "right-click > Refresh). The cache is set to refresh on load, so totals also update when the "
        "workbook is reopened.",
        f"Data source: Data!$A$1:$N${last} (all {agg['orders']:,} fictional orders). If you add orders "
        "beyond that range, extend the source with PivotTable Analyze > Change Data Source (Excel) "
        "before refreshing. All records are synthetic demonstration data, not real business performance.",
    ]
    r = 37
    for note in notes:
        pv.merge_cells(start_row=r, start_column=1, end_row=r + 1, end_column=6)
        cell = pv.cell(row=r, column=1, value=note)
        cell.font = Font(name="Calibri", size=11, color=MUTED, italic=True)
        cell.alignment = Alignment(vertical="top", wrap_text=True)
        r += 2
    pv.freeze_panes = "A3"
    pv.sheet_properties.pageSetUpPr.fitToPage = True
    pv.page_setup.orientation = "portrait"
    pv.page_setup.paperSize = pv.PAPERSIZE_A4
    pv.page_setup.fitToWidth = 1
    pv.page_setup.fitToHeight = 1
    pv.print_area = "A1:F40"
    pv.print_title_rows = "1:2"

    # ---------------- Insights (computed) ----------------
    top_region = max(agg["by_region"].items(), key=lambda kv: kv[1]["revenue"])
    top_cat = max(agg["by_category"].items(), key=lambda kv: kv[1]["revenue"])
    top_product = max(agg["by_product"].items(), key=lambda kv: kv[1]["revenue"])
    best_margin_product = max(
        ((k, v) for k, v in agg["by_product"].items() if v["orders"] >= 20),
        key=lambda kv: kv[1]["profit"] / kv[1]["revenue"])
    top_channel = max(agg["by_channel"].items(), key=lambda kv: kv[1]["revenue"])
    months = agg["by_month"]
    h1 = sum(months[m]["revenue"] for m in range(1, 7))
    h2 = sum(months[m]["revenue"] for m in range(7, 13))
    dec = months[12]["revenue"]; jan = months[1]["revenue"]
    weakest_region = min(agg["by_region"].items(), key=lambda kv: kv[1]["revenue"])

    def pkr(v): return f"PKR {v:,.0f}"
    def pct(v): return f"{v:.1%}"

    insight_rows = [
        ("Revenue is concentrated regionally",
         f"{top_region[0]} generated {pkr(top_region[1]['revenue'])} "
         f"({pct(top_region[1]['revenue']/agg['revenue'])} of total revenue), while "
         f"{weakest_region[0]} contributed {pkr(weakest_region[1]['revenue'])} "
         f"({pct(weakest_region[1]['revenue']/agg['revenue'])}).",
         "Protect service quality in the leading region and test targeted offers/logistics improvements in the weakest region before expanding range there."),
        ("Category leadership",
         f"{top_cat[0]} is the largest category at {pkr(top_cat[1]['revenue'])} "
         f"({pct(top_cat[1]['revenue']/agg['revenue'])} of revenue) with a "
         f"{pct(top_cat[1]['profit']/top_cat[1]['revenue'])} profit margin.",
         "Prioritise stock availability and promotions in the leading category, but monitor margin so growth does not rely on discounting."),
        ("Hero product",
         f"{top_product[0]} earned the most revenue of any product: {pkr(top_product[1]['revenue'])} "
         f"from {top_product[1]['units']:,} units across {top_product[1]['orders']} orders.",
         "Feature the hero product in bundles and ensure it rarely goes out of stock."),
        ("Margin opportunity",
         f"Among products with at least 20 orders, {best_margin_product[0]} has the strongest margin at "
         f"{pct(best_margin_product[1]['profit']/best_margin_product[1]['revenue'])} "
         f"({pkr(best_margin_product[1]['profit'])} profit).",
         "Increase visibility of high-margin products through recommendations and bundles with hero products."),
        ("Channel mix",
         f"{top_channel[0]} is the largest channel at {pkr(top_channel[1]['revenue'])} "
         f"({pct(top_channel[1]['revenue']/agg['revenue'])} of revenue).",
         "Invest in the leading channel's conversion and fulfilment, and review whether weaker channels need a different product mix."),
        ("Seasonal growth",
         f"Revenue grew from {pkr(jan)} in January to {pkr(dec)} in December "
         f"({pct(dec/jan-1)} higher). Second-half revenue ({pkr(h2)}) exceeded first-half revenue ({pkr(h1)}) by {pct(h2/h1-1)}.",
         "Plan inventory, staffing and marketing earlier for the strongest months shown in the trend, and investigate the mid-year dip for promotional opportunities."),
        ("Overall profitability",
         f"Total revenue was {pkr(agg['revenue'])} and total profit {pkr(agg['profit'])}, "
         f"a {pct(agg['margin'])} margin, from {agg['orders']:,} orders and {agg['units']:,} units. "
         f"Average order value was {pkr(agg['aov'])}.",
         "Use bundles and minimum-order incentives to lift average order value while protecting the current margin."),
    ]

    ins = wb.create_sheet("Insights")
    ins.sheet_properties.tabColor = GREEN
    title_block(ins, "Business insights and recommendations",
                "Calculated from the fictional demonstration dataset in this workbook. Verify against the Analysis sheet formulas.", 3)
    ins.column_dimensions["A"].width = 30
    ins.column_dimensions["B"].width = 68
    ins.column_dimensions["C"].width = 62
    r = 4
    for c, h in enumerate(["Insight", "Evidence (from the data)", "Recommendation"], start=1):
        ins.cell(row=r, column=c, value=h)
    style_header_row(ins, r, 3)
    r += 1
    for title, evidence, rec in insight_rows:
        for c, val in enumerate([title, evidence, rec], start=1):
            cell = ins.cell(row=r, column=c, value=val)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = thin_border
            cell.font = Font(name="Calibri", size=11, bold=(c == 1),
                             color=GREEN if c == 1 else INK)
        ins.row_dimensions[r].height = 62
        r += 1
    ins.freeze_panes = "A5"
    ins.sheet_properties.pageSetUpPr.fitToPage = True
    ins.page_setup.orientation = "landscape"
    ins.page_setup.paperSize = ins.PAPERSIZE_A4
    ins.page_setup.fitToWidth = 1
    ins.page_setup.fitToHeight = 1

    # ---------------- Dashboard ----------------
    dash = wb.create_sheet("Dashboard", 1)  # after README
    dash.sheet_properties.tabColor = GREEN
    dash.sheet_properties.pageSetUpPr.fitToPage = True
    dash.page_setup.orientation = "landscape"
    dash.page_setup.paperSize = dash.PAPERSIZE_A4
    dash.page_setup.fitToWidth = 1
    dash.page_setup.fitToHeight = 1
    dash.print_area = "A1:L42"
    for col in range(1, 13):
        dash.column_dimensions[get_column_letter(col)].width = 14
    dash.column_dimensions["A"].width = 16
    title_block(dash, "Excel Sales Dashboard",
                f"Ahmed Saeed · {YEAR} sample sales performance · Fictional demonstration data — all KPIs are live formulas linked to the Data sheet.", 12)

    kpis = [
        ("Total Revenue", f"=SUM(Data!K2:K{last})", PKR),
        ("Total Profit", f"=SUM(Data!M2:M{last})", PKR),
        ("Orders", f"=COUNTA(Data!A2:A{last})", INT_FMT),
        ("Units Sold", f"=SUM(Data!H2:H{last})", INT_FMT),
        ("Avg Order Value", f"=IFERROR(SUM(Data!K2:K{last})/COUNTA(Data!A2:A{last}),0)", PKR),
        ("Profit Margin", f"=IFERROR(SUM(Data!M2:M{last})/SUM(Data!K2:K{last}),0)", PCT),
    ]
    # KPI cards: each 2 columns wide, rows 4-6
    for i, (label, formula, fmt) in enumerate(kpis):
        c1 = i * 2 + 1
        c2 = c1 + 1
        dash.merge_cells(start_row=4, start_column=c1, end_row=4, end_column=c2)
        lab = dash.cell(row=4, column=c1, value=label.upper())
        lab.font = Font(name="Calibri", bold=True, size=10, color=WHITE)
        lab.fill = PatternFill("solid", fgColor=GREEN)
        lab.alignment = Alignment(horizontal="center", vertical="center")
        dash.merge_cells(start_row=5, start_column=c1, end_row=6, end_column=c2)
        val = dash.cell(row=5, column=c1, value=formula)
        val.font = Font(name="Calibri", bold=True, size=16, color=GREEN)
        val.fill = PatternFill("solid", fgColor=GREEN_LIGHT)
        val.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        val.number_format = fmt
        for rr in (4, 5, 6):
            for cc in (c1, c2):
                dash.cell(row=rr, column=cc).border = thin_border
    dash.row_dimensions[4].height = 20
    dash.row_dimensions[5].height = 24
    dash.row_dimensions[6].height = 10

    # Focus region selector with live formulas
    dash.merge_cells("A8:C8")
    dash.cell(row=8, column=1, value="Focus region (choose):").font = Font(bold=True, color=GREEN)
    dash.merge_cells("D8:F8")
    focus = dash.cell(row=8, column=4, value="Punjab")
    focus.font = Font(bold=True, color=INK)
    focus.fill = PatternFill("solid", fgColor=AMBER)
    focus.alignment = Alignment(horizontal="center")
    focus.border = thin_border
    dv = DataValidation(type="list",
                        formula1='"' + ",".join(region_labels) + '"',
                        allow_blank=False, showDropDown=False)
    dv.prompt = "Choose a region to inspect"
    dv.promptTitle = "Focus region"
    dash.add_data_validation(dv)
    dv.add(focus)
    focus_metrics = [
        ("Region revenue", f"=SUMIF(Data!C2:C{last},$D$8,Data!K2:K{last})", PKR),
        ("Region profit", f"=SUMIF(Data!C2:C{last},$D$8,Data!M2:M{last})", PKR),
        ("Share of revenue", f"=IFERROR(SUMIF(Data!C2:C{last},$D$8,Data!K2:K{last})/SUM(Data!K2:K{last}),0)", PCT),
    ]
    col = 7
    for label, formula, fmt in focus_metrics:
        dash.merge_cells(start_row=8, start_column=col, end_row=8, end_column=col + 1)
        lab = dash.cell(row=8, column=col, value=label)
        lab.font = Font(name="Calibri", size=10, bold=True, color=MUTED)
        lab.alignment = Alignment(horizontal="center")
        # value in row 9 under label
        dash.merge_cells(start_row=9, start_column=col, end_row=9, end_column=col + 1)
        v = dash.cell(row=9, column=col, value=formula)
        v.font = Font(name="Calibri", size=12, bold=True, color=GREEN)
        v.alignment = Alignment(horizontal="center")
        v.number_format = fmt
        col += 2
    dash.merge_cells("A9:F9")
    dash.cell(row=9, column=1, value="Change the yellow cell to update the three region metrics →").font = Font(
        italic=True, size=10, color=MUTED)

    # Charts from Analysis
    line = LineChart()
    line.title = "Monthly revenue trend"
    line.style = 2
    line.height = 7.2
    line.width = 13.5
    line.y_axis.title = "Revenue (PKR)"
    line.x_axis.title = "Month"
    line.y_axis.number_format = '#,##0'
    data_ref = Reference(an, min_col=2, min_row=month_header_row, max_row=month_end)
    cats = Reference(an, min_col=1, min_row=month_start, max_row=month_end)
    line.add_data(data_ref, titles_from_data=True)
    line.set_categories(cats)
    line.series[0].smooth = True
    line.series[0].graphicalProperties.line.solidFill = GREEN
    line.series[0].graphicalProperties.line.width = 32000
    line.legend = None
    dash.add_chart(line, "A11")

    bar_region = BarChart()
    bar_region.type = "col"
    bar_region.title = "Revenue by region"
    bar_region.style = 2
    bar_region.height = 7.2
    bar_region.width = 13.5
    bar_region.y_axis.title = "Revenue (PKR)"
    bar_region.y_axis.number_format = '#,##0'
    bar_region.add_data(Reference(an, min_col=2, min_row=region_start - 1, max_row=region_end),
                        titles_from_data=True)
    bar_region.set_categories(Reference(an, min_col=1, min_row=region_start, max_row=region_end))
    bar_region.series[0].graphicalProperties.solidFill = GREEN_MID
    bar_region.legend = None
    bar_region.shape = 4
    dash.add_chart(bar_region, "G11")

    bar_cat = BarChart()
    bar_cat.type = "bar"
    bar_cat.title = "Revenue by category"
    bar_cat.style = 2
    bar_cat.height = 6.4
    bar_cat.width = 13.5
    bar_cat.x_axis.title = "Revenue (PKR)"
    bar_cat.x_axis.number_format = '#,##0'
    bar_cat.add_data(Reference(an, min_col=2, min_row=cat_start - 1, max_row=cat_end),
                     titles_from_data=True)
    bar_cat.set_categories(Reference(an, min_col=1, min_row=cat_start, max_row=cat_end))
    bar_cat.series[0].graphicalProperties.solidFill = GREEN
    bar_cat.legend = None
    dash.add_chart(bar_cat, "A27")

    # Top insights box beside category chart
    dash.merge_cells("G27:L27")
    h = dash.cell(row=27, column=7, value="Top insights (see Insights sheet for detail)")
    h.font = Font(bold=True, size=12, color=WHITE)
    h.fill = PatternFill("solid", fgColor=GREEN)
    h.alignment = Alignment(vertical="center")
    dash.row_dimensions[27].height = 24
    bullets = [
        f"• {top_region[0]} leads with {pct(top_region[1]['revenue']/agg['revenue'])} of revenue ({pkr(top_region[1]['revenue'])}).",
        f"• {top_cat[0]} is the largest category ({pct(top_cat[1]['revenue']/agg['revenue'])} of revenue).",
        f"• {top_product[0]} is the hero product at {pkr(top_product[1]['revenue'])} revenue.",
        f"• {top_channel[0]} drives {pct(top_channel[1]['revenue']/agg['revenue'])} of revenue.",
        f"• December revenue was {pct(dec/jan-1)} higher than January, with a mid-year dip to investigate.",
        f"• Overall margin {pct(agg['margin'])}; average order value {pkr(agg['aov'])}.",
    ]
    r = 28
    for b in bullets:
        dash.merge_cells(start_row=r, start_column=7, end_row=r + 1, end_column=12)
        cell = dash.cell(row=r, column=7, value=b)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        cell.font = Font(name="Calibri", size=11, color=INK)
        cell.fill = PatternFill("solid", fgColor=GREEN_LIGHT if r % 2 == 0 else WHITE)
        r += 2

    dash.freeze_panes = "A3"
    dash.sheet_properties.pageSetUpPr.fitToPage = True

    # Order: README, Dashboard, Data, Analysis, PivotTables, Insights;
    # set active sheet to Dashboard.
    wb.active = wb.index(dash)
    wb.properties.creator = "Ahmed Saeed"
    wb.properties.title = "Excel Sales Dashboard (fictional demonstration data)"
    wb.properties.description = ("Formula-driven sales dashboard with native PivotTables, "
                                 "built with synthetic fictional data for learning.")
    wb.save(WORKBOOK)
    add_native_pivottables(rows, agg)
    return insight_rows


# ---------------------------------------------------------------------------
# Native PivotTable injection
#
# openpyxl/xlsxwriter cannot create PivotTables, so the parts below are
# constructed directly following ECMA-376 (SpreadsheetML pivot cache/table)
# and the structure LibreOffice Calc itself exports. Verified locally:
# LibreOffice imports the result as real DataPilot tables, renders it,
# round-trips the pivot parts, and refresh updates totals after a source
# data change. One shared cache (all 14 Data columns, refreshOnLoad) feeds
# both PivotTables on the PivotTables sheet.
# ---------------------------------------------------------------------------

_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_RELNS = "http://schemas.openxmlformats.org/package/2006/relationships"
_CTNS = "http://schemas.openxmlformats.org/package/2006/content-types"

# (header, kind) for each Data column, in sheet order.
_PIVOT_FIELDS = [
    ("Order ID", "string"),
    ("Date", "date"),
    ("Region", "string"),
    ("City", "string"),
    ("Channel", "string"),
    ("Category", "string"),
    ("Product", "string"),
    ("Units Sold", "integer"),
    ("Unit Price (PKR)", "integer"),
    ("Unit Cost (PKR)", "integer"),
    ("Revenue (PKR)", "integer"),
    ("Cost (PKR)", "integer"),
    ("Profit (PKR)", "integer"),
    ("Profit Margin", "number"),
]
_FIELD_INDEX = {name: i for i, (name, _kind) in enumerate(_PIVOT_FIELDS)}


def _rels_xml(items):
    body = "".join(
        f'<Relationship Id="{rid}" Type="{rtype}" Target="{target}"/>'
        for rid, rtype, target in items)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<Relationships xmlns="{_RELNS}">{body}</Relationships>')


def _shared_items(rows, agg):
    """Unique values per string/date field, in display order.

    Region/Category/Channel follow revenue order (matching the cached
    PivotTable layout); other strings are alphabetical, dates chronological.
    Numeric fields use empty sharedItems with min/max and <n> records,
    exactly as Excel writes them.
    """
    revenue_order = {
        "Region": sorted(agg["by_region"],
                         key=lambda k: agg["by_region"][k]["revenue"], reverse=True),
        "Category": sorted(agg["by_category"],
                           key=lambda k: agg["by_category"][k]["revenue"], reverse=True),
        "Channel": sorted(agg["by_channel"],
                          key=lambda k: agg["by_channel"][k]["revenue"], reverse=True),
    }
    shared = {}
    for name, kind in _PIVOT_FIELDS:
        if kind == "string":
            shared[name] = revenue_order.get(
                name, sorted({row[name] for row in rows}))
        elif kind == "date":
            shared[name] = sorted({row[name] for row in rows})
    return shared


def _cache_definition_xml(rows, agg, shared, fmt_ids):
    last = len(rows) + 1
    field_fmt = {
        "Date": fmt_ids.get("yyyy-mm-dd", 0),
        "Units Sold": 3,  # built-in #,##0
        "Profit Margin": fmt_ids.get("0.0%", 0),
    }
    for name in ("Unit Price (PKR)", "Unit Cost (PKR)", "Revenue (PKR)",
                 "Cost (PKR)", "Profit (PKR)"):
        field_fmt[name] = fmt_ids.get('"PKR" #,##0', 0)

    parts = []
    for name, kind in _PIVOT_FIELDS:
        num_fmt = field_fmt.get(name, 0)
        if kind == "string":
            items = "".join(
                f'<s v="{xml_escape(value, {chr(34): "&quot;"})}"/>'
                for value in shared[name])
            shared_xml = (
                '<sharedItems containsSemiMixedTypes="0" containsString="1" '
                'containsNumber="0" containsInteger="0" '
                f'count="{len(shared[name])}">{items}</sharedItems>')
        elif kind == "date":
            items = "".join(
                f'<d v="{value.isoformat()}T00:00:00"/>' for value in shared[name])
            shared_xml = (
                '<sharedItems containsSemiMixedTypes="0" containsString="0" '
                'containsNumber="0" containsDate="1" containsInteger="0" '
                f'minDate="{shared[name][0].isoformat()}T00:00:00" '
                f'maxDate="{shared[name][-1].isoformat()}T00:00:00" '
                f'count="{len(shared[name])}">{items}</sharedItems>')
        else:
            values = [row[name] for row in rows]
            integer = "1" if kind == "integer" else "0"
            shared_xml = (
                '<sharedItems containsSemiMixedTypes="0" containsString="0" '
                f'containsNumber="1" containsInteger="{integer}" '
                f'minValue="{min(values)}" maxValue="{max(values)}"/>')
        parts.append(
            f'<cacheField name="{xml_escape(name, {chr(34): "&quot;"})}" '
            f'numFmtId="{num_fmt}">{shared_xml}</cacheField>')

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<pivotCacheDefinition xmlns="{_NS}" xmlns:r="{_RNS}" r:id="rId1" '
        'refreshedBy="Ahmed Saeed" refreshOnLoad="1" '
        f'recordCount="{len(rows)}" createdVersion="6" refreshedVersion="6" '
        'minRefreshableVersion="3">'
        '<cacheSource type="worksheet">'
        f'<worksheetSource ref="A1:N{last}" sheet="Data"/>'
        '</cacheSource>'
        f'<cacheFields count="{len(_PIVOT_FIELDS)}">{"".join(parts)}</cacheFields>'
        '</pivotCacheDefinition>')


def _cache_records_xml(rows, shared):
    index = {name: {value: i for i, value in enumerate(values)}
             for name, values in shared.items()}
    records = []
    for row in rows:
        cells = []
        for name, kind in _PIVOT_FIELDS:
            if kind in ("string", "date"):
                cells.append(f'<x v="{index[name][row[name]]}"/>')
            else:
                cells.append(f'<n v="{row[name]}"/>')
        records.append(f'<r>{"".join(cells)}</r>')
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<pivotCacheRecords xmlns="{_NS}" xmlns:r="{_RNS}" count="{len(rows)}">'
        f'{"".join(records)}</pivotCacheRecords>')


def _pivot_table_xml(name, location_ref, row_fields, data_fields, shared, fmt_ids):
    """row_fields: [(field name, default_subtotal, subtotal_top), ...]
    data_fields: [(display name, source field name, subtotal, num_fmt_id), ...]
    """
    row_field_names = {field for field, _sub, _top in row_fields}
    data_field_names = {field for _disp, field, _sub, _fmt in data_fields}
    pivot_fields = []
    for field_name, _kind in _PIVOT_FIELDS:
        if field_name in row_field_names:
            _f, default_subtotal, subtotal_top = next(
                rf for rf in row_fields if rf[0] == field_name)
            items = "".join(f'<item x="{i}"/>' for i in range(len(shared[field_name])))
            items += '<item t="default"/>'
            pivot_fields.append(
                f'<pivotField axis="axisRow" sortType="manual" showAll="0" '
                f'defaultSubtotal="{default_subtotal}" subtotalTop="{subtotal_top}">'
                f'<items count="{len(shared[field_name]) + 1}">{items}</items>'
                '</pivotField>')
        elif field_name in data_field_names:
            pivot_fields.append(
                '<pivotField dataField="1" showAll="0" defaultSubtotal="0">'
                '<items count="1"><item t="default"/></items></pivotField>')
        else:
            pivot_fields.append(
                '<pivotField showAll="0" defaultSubtotal="0">'
                '<items count="1"><item t="default"/></items></pivotField>')

    row_fields_xml = "".join(
        f'<field x="{_FIELD_INDEX[field]}"/>' for field, _s, _t in row_fields)
    data_fields_xml = "".join(
        f'<dataField name="{xml_escape(display, {chr(34): "&quot;"})}" '
        f'fld="{_FIELD_INDEX[field]}" subtotal="{subtotal}" showDataAs="normal" '
        f'baseField="0" baseItem="0" numFmtId="{num_fmt}"/>'
        for display, field, subtotal, num_fmt in data_fields)

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<pivotTableDefinition xmlns="{_NS}" name="{name}" cacheId="0" '
        'dataCaption="Values" rowGrandTotals="1" colGrandTotals="1" '
        'showDrill="0" useAutoFormatting="0" itemPrintTitles="1" '
        'createdVersion="6" updatedVersion="6" minRefreshableVersion="3" '
        'indent="1" outline="1" outlineData="1" compact="1" compactData="1" '
        'applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" '
        'applyPatternFormats="0" applyAlignmentFormats="0" '
        'applyWidthHeightFormats="0">'
        f'<location ref="{location_ref}" firstHeaderRow="1" firstDataRow="2" '
        'firstDataCol="1"/>'
        f'<pivotFields count="{len(_PIVOT_FIELDS)}">{"".join(pivot_fields)}</pivotFields>'
        f'<rowFields count="{len(row_fields)}">{row_fields_xml}</rowFields>'
        '<colFields count="1"><field x="-2"/></colFields>'
        f'<dataFields count="{len(data_fields)}">{data_fields_xml}</dataFields>'
        '<pivotTableStyleInfo name="PivotStyleMedium9" showRowHeaders="1" '
        'showColHeaders="1" showRowStripes="0" showColStripes="0" '
        'showLastColumn="0"/>'
        '</pivotTableDefinition>')


def add_native_pivottables(rows, agg):
    """Inject pivot cache/table parts into the saved workbook package."""
    ET.register_namespace("", _NS)
    ET.register_namespace("r", _RNS)
    shared = _shared_items(rows, agg)

    with zipfile.ZipFile(WORKBOOK) as zin:
        names = zin.namelist()
        contents = {name: zin.read(name) for name in names}
        infos = {info.filename: info for info in zin.infolist()}

    # Number-format ids actually present in this workbook's styles.
    styles = ET.fromstring(contents["xl/styles.xml"])
    fmt_ids = {}
    num_fmts = styles.find(f"{{{_NS}}}numFmts")
    if num_fmts is not None:
        for num_fmt in num_fmts:
            fmt_ids[num_fmt.get("formatCode")] = int(num_fmt.get("numFmtId"))
    pkr_fmt = fmt_ids.get('"PKR" #,##0', 0)

    # Locate the PivotTables worksheet part via workbook relationships.
    workbook = ET.fromstring(contents["xl/workbook.xml"])
    workbook_rels = ET.fromstring(contents["xl/_rels/workbook.xml.rels"])
    rel_targets = {rel.get("Id"): rel.get("Target") for rel in workbook_rels}
    pivot_sheet_part = None
    for sheet in workbook.find(f"{{{_NS}}}sheets"):
        if sheet.get("name") == "PivotTables":
            target = rel_targets[sheet.get(f"{{{_RNS}}}id")]
            pivot_sheet_part = target.lstrip("/")
            if not pivot_sheet_part.startswith("xl/"):
                pivot_sheet_part = "xl/" + pivot_sheet_part
    assert pivot_sheet_part, "PivotTables sheet not found in workbook"
    sheet_rels_part = (pivot_sheet_part.replace("xl/worksheets/",
                                                "xl/worksheets/_rels/") + ".rels")
    assert sheet_rels_part not in contents, (
        f"{sheet_rels_part} already exists; merge pivot rels instead of replacing")

    # Register the cache in workbook.xml (before calcPr) and workbook rels.
    max_rid = max(int(rel.get("Id")[3:]) for rel in workbook_rels)
    cache_rid = f"rId{max_rid + 1}"
    pivot_caches = ET.Element(f"{{{_NS}}}pivotCaches")
    ET.SubElement(pivot_caches, f"{{{_NS}}}pivotCache",
                  {"cacheId": "0", f"{{{_RNS}}}id": cache_rid})
    child_tags = [child.tag for child in workbook]
    insert_at = (child_tags.index(f"{{{_NS}}}calcPr")
                 if f"{{{_NS}}}calcPr" in child_tags else len(child_tags))
    workbook.insert(insert_at, pivot_caches)
    ET.SubElement(workbook_rels, f"{{{_RELNS}}}Relationship",
                  {"Id": cache_rid, "Type": f"{_RNS}/pivotCacheDefinition",
                   "Target": "pivotCache/pivotCacheDefinition1.xml"})

    content_types = ET.fromstring(contents["[Content_Types].xml"])
    for part, ctype in [
        ("/xl/pivotTables/pivotTable1.xml",
         "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"),
        ("/xl/pivotTables/pivotTable2.xml",
         "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"),
        ("/xl/pivotCache/pivotCacheDefinition1.xml",
         "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"),
        ("/xl/pivotCache/pivotCacheRecords1.xml",
         "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"),
    ]:
        ET.SubElement(content_types, f"{{{_CTNS}}}Override",
                      {"PartName": part, "ContentType": ctype})

    new_parts = {
        "xl/pivotCache/pivotCacheDefinition1.xml":
            _cache_definition_xml(rows, agg, shared, fmt_ids),
        "xl/pivotCache/pivotCacheRecords1.xml":
            _cache_records_xml(rows, shared),
        "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels":
            _rels_xml([("rId1", f"{_RNS}/pivotCacheRecords",
                        "pivotCacheRecords1.xml")]),
        "xl/pivotTables/pivotTable1.xml": _pivot_table_xml(
            "RegionCategoryPivot", "A4:C25",
            [("Region", 1, 1), ("Category", 0, 0)],
            [("Sum of Revenue (PKR)", "Revenue (PKR)", "sum", pkr_fmt),
             ("Sum of Profit (PKR)", "Profit (PKR)", "sum", pkr_fmt)],
            shared, fmt_ids),
        "xl/pivotTables/pivotTable2.xml": _pivot_table_xml(
            "ChannelPivot", "A29:D34",
            [("Channel", 0, 0)],
            [("Sum of Revenue (PKR)", "Revenue (PKR)", "sum", pkr_fmt),
             ("Sum of Profit (PKR)", "Profit (PKR)", "sum", pkr_fmt),
             ("Count of Order ID", "Order ID", "count", 3)],
            shared, fmt_ids),
        "xl/pivotTables/_rels/pivotTable1.xml.rels":
            _rels_xml([("rId1", f"{_RNS}/pivotCacheDefinition",
                        "../pivotCache/pivotCacheDefinition1.xml")]),
        "xl/pivotTables/_rels/pivotTable2.xml.rels":
            _rels_xml([("rId1", f"{_RNS}/pivotCacheDefinition",
                        "../pivotCache/pivotCacheDefinition1.xml")]),
        sheet_rels_part: _rels_xml([
            ("rId1", f"{_RNS}/pivotTable", "../pivotTables/pivotTable1.xml"),
            ("rId2", f"{_RNS}/pivotTable", "../pivotTables/pivotTable2.xml"),
        ]),
    }
    modified = {
        "xl/workbook.xml": ET.tostring(workbook, xml_declaration=True,
                                       encoding="UTF-8"),
        "xl/_rels/workbook.xml.rels": ET.tostring(workbook_rels,
                                                  xml_declaration=True,
                                                  encoding="UTF-8"),
        "[Content_Types].xml": ET.tostring(content_types, xml_declaration=True,
                                           encoding="UTF-8"),
    }

    tmp_path = WORKBOOK.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name in names:
            zout.writestr(infos[name], modified.get(name, contents[name]))
        for name, data in new_parts.items():
            zout.writestr(name, data)
    tmp_path.replace(WORKBOOK)


def main():
    rows = generate_rows()
    write_csv(rows)
    agg = aggregates(rows)
    build_workbook(rows, agg)
    print(f"rows={agg['orders']} units={agg['units']}")
    print(f"revenue={agg['revenue']} profit={agg['profit']} aov={agg['aov']:.2f} margin={agg['margin']:.4f}")
    for name in ("by_region", "by_category", "by_channel"):
        print(name, {k: v["revenue"] for k, v in agg[name].items()})
    print("by_month", {k: agg["by_month"][k]["revenue"] for k in sorted(agg["by_month"])})
    print(f"csv={DATA_CSV}")
    print(f"workbook={WORKBOOK}")


if __name__ == "__main__":
    main()
