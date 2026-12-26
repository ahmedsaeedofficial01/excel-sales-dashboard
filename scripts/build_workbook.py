#!/usr/bin/env python3
"""Build the Excel Sales Dashboard project.

Generates a deterministic, fictional sales dataset and a formula-driven
Excel workbook. No real company or private data is used.
"""
import csv
import random
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path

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
        ("PivotTables", "The Data table is PivotTable-ready: select any cell in SalesData, then Insert > PivotTable to explore interactively (for example Region in Rows, Revenue in Values). The built-in summaries use formulas so they update automatically and open identically in Excel and LibreOffice."),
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

    # Order: README, Dashboard, Data, Analysis, Insights (already), set active Dashboard
    wb.active = wb.index(dash)
    wb.properties.creator = "Ahmed Saeed"
    wb.properties.title = "Excel Sales Dashboard (fictional demonstration data)"
    wb.properties.description = "Formula-driven sales dashboard built with synthetic fictional data for learning."
    wb.save(WORKBOOK)
    return insight_rows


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
