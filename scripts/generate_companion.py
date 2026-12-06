from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "Project Files" / "Retail_Sales_Analysis_Companion.xlsx"
OUT.parent.mkdir(parents=True, exist_ok=True)

NAVY = "17324D"
BLUE = "246B9E"
TEAL = "20A39E"
PALE = "EAF3F8"
LIGHT = "F5F8FA"
WHITE = "FFFFFF"
INK = "243746"
MUTED = "5B6B78"
GOLD = "D69E2E"

wb = Workbook()
ws0 = wb.active
ws0.title = "Overview"


def setup_sheet(ws, widths=None, freeze="A4"):
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = freeze
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.outlinePr.summaryBelow = True
    if widths:
        for col, width in widths.items():
            ws.column_dimensions[col].width = width
    ws.sheet_view.zoomScale = 90


def title(ws, text, subtitle=None, end_col=6):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
    c = ws.cell(1, 1, text)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.font = Font(name="Aptos Display", size=18, bold=True, color=WHITE)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 34
    if subtitle:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=end_col)
        c = ws.cell(2, 1, subtitle)
        c.font = Font(name="Aptos", size=10, italic=True, color=MUTED)
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[2].height = 32


def header_row(ws, row, ncols):
    for col in range(1, ncols + 1):
        c = ws.cell(row, col)
        c.fill = PatternFill("solid", fgColor=BLUE)
        c.font = Font(name="Aptos", size=10, bold=True, color=WHITE)
        c.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[row].height = 25


def data_style(ws, min_row, max_row, min_col, max_col):
    for r in range(min_row, max_row + 1):
        for col in range(min_col, max_col + 1):
            c = ws.cell(r, col)
            c.font = Font(name="Aptos", size=10, color=INK)
            c.alignment = Alignment(vertical="top", wrap_text=True)
            c.fill = PatternFill("solid", fgColor=WHITE if r % 2 else LIGHT)
            c.border = Border(bottom=Side(style="hair", color="D7E1E8"))


def add_table(ws, display_name, ref):
    tab = Table(displayName=display_name, ref=ref)
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False,
                                        showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    ws.add_table(tab)

# Overview
ws = ws0
setup_sheet(ws, {"A": 27, "B": 78}, "A4")
title(ws, "Retail Sales Performance Analysis", "Documentation-based Excel companion | Microsoft Excel • Power Query • Power Pivot", 2)
ws["A4"] = "Scope"
ws["B4"] = ("This workbook organises only aggregate figures, methods and findings explicitly reported in the source article. "
             "It does not contain the transaction-level dataset or recreate the original refreshable Data Model, PivotTables or slicers.")
ws["A5"] = "Source"
ws["B5"] = "From Raw Retail Transactions to Business Intelligence: An End-to-End Sales Performance Analysis Using Excel and Power Query — Ayoola Onilude, Medium."
ws["A6"] = "Article URL"
ws["B6"] = "Open the original Medium article"
ws["A7"] = "Dataset coverage"
ws["B7"] = "Original data: 250 transaction records across 2024 and 2025 and five countries. The article reports 246 records after four duplicate transactions were removed."
ws["A8"] = "Workbook note"
ws["B8"] = "Some published results are explicitly approximate. Their notes preserve that precision; no missing transaction rows or unreported categories have been generated."
ws["A9"] = "How to use"
ws["B9"] = "Review the KPI Summary and reported findings sheets. Process & Model and Measures document the workflow and measure definitions described in the article."
for r in range(4, 10):
    ws.cell(r, 1).font = Font(name="Aptos", size=10, bold=True, color=NAVY)
    ws.cell(r, 1).fill = PatternFill("solid", fgColor=PALE)
    ws.cell(r, 1).alignment = Alignment(vertical="top", wrap_text=True)
    ws.cell(r, 2).font = Font(name="Aptos", size=10, color=INK)
    ws.cell(r, 2).alignment = Alignment(vertical="top", wrap_text=True)
    ws.cell(r, 2).fill = PatternFill("solid", fgColor=WHITE if r % 2 else LIGHT)
    ws.row_dimensions[r].height = 46 if r in (4, 5, 6, 7, 8, 9) else 32
ws["B6"].hyperlink = "https://medium.com/@haryohorlaoni/from-raw-retail-transactions-to-business-intelligence-an-end-to-end-sales-performance-analysis-a5b184b8779a"
ws["B6"].style = "Hyperlink"
ws.merge_cells("A12:B12")
ws["A12"] = "Portfolio-use limitation"
ws["A12"].font = Font(name="Aptos", size=11, bold=True, color=WHITE)
ws["A12"].fill = PatternFill("solid", fgColor=TEAL)
ws.row_dimensions[12].height = 24
ws.merge_cells("A13:B14")
ws["A13"] = ("This is a curated documentation companion—not the original Excel project file. Because the source article does not provide the raw workbook or transaction rows, "
             "this file does not claim to reproduce source-level calculations or an interactive dashboard.")
ws["A13"].font = Font(name="Aptos", size=10, color=INK)
ws["A13"].alignment = Alignment(wrap_text=True, vertical="center")
ws["A13"].fill = PatternFill("solid", fgColor=PALE)
ws.row_dimensions[13].height = 36
ws.row_dimensions[14].height = 36

# KPI Summary
ws = wb.create_sheet("KPI Summary")
setup_sheet(ws, {"A": 34, "B": 22, "C": 70}, "A4")
title(ws, "Published KPI Summary", "Values reported in the source article; currency is shown as reported.", 3)
ws.append([])
rows = [
    ["Metric", "Reported value", "Context"],
    ["Total Revenue", 49134250, "The article defines this as revenue after discounts."],
    ["Previous Year Revenue", 23340000, "Reported as $23.34 million; shown here as the equivalent numeric value."],
    ["Total Transactions", 246, "Cleaned transaction count after four duplicate rows were removed from 250 original records."],
    ["Total Quantity Sold", 4805, "Boxes."],
]
for row in rows: ws.append(row)
header_row(ws, 4, 3)
data_style(ws, 5, 8, 1, 3)
for r in (5, 6): ws.cell(r, 2).number_format = '"$"#,##0'
ws.cell(7, 2).number_format = '#,##0'
ws.cell(8, 2).number_format = '#,##0'
add_table(ws, "KPITable", "A4:C8")

# Product findings
ws = wb.create_sheet("Product Findings")
setup_sheet(ws, {"A": 30, "B": 26, "C": 30, "D": 62}, "A4")
title(ws, "Product Findings", "Revenue and unit volume are separate measures in the reported analysis.", 4)
ws.append([])
for row in [
    ["Product", "Reported measure", "Value", "Source note"],
    ["Dangote Sugar 50kg", "Highest revenue", 11528250, "Reported as approximately 23% of total revenue."],
    ["Bournvita 500g", "Highest volume (boxes)", 465, "Highest-volume product, not the highest-revenue product."],
    ["Dangote Sugar 50kg", "Volume (boxes)", 420, "Among the five products listed by volume."],
    ["Peak Milk 400g", "Volume (boxes)", 365, "Among the five products listed by volume."],
    ["Power Oil 5L", "Volume (boxes)", 325, "Among the five products listed by volume."],
    ["Ariel Detergent 1kg", "Volume (boxes)", 305, "Among the five products listed by volume."],
]: ws.append(row)
header_row(ws, 4, 4); data_style(ws, 5, 10, 1, 4)
ws["C5"].number_format = '"$"#,##0'
add_table(ws, "ProductFindingsTable", "A4:D10")
chart = BarChart(); chart.type = "bar"; chart.style = 10
chart.title = "Reported top products by sales volume"; chart.y_axis.title = "Product"; chart.x_axis.title = "Boxes sold"
chart.add_data(Reference(ws, min_col=3, min_row=6, max_row=10), titles_from_data=False)
chart.set_categories(Reference(ws, min_col=1, min_row=6, max_row=10))
chart.height = 7.2; chart.width = 14; chart.legend = None
ws.add_chart(chart, "F4")

# Country findings
ws = wb.create_sheet("Country Findings")
setup_sheet(ws, {"A": 25, "B": 28, "C": 24, "D": 58}, "A4")
title(ws, "Geographic Findings", "Country revenue figures are copied at the precision stated in the article.", 4)
ws.append([])
for row in [
    ["Country", "Reported revenue (USD)", "Precision", "Context"],
    ["India", 13866125, "Reported figure", "Highest-revenue country; approximately 28% of total revenue."],
    ["South Africa", 10100000, "Approximate", "Reported as approximately $10.1 million."],
    ["United Kingdom", 8600000, "Approximate", "Reported as approximately $8.6 million."],
    ["Nigeria", 7900000, "Approximate", "Reported as approximately $7.9 million; lowest among the reported countries."],
]: ws.append(row)
header_row(ws, 4, 4); data_style(ws, 5, 8, 1, 4)
for r in range(5, 9): ws.cell(r, 2).number_format = '"$"#,##0'
add_table(ws, "CountryFindingsTable", "A4:D8")
chart = BarChart(); chart.type = "bar"; chart.style = 11
chart.title = "Reported country revenue (approximate where noted)"; chart.y_axis.title = "Country"; chart.x_axis.title = "USD"
chart.add_data(Reference(ws, min_col=2, min_row=4, max_row=8), titles_from_data=True)
chart.set_categories(Reference(ws, min_col=1, min_row=5, max_row=8))
chart.height = 7.2; chart.width = 14; chart.legend = None
ws.add_chart(chart, "F4")

# Payment
ws = wb.create_sheet("Payment Methods")
setup_sheet(ws, {"A": 24, "B": 22, "C": 58}, "A4")
title(ws, "Payment Method Transactions", "The source reports 246 cleaned transactions; category counts below sum to that total.", 3)
ws.append([])
for row in [
    ["Payment method", "Transactions", "Source note"],
    ["Transfer", 67, "Most frequently selected method; about 27% of transactions."],
    ["POS", 66, "Second-highest count."],
    ["Credit", 57, "Reported transaction count."],
    ["Cash", 56, "Reported transaction count."],
]: ws.append(row)
header_row(ws, 4, 3); data_style(ws, 5, 8, 1, 3)
add_table(ws, "PaymentTable", "A4:C8")
chart = BarChart(); chart.type = "bar"; chart.style = 10
chart.title = "Transactions by payment method"; chart.y_axis.title = "Payment method"; chart.x_axis.title = "Transactions"
chart.add_data(Reference(ws, min_col=2, min_row=4, max_row=8), titles_from_data=True)
chart.set_categories(Reference(ws, min_col=1, min_row=5, max_row=8))
chart.height = 6.8; chart.width = 13; chart.legend = None
ws.add_chart(chart, "E4")

# Salesperson
ws = wb.create_sheet("Salesperson Findings")
setup_sheet(ws, {"A": 28, "B": 29, "C": 26, "D": 62}, "A4")
title(ws, "Salesperson Findings", "Only the highest and lowest revenue examples stated in the article are included.", 4)
ws.append([])
for row in [
    ["Salesperson", "Position", "Reported revenue (USD)", "Precision and context"],
    ["John Smith", "Highest reported", 4560500, "Reported figure; approximately 9.3% of total revenue."],
    ["Aisha Mohammed", "Lowest reported", 2060000, "Approximately $2.06 million; source says the top-to-bottom gap was about 2.2×."],
]: ws.append(row)
header_row(ws, 4, 4); data_style(ws, 5, 6, 1, 4)
for r in range(5, 7): ws.cell(r, 3).number_format = '"$"#,##0'
add_table(ws, "SalespersonTable", "A4:D6")

# Monthly
ws = wb.create_sheet("Monthly Findings")
setup_sheet(ws, {"A": 30, "B": 32, "C": 66}, "A4")
title(ws, "Monthly Revenue Findings", "Values are approximate as reported; the Q4 total covers October to December.", 3)
ws.append([])
for row in [
    ["Period", "Reported revenue (USD)", "Source note"],
    ["February", 6700000, "Strongest month; approximately $6.7 million."],
    ["August", 6000000, "Second-strongest month; approximately $6.0 million."],
    ["October–December (Q4)", 5600000, "Approximately $5.6 million collectively, or 11.4% of total revenue."],
]: ws.append(row)
header_row(ws, 4, 3); data_style(ws, 5, 7, 1, 3)
for r in range(5, 8): ws.cell(r, 2).number_format = '"$"#,##0'
add_table(ws, "MonthlyFindingsTable", "A4:C7")

# Process/model
ws = wb.create_sheet("Process & Model")
setup_sheet(ws, {"A": 29, "B": 68, "C": 68}, "A4")
title(ws, "Preparation and Data Model", "Process summarized from the project article; this workbook does not include the underlying tables.", 3)
ws.append([])
for row in [
    ["Stage", "Documented process", "Reported structure / result"],
    ["Source tables", "SalesPerson; Products; Location; Retail_Sales.", "250 original retail transaction records across 2024 and 2025; five countries."],
    ["Text cleaning", "Trim and Clean; Capitalize Each Word; standardize country, product category, product and salesperson labels.", "Examples include nigeria/Nigeria, UK/United Kingdom, and Drink/Beverages."],
    ["Type & deduplication", "Assign date and numeric data types; remove duplicate transactions.", "Four duplicates removed; final Retail_Sales table reported as 246 rows."],
    ["Merge", "Left Outer Join of Retail_Sales with Products on product name.", "Article states the merge adds Cost per box and Category fields."],
    ["Data model", "Star schema with Retail_Sales as central fact table.", "One-to-many links to SalesPerson, Products, Location, and Calendar."],
    ["Calendar", "Created in Power Pivot and related to transaction Date.", "731 daily records; includes Year, Month Number, Month, MMM-YYYY, and Day of Week."],
    ["Dashboard", "PivotTables, KPI cards, charts, and slicers.", "Reported slicers: Year, Payment Method, and Sales Channel."],
]: ws.append(row)
header_row(ws, 4, 3); data_style(ws, 5, 11, 1, 3)
add_table(ws, "ProcessTable", "A4:C11")

# Measures
ws = wb.create_sheet("Measures")
setup_sheet(ws, {"A": 33, "B": 76, "C": 58}, "A4")
title(ws, "Documented DAX Measures", "Formula text is transcribed from the article; no measures are recalculated here.", 3)
ws.append([])
for row in [
    ["Measure", "DAX as documented", "Description"],
    ["Total Revenue", "Total Revenue = SUM(Retail_Sales[Actual Revenue])", "Revenue after discounts across the selected records."],
    ["Total Quantity Sold", "Total Quantity Sold = SUM(Retail_Sales[Quantity])", "Total boxes sold."],
    ["Total Transactions", "Total Transactions = COUNT(Retail_Sales[Sale_ID])", "Count of recorded sales transactions."],
    ["Previous Year Revenue", "Previous Year Revenue = CALCULATE([Total Revenue], SAMEPERIODLASTYEAR(Calendar[Date]))", "Revenue for the corresponding period in the previous year."],
]: ws.append(row)
header_row(ws, 4, 3); data_style(ws, 5, 8, 1, 3)
add_table(ws, "MeasuresTable", "A4:C8")

# Documentation-based static dashboard snapshot (not the original interactive dashboard).
ws = wb.create_sheet("Dashboard Snapshot", 1)
setup_sheet(ws, {get_column_letter(i): 16 for i in range(1, 9)}, "A4")
title(ws, "Retail Sales | Published Results", "Static summary built only from figures stated in the source article; no original workbook data is embedded.", 8)
cards = [
    ("A4:B4", "A5:B6", "A7:B7", "TOTAL REVENUE", "$49,134,250", "After discounts, as reported"),
    ("C4:D4", "C5:D6", "C7:D7", "PREVIOUS-YEAR REVENUE", "$23.34M", "Reported as $23.34 million"),
    ("E4:F4", "E5:F6", "E7:F7", "TRANSACTIONS", "246", "Cleaned transaction count"),
    ("G4:H4", "G5:H6", "G7:H7", "QUANTITY SOLD", "4,805 boxes", "Reported quantity"),
]
for label_range, value_range, note_range, label_text, value_text, note_text in cards:
    for area in (label_range, value_range, note_range):
        ws.merge_cells(area)
        for row in ws[area]:
            for cell in row:
                cell.fill = PatternFill("solid", fgColor=WHITE if area == value_range else PALE)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = Border(bottom=Side(style="thin", color="D7E1E8"))
    label_cell = ws[label_range.split(":")[0]]
    label_cell.value = label_text
    label_cell.font = Font(name="Aptos", size=9, bold=True, color=BLUE)
    value_cell = ws[value_range.split(":")[0]]
    value_cell.value = value_text
    value_cell.font = Font(name="Aptos Display", size=17, bold=True, color=NAVY)
    note_cell = ws[note_range.split(":")[0]]
    note_cell.value = note_text
    note_cell.font = Font(name="Aptos", size=9, color=MUTED)
ws.row_dimensions[4].height = 23
ws.row_dimensions[5].height = 30
ws.row_dimensions[6].height = 20
ws.row_dimensions[7].height = 24
ws.merge_cells("A9:H10")
ws["A9"] = "This is a static portfolio companion view, not the article's original interactive Excel dashboard. Approximate figures retain their published precision in the findings sheets."
ws["A9"].font = Font(name="Aptos", size=10, italic=True, color=MUTED)
ws["A9"].fill = PatternFill("solid", fgColor=PALE)
ws["A9"].alignment = Alignment(wrap_text=True, vertical="center")
product_ws = wb["Product Findings"]
product_chart = BarChart(); product_chart.type = "bar"; product_chart.style = 10
product_chart.title = "Reported top products by volume"; product_chart.y_axis.title = "Product"; product_chart.x_axis.title = "Boxes"
product_chart.add_data(Reference(product_ws, min_col=3, min_row=6, max_row=10), titles_from_data=False)
product_chart.set_categories(Reference(product_ws, min_col=1, min_row=6, max_row=10))
product_chart.height = 8.0; product_chart.width = 14.0; product_chart.legend = None
ws.add_chart(product_chart, "A12")
payment_ws = wb["Payment Methods"]
payment_chart = BarChart(); payment_chart.type = "bar"; payment_chart.style = 11
payment_chart.title = "Transactions by payment method"; payment_chart.y_axis.title = "Payment method"; payment_chart.x_axis.title = "Transactions"
payment_chart.add_data(Reference(payment_ws, min_col=2, min_row=4, max_row=8), titles_from_data=True)
payment_chart.set_categories(Reference(payment_ws, min_col=1, min_row=5, max_row=8))
payment_chart.height = 8.0; payment_chart.width = 14.0; payment_chart.legend = None
ws.add_chart(payment_chart, "E12")

# Global printing & typography touch-up
for ws in wb.worksheets:
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.3; ws.page_margins.right = 0.3
    ws.page_margins.top = 0.5; ws.page_margins.bottom = 0.5
    if ws.title in ("Dashboard Snapshot", "Product Findings", "Country Findings", "Payment Methods"):
        ws.page_setup.orientation = "landscape"
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None and c.font.name != "Aptos Display":
                if c.font.name != "Aptos":
                    c.font = Font(name="Aptos", size=10, color=INK)
wb.active = 0
wb.save(OUT)
print(OUT)
