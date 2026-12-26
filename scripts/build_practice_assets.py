from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from PIL import Image, ImageDraw, ImageFont


ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "assets" / "excel-practice" / "industry-excel-practice.xlsx"
IMAGE_DIR = ROOT / "assets" / "formula-examples"

BLUE = "D9E1F2"
YELLOW = "FFF2CC"
GREEN = "E2EFDA"
DARK_BLUE = "4472C4"
DARK_GREEN = "548235"
WHITE = "FFFFFF"
PIL_WHITE = "#FFFFFF"
PIL_BLUE = "#D9E1F2"
PIL_YELLOW = "#FFF2CC"
PIL_GREEN = "#E2EFDA"
PIL_DARK_GREEN = "#548235"
PIL_GRAY = "#E7E6E6"
GRAY = "E7E6E6"

SALES = [
    ["SO-101", date(2025, 1, 5), "East", "Asha", "P-101", "Desk Lamp", 3, 80, 240, "Paid", 50],
    ["SO-102", date(2025, 1, 8), "East", "Asha", "P-102", "Office Chair", 1, 300, 300, "Paid", 190],
    ["SO-103", date(2025, 1, 12), "West", "Rohan", "P-103", "USB-C Hub", 2, 45, 90, "Open", 25],
    ["SO-104", date(2025, 1, 19), "North", "Meera", "P-101", "Desk Lamp", 4, 80, 320, "Paid", 50],
    ["SO-105", date(2025, 1, 25), "East", "Vikram", "P-104", "Monitor Stand", 2, 110, 220, "Open", 65],
    ["SO-106", date(2025, 2, 2), "West", "Rohan", "P-102", "Office Chair", 1, 300, 300, "Paid", 190],
    ["SO-107", date(2025, 2, 10), "North", "Meera", "P-104", "Monitor Stand", 3, 110, 330, "Paid", 65],
    ["SO-108", date(2025, 2, 14), "East", "Asha", "P-103", "USB-C Hub", 4, 45, 180, "Paid", 25],
    ["SO-109", date(2025, 2, 20), "West", "Kabir", "P-101", "Desk Lamp", 2, 80, 160, "On Hold", 50],
    ["SO-110", date(2025, 2, 27), "North", "Meera", "P-103", "USB-C Hub", 1, 45, 45, "Open", 25],
]

PRODUCTS = [
    ["P-101", "Desk Lamp", "Lighting", 50],
    ["P-102", "Office Chair", "Furniture", 190],
    ["P-103", "USB-C Hub", "Accessories", 25],
    ["P-104", "Monitor Stand", "Ergonomics", 65],
]

TARGETS = [
    ["Region", "Jan", "Feb", "Mar"],
    ["East", 900, 1000, 1050],
    ["West", 600, 650, 700],
    ["North", 700, 750, 800],
]

thin = Side(style="thin", color="B7B7B7")
card_border = Border(left=thin, right=thin, top=thin, bottom=thin)


def add_table(ws, ref, name, style="TableStyleMedium2"):
    table = Table(displayName=name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(
        name=style, showFirstColumn=False, showLastColumn=False,
        showRowStripes=True, showColumnStripes=False
    )
    ws.add_table(table)


def title_band(ws, title, subtitle, end_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
    ws["A1"] = title
    ws["A1"].font = Font(size=20, bold=True, color=WHITE)
    ws["A1"].fill = PatternFill("solid", fgColor=DARK_BLUE)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 32
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=end_col)
    ws["A2"] = subtitle
    ws["A2"].font = Font(size=10, italic=True, color="666666")
    ws["A2"].alignment = Alignment(horizontal="left")
    ws.row_dimensions[2].height = 22


def style_header_row(ws, row, start_col, end_col, fill=DARK_BLUE):
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row, col)
        cell.font = Font(bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = card_border


def build_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = "Sales"
    headers = ["OrderID", "OrderDate", "Region", "Rep", "ProductID", "Product", "Units",
               "UnitPrice", "Amount", "Status", "UnitCost"]
    for c, value in enumerate(headers, 1):
        ws.cell(1, c, value)
    for r, row in enumerate(SALES, 2):
        for c, value in enumerate(row, 1):
            ws.cell(r, c, value)

    style_header_row(ws, 1, 1, 11)
    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = False
    add_table(ws, "A1:K11", "Sales")
    for row in range(2, 12):
        ws.cell(row, 2).number_format = "yyyy-mm-dd"
        for col in (8, 9, 11):
            ws.cell(row, col).number_format = '$#,##0'
    widths = [12, 12, 10, 10, 11, 18, 8, 11, 11, 11, 10]
    for col, width in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + col)].width = width

    ws["M1"] = "ProductID"
    ws["N1"] = "Product"
    ws["O1"] = "Category"
    ws["P1"] = "StandardCost"
    style_header_row(ws, 1, 13, 16)
    for r, row in enumerate(PRODUCTS, 2):
        for c, value in enumerate(row, 13):
            ws.cell(r, c, value)
        ws.cell(r, 16).number_format = '$#,##0'
    add_table(ws, "M1:P5", "Products")
    ws.column_dimensions["M"].width = 12
    ws.column_dimensions["N"].width = 18
    ws.column_dimensions["O"].width = 14
    ws.column_dimensions["P"].width = 14
    ws["M9"] = "Control Total"
    ws["N9"] = "=SUM(Sales[Amount])"
    ws["O9"] = "East + Paid"
    ws["P9"] = "=SUMIFS(Sales[Amount],Sales[Region],\"East\",Sales[Status],\"Paid\")"
    ws["M10"] = "East"
    ws["N10"] = "=SUMIF(Sales[Region],\"East\",Sales[Amount])"
    ws["O10"] = "Open Orders"
    ws["P10"] = '=COUNTIF(Sales[Status],"Open")'
    for cell in ("N9", "P9", "N10", "P10"):
        ws[cell].fill = PatternFill("solid", fgColor=GREEN)
        ws[cell].border = Border(left=Side(style="medium", color=DARK_GREEN),
                                 right=Side(style="medium", color=DARK_GREEN),
                                 top=Side(style="medium", color=DARK_GREEN),
                                 bottom=Side(style="medium", color=DARK_GREEN))
        ws[cell].font = Font(bold=True)

    targets = wb.create_sheet("Targets")
    title_band(targets, "Regional Targets", "Use Jan-Mar for actual-versus-target exercises", 4)
    for r, row in enumerate(TARGETS, 3):
        for c, value in enumerate(row, 1):
            targets.cell(r, c, value)
    style_header_row(targets, 3, 1, 4)
    add_table(targets, "A3:D6", "Targets")
    targets.freeze_panes = "A4"
    targets.sheet_view.showGridLines = False
    for col in range(1, 5):
        targets.column_dimensions[chr(64 + col)].width = 14

    holidays = wb.create_sheet("Holidays")
    title_band(holidays, "Holidays", "Named table used by WORKDAY and NETWORKDAYS", 2)
    holidays["A3"] = "Date"
    holidays["A3"].font = Font(bold=True, color=WHITE)
    holidays["A3"].fill = PatternFill("solid", fgColor=DARK_BLUE)
    add_table(holidays, "A3:A6", "Holidays")
    for r, d in enumerate((date(2025, 1, 1), date(2025, 1, 20), date(2025, 2, 17)), 4):
        holidays.cell(r, 1, d)
        holidays.cell(r, 1).number_format = "yyyy-mm-dd"
    holidays.freeze_panes = "A4"
    holidays.column_dimensions["A"].width = 18
    holidays.sheet_view.showGridLines = False

    calculations = wb.create_sheet("Calculations")
    title_band(calculations, "Calculated Columns", "Copy of the canonical source plus line-level business measures", 13)
    calc_headers = headers + ["GrossProfit", "GrossMarginPct"]
    for c, value in enumerate(calc_headers, 1):
        calculations.cell(3, c, value)
    style_header_row(calculations, 3, 1, 13)
    for r, row in enumerate(SALES, 4):
        for c, value in enumerate(row, 1):
            calculations.cell(r, c, value)
        calculations.cell(r, 12, f"=I{r}-G{r}*K{r}")
        calculations.cell(r, 13, f'=IF(I{r}=0,0,L{r}/I{r})')
        calculations.cell(r, 2).number_format = "yyyy-mm-dd"
        calculations.cell(r, 13).number_format = "0.0%"
        for col in (8, 9, 11, 12):
            calculations.cell(r, col).number_format = '$#,##0'
    add_table(calculations, "A3:M13", "CalculatedSales")
    calculations.freeze_panes = "A4"
    calculations.sheet_view.showGridLines = False
    for col in range(1, 14):
        calculations.column_dimensions[chr(64 + col)].width = max(11, widths[col - 1] if col <= 11 else 16)

    lookups = wb.create_sheet("Lookups")
    title_band(lookups, "Lookup Examples", "XLOOKUP and INDEX/MATCH use the canonical Products table", 8)
    lookup_headers = ["OrderID", "ProductID", "Category", "StandardCost", "Category INDEX/MATCH", "Zone", "Match Status", "Notes"]
    for c, value in enumerate(lookup_headers, 1):
        lookups.cell(3, c, value)
    style_header_row(lookups, 3, 1, 8)
    for r, row in enumerate(SALES, 4):
        source_row = r - 2
        lookups.cell(r, 1, f'=Sales!A{source_row}')
        lookups.cell(r, 2, f'=Sales!E{source_row}')
        lookups.cell(r, 3, f'=XLOOKUP(B{r},Products[ProductID],Products[Category],"Unmapped")')
        lookups.cell(r, 4, f'=XLOOKUP(B{r},Products[ProductID],Products[StandardCost],"Unmapped")')
        lookups.cell(r, 5, f'=INDEX(Products[Category],MATCH(B{r},Products[ProductID],0))')
        lookups.cell(r, 6, f'=SWITCH(Sales!C{source_row},"East","Zone 1","West","Zone 2","North","Zone 3","Other")')
        lookups.cell(r, 7, f'=IF(OR(C{r}="Unmapped",D{r}="Unmapped"),"Review","OK")')
        lookups.cell(r, 8, "All keys should match")
    lookups.freeze_panes = "A4"
    lookups.sheet_view.showGridLines = False
    for col, width in enumerate([12, 12, 16, 14, 22, 12, 14, 24], 1):
        lookups.column_dimensions[chr(64 + col)].width = width
    add_table(lookups, "A3:H13", "LookupPractice")

    practice = wb.create_sheet("Formula_Practice")
    title_band(practice, "Formula Practice", "Enter your answer in column B; compare only after attempting each task", 4)
    practice_headers = ["Task", "Your result", "Check result", "Hint"]
    for c, value in enumerate(practice_headers, 1):
        practice.cell(3, c, value)
    style_header_row(practice, 3, 1, 4)
    practice_rows = [
        ["Total Sales", "", "$2,185", "Use SUM and the Sales Amount column."],
        ["East Sales", "", "$940", "Use SUMIF with Region = East."],
        ["East + Paid", "", "$720", "Use SUMIFS with Region and Status."],
        ["January Sales", "", "$1,170", "Use >= January 1 and < February 1."],
        ["February Sales", "", "$1,015", "Use >= February 1 and < March 1."],
        ["Open order count", "", "3", "Use COUNTIF on Status."],
        ["P-101 Category", "", "Lighting", "Use XLOOKUP or INDEX/MATCH."],
        ["East zone", "", "Zone 1", "Use SWITCH on Region."],
        ["Gross profit", "", "$855", "Revenue minus Units * UnitCost."],
        ["Gross margin", "", "39.1%", "Gross profit divided by Total Revenue."],
    ]
    for r, row in enumerate(practice_rows, 4):
        for c, value in enumerate(row, 1):
            practice.cell(r, c, value)
        practice.cell(r, 2).fill = PatternFill("solid", fgColor=BLUE)
        practice.cell(r, 3).fill = PatternFill("solid", fgColor=GREEN)
        practice.cell(r, 2).border = card_border
        practice.cell(r, 3).border = card_border
    practice.freeze_panes = "A4"
    practice.sheet_view.showGridLines = False
    for col, width in enumerate([24, 18, 18, 56], 1):
        practice.column_dimensions[chr(64 + col)].width = width

    answers = wb.create_sheet("Answer_Key")
    title_band(answers, "Answer Key", "Attempt every task before reviewing this sheet", 3)
    for c, value in enumerate(["Measure", "Formula", "Result"], 1):
        answers.cell(3, c, value)
    style_header_row(answers, 3, 1, 3)
    answer_rows = [
        ["Total Sales", "=SUM(Sales[Amount])", "=SUM(Sales[Amount])"],
        ["East", '=SUMIF(Sales[Region],"East",Sales[Amount])', '=SUMIF(Sales[Region],"East",Sales[Amount])'],
        ["East + Paid", '=SUMIFS(Sales[Amount],Sales[Region],"East",Sales[Status],"Paid")', '=SUMIFS(Sales[Amount],Sales[Region],"East",Sales[Status],"Paid")'],
        ["January", '=SUMIFS(Sales[Amount],Sales[OrderDate],">="&DATE(2025,1,1),Sales[OrderDate],"<"&DATE(2025,2,1))', '=SUMIFS(Sales[Amount],Sales[OrderDate],">="&DATE(2025,1,1),Sales[OrderDate],"<"&DATE(2025,2,1))'],
        ["February", '=SUMIFS(Sales[Amount],Sales[OrderDate],">="&DATE(2025,2,1),Sales[OrderDate],"<"&DATE(2025,3,1))', '=SUMIFS(Sales[Amount],Sales[OrderDate],">="&DATE(2025,2,1),Sales[OrderDate],"<"&DATE(2025,3,1))'],
        ["Open orders", '=COUNTIF(Sales[Status],"Open")', '=COUNTIF(Sales[Status],"Open")'],
        ["P-101 Category", '=XLOOKUP("P-101",Products[ProductID],Products[Category],"Unmapped")', '=XLOOKUP("P-101",Products[ProductID],Products[Category],"Unmapped")'],
        ["East Zone", '=SWITCH("East","East","Zone 1","West","Zone 2","North","Zone 3","Other")', '=SWITCH("East","East","Zone 1","West","Zone 2","North","Zone 3","Other")'],
        ["Gross Profit", "=SUM(Calculations!L4:L13)", "=SUM(Calculations!L4:L13)"],
        ["Gross Margin", "=SUM(Calculations!L4:L13)/SUM(Sales[Amount])", "=SUM(Calculations!L4:L13)/SUM(Sales[Amount])"],
    ]
    for r, row in enumerate(answer_rows, 4):
        for c, value in enumerate(row, 1):
            answers.cell(r, c, value)
    for col, width in enumerate([24, 70, 18], 1):
        answers.column_dimensions[chr(64 + col)].width = width
    answers.freeze_panes = "A4"
    answers.sheet_view.showGridLines = False

    summary = wb.create_sheet("Summary")
    title_band(summary, "Formula KPI Summary", "Independent reconciliation layer for the dashboard", 4)
    summary_headers = ["Metric", "Formula", "Value", "Control"]
    for c, value in enumerate(summary_headers, 1):
        summary.cell(3, c, value)
    style_header_row(summary, 3, 1, 4)
    summary_rows = [
        ["Total Revenue", "=SUM(Sales[Amount])", "=SUM(Sales[Amount])", "$2,185"],
        ["East Revenue", '=SUMIF(Sales[Region],"East",Sales[Amount])', '=SUMIF(Sales[Region],"East",Sales[Amount])', "$940"],
        ["East + Paid", '=SUMIFS(Sales[Amount],Sales[Region],"East",Sales[Status],"Paid")', '=SUMIFS(Sales[Amount],Sales[Region],"East",Sales[Status],"Paid")', "$720"],
        ["January", '=SUMIFS(Sales[Amount],Sales[OrderDate],">="&DATE(2025,1,1),Sales[OrderDate],"<"&DATE(2025,2,1))', '=SUMIFS(Sales[Amount],Sales[OrderDate],">="&DATE(2025,1,1),Sales[OrderDate],"<"&DATE(2025,2,1))', "$1,170"],
        ["February", '=SUMIFS(Sales[Amount],Sales[OrderDate],">="&DATE(2025,2,1),Sales[OrderDate],"<"&DATE(2025,3,1))', '=SUMIFS(Sales[Amount],Sales[OrderDate],">="&DATE(2025,2,1),Sales[OrderDate],"<"&DATE(2025,3,1))', "$1,015"],
        ["Open Orders", '=COUNTIF(Sales[Status],"Open")', '=COUNTIF(Sales[Status],"Open")', "3"],
        ["Gross Profit", "=SUM(Calculations!L4:L13)", "=SUM(Calculations!L4:L13)", "$855"],
        ["Gross Margin", "=C10/C4", "=C10/C4", "39.1%"],
    ]
    for r, row in enumerate(summary_rows, 4):
        for c, value in enumerate(row, 1):
            summary.cell(r, c, value)
        summary.cell(r, 3).fill = PatternFill("solid", fgColor=GREEN)
        summary.cell(r, 3).border = card_border
    for col, width in enumerate([24, 70, 18, 18], 1):
        summary.column_dimensions[chr(64 + col)].width = width
    summary.freeze_panes = "A4"
    summary.sheet_view.showGridLines = False

    pivot = wb.create_sheet("Pivot_Summary")
    title_band(pivot, "Pivot-Style Region and Month Summary", "Refreshable-style static reconciliation for the dashboard", 10)
    pivot["A3"], pivot["B3"], pivot["C3"], pivot["D3"], pivot["E3"] = "Region", "January", "February", "Grand Total", "Status"
    style_header_row(pivot, 3, 1, 5)
    region_data = [
        ["East", 760, 180, 940],
        ["North", 320, 375, 695],
        ["West", 90, 460, 550],
    ]
    for r, row in enumerate(region_data, 4):
        for c, value in enumerate(row, 1):
            pivot.cell(r, c, value)
        pivot.cell(r, 5, "All")
    pivot.append([])
    pivot["A9"] = "Grand Total"
    pivot["B9"] = "=SUM(B4:B6)"
    pivot["C9"] = "=SUM(C4:C6)"
    pivot["D9"] = "=SUM(D4:D6)"
    style_header_row(pivot, 9, 1, 4)
    pivot["G3"], pivot["H3"] = "Status", "Amount"
    style_header_row(pivot, 3, 7, 8)
    status_data = [["Paid", 1625], ["Open", 310], ["On Hold", 250]]
    for r, row in enumerate(status_data, 4):
        pivot.cell(r, 7, row[0])
        pivot.cell(r, 8, row[1])
    for col, width in enumerate([16, 14, 14, 14, 12, 3, 16, 16], 1):
        pivot.column_dimensions[chr(64 + col)].width = width
    pivot.freeze_panes = "A4"
    pivot.sheet_view.showGridLines = False

    dashboard = wb.create_sheet("Dashboard")
    title_band(dashboard, "Sales Executive Dashboard", "Canonical 10-row dataset | All filters: All", 12)
    dashboard.sheet_view.showGridLines = False
    dashboard.freeze_panes = "A4"
    cards = [
        ("A4:C4", "A5:C7", "Total Revenue",
         '=IF(AND(A10="All",C10="All"),SUM(Sales[Amount]),IF(A10="All",SUMIFS(Sales[Amount],Sales[Status],C10),IF(C10="All",SUMIFS(Sales[Amount],Sales[Region],A10),SUMIFS(Sales[Amount],Sales[Region],A10,Sales[Status],C10))))',
         "$#,##0"),
        ("D4:F4", "D5:F7", "Gross Profit",
         '=IF(AND(A10="All",C10="All"),SUM(Calculations!L4:L13),IF(A10="All",SUMPRODUCT((Sales[Status]=C10)*Calculations!L4:L13),IF(C10="All",SUMPRODUCT((Sales[Region]=A10)*Calculations!L4:L13),SUMPRODUCT((Sales[Region]=A10)*(Sales[Status]=C10)*Calculations!L4:L13))))',
         "$#,##0"),
        ("G4:I4", "G5:I7", "Gross Margin", '=IF(A5=0,0,D5/A5)', "0.0%"),
        ("J4:L4", "J5:L7", "Open Orders",
         '=IF(OR(C10="Paid",C10="On Hold"),0,IF(A10="All",COUNTIF(Sales[Status],"Open"),COUNTIFS(Sales[Region],A10,Sales[Status],"Open")))',
         "0"),
    ]
    for label_range, value_range, label, formula, fmt in cards:
        dashboard.merge_cells(label_range)
        dashboard.merge_cells(value_range)
        label_cell = dashboard[label_range.split(":")[0]]
        value_cell = dashboard[value_range.split(":")[0]]
        label_cell.value = label
        value_cell.value = formula
        label_cell.fill = PatternFill("solid", fgColor=DARK_BLUE)
        label_cell.font = Font(bold=True, color=WHITE)
        label_cell.alignment = Alignment(horizontal="center", vertical="center")
        value_cell.fill = PatternFill("solid", fgColor=GREEN)
        value_cell.font = Font(size=22, bold=True, color=DARK_GREEN)
        value_cell.alignment = Alignment(horizontal="center", vertical="center")
        value_cell.number_format = fmt

    dashboard["A9"] = "Region"
    dashboard["A10"] = "All"
    dashboard["C9"] = "Status"
    dashboard["C10"] = "All"
    dashboard["A9"].font = dashboard["C9"].font = Font(bold=True)
    dashboard["A10"].fill = dashboard["C10"].fill = PatternFill("solid", fgColor=BLUE)
    region_dv = DataValidation(type="list", formula1='"All,East,West,North"', allow_blank=False)
    status_dv = DataValidation(type="list", formula1='"All,Paid,Open,On Hold"', allow_blank=False)
    dashboard.add_data_validation(region_dv)
    dashboard.add_data_validation(status_dv)
    region_dv.add(dashboard["A10"])
    status_dv.add(dashboard["C10"])

    dashboard["A12"], dashboard["B12"] = "Month", "Revenue"
    for r, (month, revenue) in enumerate([("Jan", 1170), ("Feb", 1015)], 13):
        dashboard.cell(r, 1, month)
        dashboard.cell(r, 2, revenue)
    dashboard["D12"], dashboard["E12"] = "Region", "Revenue"
    for r, (region, revenue) in enumerate([("East", 940), ("North", 695), ("West", 550)], 13):
        dashboard.cell(r, 4, region)
        dashboard.cell(r, 5, revenue)
    dashboard["G12"], dashboard["H12"] = "Category", "Revenue"
    category_data = [("Lighting", 640), ("Furniture", 600), ("USB-C Hub", 315), ("Monitor Stand", 550)]
    for r, (category, revenue) in enumerate(category_data, 13):
        dashboard.cell(r, 7, category)
        dashboard.cell(r, 8, revenue)

    line = LineChart()
    line.title = "Monthly Revenue"
    line.y_axis.title = "Revenue ($)"
    line.x_axis.title = "Month"
    line.add_data(Reference(dashboard, min_col=2, min_row=12, max_row=14), titles_from_data=True)
    line.set_categories(Reference(dashboard, min_col=1, min_row=13, max_row=14))
    line.height = 7
    line.width = 12
    dashboard.add_chart(line, "A18")

    bar = BarChart()
    bar.type = "bar"
    bar.title = "Revenue by Region"
    bar.add_data(Reference(dashboard, min_col=5, min_row=12, max_row=15), titles_from_data=True)
    bar.set_categories(Reference(dashboard, min_col=4, min_row=13, max_row=15))
    bar.height = 7
    bar.width = 12
    dashboard.add_chart(bar, "E18")

    column = BarChart()
    column.type = "col"
    column.title = "Revenue by Category"
    column.add_data(Reference(dashboard, min_col=8, min_row=12, max_row=16), titles_from_data=True)
    column.set_categories(Reference(dashboard, min_col=7, min_row=13, max_row=16))
    column.height = 7
    column.width = 12
    dashboard.add_chart(column, "I18")
    for col in range(1, 13):
        dashboard.column_dimensions[chr(64 + col)].width = 13
    dashboard.row_dimensions[4].height = 24

    readme = wb.create_sheet("Start_Here")
    wb._sheets.remove(readme)
    wb._sheets.insert(0, readme)
    title_band(readme, "Industry Excel Practice Workbook", "Follow the guide lessons and progressive projects in order", 6)
    readme.sheet_view.showGridLines = False
    start_text = [
        ("1", "Open Sales", "Confirm 10 rows in A4:K13 and Products in M3:P7."),
        ("2", "Learn Tables", "Filter Status, add a calculated column, and preserve the source."),
        ("3", "Practice formulas", "Use Formula_Practice, then compare in Answer_Key."),
        ("4", "Build reports", "Use Calculations, Lookups, Summary, and Pivot_Summary."),
        ("5", "Build dashboard", "Use Dashboard and reconcile to $2,185 Revenue."),
        ("Control", "Reconcile", "East $940 | East+Paid $720 | Jan $1,170 | Feb $1,015 | Open 3"),
    ]
    readme["A4"], readme["B4"], readme["C4"] = "Step", "Worksheet", "Instruction"
    style_header_row(readme, 4, 1, 3)
    for r, row in enumerate(start_text, 5):
        for c, value in enumerate(row, 1):
            readme.cell(r, c, value)
    for col, width in enumerate([10, 22, 70], 1):
        readme.column_dimensions[chr(64 + col)].width = width
    readme.freeze_panes = "A5"

    for ws in wb.worksheets:
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.auto_filter.ref = ws.auto_filter.ref

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.save(WORKBOOK)


def load_font(size=16, bold=False):
    path = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
    return ImageFont.truetype(path, size) if Path(path).exists() else ImageFont.load_default()


def draw_spreadsheet(filename, formula, title, rows, cols=11, output=None, criterion=None,
                     yellow_cols=None, green_cell=None, extra=None):
    W, H = 1600, 900
    im = Image.new("RGB", (W, H), PIL_WHITE)
    d = ImageDraw.Draw(im)
    d.rectangle((0, 0, W, 82), fill="#F3F3F3")
    d.rectangle((0, 82, W, 138), fill=PIL_WHITE, outline="#C9C9C9")
    d.text((24, 16), "Industry Excel Practice - Microsoft Excel", font=load_font(20, True), fill="#202020")
    d.text((24, 55), "File  Home  Insert  Page Layout  Formulas  Data  Review  View", font=load_font(14), fill="#555555")
    d.rectangle((24, 94, 112, 126), fill="#F8F8F8", outline="#C9C9C9")
    d.text((50, 99), "I11", font=load_font(15, True), fill="#202020")
    d.text((126, 96), "fx", font=load_font(18), fill="#777777")
    d.text((170, 96), formula, font=load_font(17), fill="#202020")
    d.text((24, 150), title, font=load_font(22, True), fill="#202020")

    left, top = 24, 205
    col_w = 95
    row_h = 58
    headers = ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K"]
    for c in range(cols):
        x = left + c * col_w
        d.rectangle((x, top, x + col_w, top + row_h), fill=PIL_GRAY, outline="#A6A6A6")
        d.text((x + 38, top + 16), headers[c], font=load_font(15, True), fill="#333333")
    d.rectangle((left - 54, top, left, top + row_h), fill=PIL_GRAY, outline="#A6A6A6")

    for r, values in enumerate(rows, start=1):
        y = top + r * row_h
        d.rectangle((left - 54, y, left, y + row_h), fill=PIL_GRAY, outline="#A6A6A6")
        d.text((left - 38, y + 16), str(r + 1), font=load_font(15), fill="#333333")
        for c, value in enumerate(values[:cols]):
            x = left + c * col_w
            fill = PIL_WHITE
            if yellow_cols and c in yellow_cols:
                fill = PIL_YELLOW
            if criterion and (r + 1, c) in criterion:
                fill = PIL_BLUE
            if green_cell and (r + 1, c) == green_cell:
                fill = PIL_GREEN
            d.rectangle((x, y, x + col_w, y + row_h), fill=fill, outline="#A6A6A6")
            d.text((x + 6, y + 16), str(value), font=load_font(13), fill="#202020")
        if r >= 10:
            break

    if criterion:
        for r, c in criterion:
            x = left + c * col_w
            y = top + r * row_h
            d.rectangle((x - 2, y - 2, x + col_w + 2, y + row_h + 2), outline="#5B9BD5", width=3)
    if green_cell:
        r, c = green_cell
        x = left + c * col_w
        y = top + r * row_h
        d.rectangle((x - 3, y - 3, x + col_w + 3, y + row_h + 3), outline=PIL_DARK_GREEN, width=5)
    if output is not None:
        d.rounded_rectangle((1230, 205, 1570, 430), radius=12, fill=PIL_GREEN, outline=PIL_DARK_GREEN, width=4)
        d.text((1270, 245), "Output", font=load_font(18, True), fill="#385723")
        d.text((1270, 300), str(output), font=load_font(34, True), fill="#385723")
    if extra:
        d.rectangle((1230, 470, 1570, 610), outline="#B7B7B7", width=2)
        d.text((1250, 500), extra, font=load_font(15), fill="#555555")
    im.save(IMAGE_DIR / filename)


def build_images():
    IMAGE_DIR.mkdir(parents=True, exist_ok=True)
    for old in IMAGE_DIR.glob("*.png"):
        old.unlink()

    simple = [
        ["SO-101", "2025-01-05", "East", "Asha", "P-101", "Desk Lamp", 3, "$80", "$240", "Paid", "$50"],
        ["SO-102", "2025-01-08", "East", "Asha", "P-102", "Office Chair", 1, "$300", "$300", "Paid", "$190"],
        ["SO-103", "2025-01-12", "West", "Rohan", "P-103", "USB-C Hub", 2, "$45", "$90", "Open", "$25"],
        ["SO-104", "2025-01-19", "North", "Meera", "P-101", "Desk Lamp", 4, "$80", "$320", "Paid", "$50"],
        ["SO-105", "2025-01-25", "East", "Vikram", "P-104", "Monitor Stand", 2, "$110", "$220", "Open", "$65"],
        ["SO-106", "2025-02-02", "West", "Rohan", "P-102", "Office Chair", 1, "$300", "$300", "Paid", "$190"],
    ]
    draw_spreadsheet("01-table-and-references.png", "=[@Units]*[@UnitPrice]", "Sales Table (A3:K13)",
                     simple, output="$240", yellow_cols={6, 7}, green_cell=(2, 8))
    draw_spreadsheet("02-sumifs-multi-criteria.png", '=SUMIFS(I4:I13,C4:C13,C16,J4:J13,D16)',
                     "SUMIFS: East + Paid", simple, output="$720", criterion={(15, 2), (15, 3)},
                     yellow_cols={2, 8, 9}, green_cell=(15, 8))
    draw_spreadsheet("03-ifs-service-tiers.png", '=IFS([@Amount]>=300,"High",[@Amount]>=150,"Medium",TRUE,"Low")',
                     "IFS: Ordered Service Tiers", simple, output="Medium", yellow_cols={8}, green_cell=(1, 8))
    draw_spreadsheet("04-iferror-safe-divide.png", '=IF(D16=0,"No Target",(C16-D16)/D16)',
                     "Safe Variance Percent", simple, output="No Target", criterion={(15, 2), (15, 3)},
                     yellow_cols={2, 3}, green_cell=(15, 8))
    draw_spreadsheet("05-xlookup-exact-and-left.png", '=XLOOKUP(E4,$M$4:$M$7,$O$4:$O$7,"Unmapped")',
                     "XLOOKUP: ProductID to Category", simple, output="Lighting", criterion={(1, 4)},
                     yellow_cols={4}, green_cell=(1, 8), extra="Lookup table: M3:P7")
    draw_spreadsheet("06-index-match-legacy.png", '=INDEX($O$4:$O$7,MATCH(E4,$M$4:$M$7,0))',
                     "INDEX/MATCH: Legacy Lookup", simple, output="Lighting", criterion={(1, 4)},
                     yellow_cols={4}, green_cell=(1, 8), extra="MATCH finds row 1")
    draw_spreadsheet("07-filter-dynamic-spill.png", '=FILTER(A4:J13,(C4:C13="East")*(J4:J13="Paid"),"None")',
                     "FILTER: East + Paid Dynamic Spill", simple, output="3 rows",
                     yellow_cols={2, 9}, green_cell=(1, 0), extra="SO-101 | SO-102 | SO-108")
    draw_spreadsheet("08-sort-unique-dropdown.png", "=SORT(UNIQUE(C4:C13))",
                     "SORT + UNIQUE: Region Dropdown", simple, output="East / North / West",
                     yellow_cols={2}, green_cell=(1, 2))
    draw_spreadsheet("09-textsplit-and-trim.png", '=TRIM("  Asha   Patel  ")',
                     "Text Cleaning: TRIM and TEXTSPLIT", simple, output="Asha Patel",
                     green_cell=(1, 5), extra='TEXTSPLIT("SO-101","-")')
    draw_spreadsheet("10-dates-eomonth-networkdays.png", "=EOMONTH(B4,0)",
                     "Date Functions: EOMONTH and NETWORKDAYS", simple, output="2025-01-31",
                     yellow_cols={1}, green_cell=(1, 1), extra="=NETWORKDAYS(B4,B5,Holidays)")
    pivot_rows = [
        ["East", "$760", "$180", "$940", "All"],
        ["North", "$320", "$375", "$695", "All"],
        ["West", "$90", "$460", "$550", "All"],
        ["Grand Total", "$1,170", "$1,015", "$2,185", "All"],
    ]
    draw_spreadsheet("11-pivottable-region-quarter.png", "Sum of Amount",
                     "PivotTable-Style: Region by Month", pivot_rows, cols=5, output="$2,185",
                     yellow_cols={1, 2}, green_cell=(4, 3), extra="Status Slicer: All")
    dashboard_rows = [
        ["Total Revenue", "$2,185", "", "", "", "", "", "", "", "", ""],
        ["Gross Profit", "$855", "", "", "", "", "", "", "", "", ""],
        ["Gross Margin", "39.1%", "", "", "", "", "", "", "", "", ""],
        ["Open Orders", "3", "", "", "", "", "", "", "", "", ""],
    ]
    draw_spreadsheet("12-executive-dashboard.png", "=SUM(Sales[Amount])",
                     "1-Page Sales Executive Dashboard", dashboard_rows, cols=11, output="$2,185",
                     yellow_cols={0}, green_cell=(1, 1), extra="Line: Month | Bar: Region | Column: Category")


if __name__ == "__main__":
    build_workbook()
    build_images()
