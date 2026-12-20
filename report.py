"""Build the management performance report (Excel) from cleaned trial balances.

The workbook has three sheets:
  Report - the dashboard. Every number is a formula.
  Inputs - headings, annual targets, months elapsed (yellow cells you can edit).
  Data   - the cleaned TB lines and the report line each one was mapped to.
"""
import io
from datetime import date

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet.properties import PageSetupProperties

FY_START_MONTH = 7  # financial year starts 1 July (KEMSA runs July to June)

# ------------------------------------------------------------------ mapping
# Names must match the labels printed in column A of the Report sheet.
SALES = "Sale of Goods"
COGS = "Cost of Goods Sold (COGS)"
OTHER_INCOME_LINES = ["Grants from National Government", "Rendering of Services", "Other Incomes"]
EXPENSE_LINES = [
    "Staff Costs", "Staff Travel Expenses", "Training and Conference Expenses", "Distribution Costs",
    "Vehicle Maintenance Expenses", "Insurance Costs", "Legal Expenses", "Utilities Expenses",
    "BOD Expenses", "Depreciation Expenses", "Expiries, Impairments & Adjustments",
    "Customer Donations", "Consultancy expenses", "Other Operating Expenses",
]
REVENUE_LINES = [SALES] + OTHER_INCOME_LINES

# Revenue is matched on the TB category. Anything not listed becomes "Other Incomes".
REVENUE_BY_CATEGORY = {
    "SALE OF GOODS": SALES,
    "GRANTS FROM NATIONAL GOVERNMENT": "Grants from National Government",
    "RENDERING OF SERVICES": "Rendering of Services",
}

# Expenses: rules are tried top to bottom and the first match wins.
# (report line, TB categories that START with these words, words found in the ledger description)
# Anything that matches no rule becomes "Other Operating Expenses", so the report always
# adds up to the TB.
EXPENSE_RULES = [
    (COGS, ["COST OF SALES"], []),
    ("Expiries, Impairments & Adjustments", ["STOCK ADJUSTMENTS"], ["EXPIR", "IMPAIR", "WRITE OFF", "WRITE-OFF"]),
    ("Legal Expenses", [], ["LEGAL"]),
    ("Customer Donations", [], ["DONATION"]),
    ("Consultancy expenses", [], ["CONSULTANC"]),
    ("Staff Costs", ["EMPLOYEE COSTS"], []),
    ("Staff Travel Expenses", ["TRAVEL"], []),
    ("Training and Conference Expenses", ["TRAINING", "CONFERENCE"], []),
    ("Distribution Costs", ["DISTRIBUTION COSTS"], []),
    ("Vehicle Maintenance Expenses", ["VEHICLE MAINTENANCE"], []),
    ("Insurance Costs", ["INSURANCE"], []),
    ("Utilities Expenses", ["UTILITY"], []),
    ("BOD Expenses", ["BOARD EXPENSES"], []),
    ("Depreciation Expenses", ["DEPRECIATION"], []),
]


def report_line(statement, group, category, description):
    """Return the report line for one TB row, or '' for balance-sheet rows."""
    if statement != "INCOME STATEMENT":
        return ""
    cat, desc = str(category).upper(), str(description).upper()
    if group == "REVENUE":
        return REVENUE_BY_CATEGORY.get(cat, "Other Incomes")
    if group == "EXPENSES":
        for line, cats, words in EXPENSE_RULES:
            if any(cat.startswith(c) for c in cats) or any(w in desc for w in words):
                return line
        return "Other Operating Expenses"
    return ""


# ------------------------------------------------------------------ helpers
def pretty_date(d):
    n = d.day
    suffix = "th" if 11 <= n % 100 <= 13 else {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
    return f"{n}{suffix} {d:%b}. {d.year}"


def _report_date(df):
    if df is None or df.empty or pd.isna(df["Report Date"].iloc[0]):
        return None
    return df["Report Date"].iloc[0].date()


def default_months_elapsed(d):
    """Months since the financial year began (1 July), to one decimal. 12 if the date is unknown."""
    if d is None:
        return 12.0
    start = date(d.year if d.month >= FY_START_MONTH else d.year - 1, FY_START_MONTH, 1)
    return round(min(max(((d - start).days + 1) / 30.4375, 1), 12), 1)


# ------------------------------------------------------------------ styles
NAVY, LIGHT, TEAL, RED, BLUE, OLIVE, ORANGE = "1F3864", "DCE6F1", "1A9A94", "D9363E", "2E6DB4", "4F6228", "E26B0A"
NUM = "#,##0;-#,##0;0"
PCT = "0.0%;-0.0%;0.0%"
KSH = '"Ksh "#,##0;"Ksh "-#,##0;"Ksh "0'
FONT = "Calibri"


def _fill(color):
    return PatternFill("solid", start_color=color, end_color=color)


def _style(ws, ref, fill=None, font=None, align=None, border=None, fmt=None):
    for row in ws[ref] if ":" in ref else [[ws[ref]]]:
        for c in row:
            if fill: c.fill = _fill(fill)
            if font: c.font = font
            if align: c.alignment = align
            if border: c.border = border
            if fmt: c.number_format = fmt


# ------------------------------------------------------------------ sheets
DATASETS = {"B": "Previous", "D": "Current", "E": "Comparative"}  # report column -> Data!A value

# Row positions on the Report sheet
R_SALES, R_COGS, R_GP = 25, 26, 27
R_OI1, R_OI3 = 29, 31                      # other-income lines
R_NOR, R_TOTREV = 32, 33
R_EXP1 = 35
R_EXP2 = R_EXP1 + len(EXPENSE_LINES) - 1   # 48
R_OPEX, R_NS, R_GPM, R_NSM = R_EXP2 + 1, R_EXP2 + 2, R_EXP2 + 3, R_EXP2 + 4   # 49..52


def _write_data(ws, sets):
    ws.append(["Dataset", "Ledger Code", "Description", "Statement", "Category Group", "Category",
               "Amount (SAP sign)", "Report Line"])
    for name, df in sets.items():
        if df is None:
            continue
        for rec in df.to_dict("records"):
            ws.append([name, rec["Ledger Code"], rec["Description"], rec["Statement"], rec["Category Group"],
                       rec["Category"], rec["Amount"],
                       report_line(rec["Statement"], rec["Category Group"], rec["Category"], rec["Description"])])
    _style(ws, "A1:H1", fill=NAVY, font=Font(name=FONT, bold=True, color="FFFFFF"))
    for col, w in zip("ABCDEFGH", (13, 13, 46, 32, 22, 44, 20, 36)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2, min_col=7, max_col=7):
        row[0].number_format = "#,##0.00;-#,##0.00"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def _write_inputs(ws, title, headings, targets, months):
    ws.column_dimensions["A"].width = 52
    ws.column_dimensions["B"].width = 34
    ws.column_dimensions["C"].width = 80
    ws["A1"] = "Report inputs"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color=NAVY)
    ws["A2"] = "Yellow cells are inputs. Change them and the Report sheet recalculates."
    ws["A2"].font = Font(name=FONT, italic=True, color="595959")

    inputs = [
        (3, "Report title", title, None, ""),
        (4, "Previous-period column heading", headings["previous"], None, ""),
        (5, "Current-period column heading", headings["current"], None, ""),
        (6, "Comparative-period column heading", headings["comparative"], None, ""),
        (8, "Months of the financial year elapsed", months, "0.0",
         "Projects the full year as amount x 12 / months. Default: months from 1 July to the TB report date."),
        (11, "Govt. Grants", targets[0], "#,##0", "Annual targets come from your budget, not the TB."),
        (12, "Sales Revenue", targets[1], "#,##0", ""),
        (13, "Rendering of service", targets[2], "#,##0", ""),
        (14, "Other income", targets[3], "#,##0", ""),
    ]
    for r, label, value, fmt, note in inputs:
        ws[f"A{r}"] = label
        ws[f"A{r}"].font = Font(name=FONT)
        c = ws[f"B{r}"]
        c.value = value
        c.font = Font(name=FONT, color="0000FF")
        c.fill = _fill("FFFF99")
        if fmt:
            c.number_format = fmt
        ws[f"C{r}"] = note
        ws[f"C{r}"].font = Font(name=FONT, italic=True, color="595959")
    ws["A10"] = "Annual targets (Ksh)"
    ws["A10"].font = Font(name=FONT, bold=True)

    ws["A16"] = "Checks (each should read OK)"
    ws["A16"].font = Font(name=FONT, bold=True)
    checks = [(17, "Previous period", "B", "Previous"), (18, "Current period", "D", "Current"),
              (19, "Comparative period", "E", "Comparative")]
    for r, label, col, ds in checks:
        ws[f"A{r}"] = f"{label}: report surplus less TB income-statement result"
        ws[f"B{r}"] = (f'=Report!{col}{R_NS}+SUMIFS(Data!$G:$G,Data!$A:$A,"{ds}",Data!$D:$D,"INCOME STATEMENT")')
        ws[f"B{r}"].number_format = "#,##0.00;-#,##0.00;0.00"
        ws[f"C{r}"] = f'=IF(ABS(B{r})<1,"OK","CHECK")'
        for cell in (ws[f"A{r}"], ws[f"B{r}"], ws[f"C{r}"]):
            cell.font = Font(name=FONT)
    ws["A21"] = ("Mapping: each TB ledger is assigned to a report line on the Data sheet (column H). "
                 "Edit a Report Line there to move a ledger; the Report sheet follows.")
    ws["A21"].font = Font(name=FONT, italic=True, color="595959")


def _write_report(ws):
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCDE", (42, 20, 20, 22, 22)):
        ws.column_dimensions[col].width = w
    base = Font(name=FONT, size=10)
    right = Alignment(horizontal="right", vertical="center")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left1 = Alignment(horizontal="left", vertical="center", indent=1)

    # --- title block
    ws["A2"] = "=Inputs!B3"
    ws["A2"].font = Font(name=FONT, size=18, bold=True, color=NAVY)
    ws["A3"] = "Amounts in Kenya Shillings (Ksh)"
    ws["A3"].font = Font(name=FONT, size=10, italic=True, color="595959")
    _style(ws, "A4:E4", border=Border(bottom=Side(style="medium", color=NAVY)))

    # --- revenue source table (rows 9-14)
    for col, text in zip("ABCDE", ["Revenue Source", "Amount (Ksh)", "Current State Full Year",
                                   "Annual Target", "Current Percentage"]):
        ws[f"{col}9"] = text
    _style(ws, "A9:E9", fill=LIGHT, font=Font(name=FONT, size=10, bold=True, color=NAVY), align=center)
    ws.row_dimensions[9].height = 32
    sources = [("Govt. Grants", f"=D{R_OI1}", 11), ("Sales Revenue", f"=D{R_SALES}", 12),
               ("Rendering of service", f"=D{R_OI1 + 1}", 13), ("Other income", f"=D{R_OI3}", 14)]
    for i, (label, link, in_row) in enumerate(sources):
        r = 10 + i
        ws[f"A{r}"], ws[f"B{r}"] = label, link
        ws[f"C{r}"] = f"=IF(Inputs!$B$8=0,0,B{r}*12/Inputs!$B$8)"
        ws[f"D{r}"] = f"=Inputs!B{in_row}"
        ws[f"E{r}"] = f'=IF(D{r}=0,"n/a",B{r}/D{r})'
    ws["A14"] = "Total Revenue"
    for col in "BCD":
        ws[f"{col}14"] = f"=SUM({col}10:{col}13)"
    ws["E14"] = '=IF(D14=0,"n/a",B14/D14)'
    _style(ws, "A10:A14", font=base, align=left1)
    _style(ws, "B10:D14", font=base, align=right, fmt=NUM)
    _style(ws, "E10:E14", font=Font(name=FONT, size=10, bold=True, color="C00000"), align=right, fmt="0%")
    _style(ws, "A14:E14", font=Font(name=FONT, size=10, bold=True, color=NAVY),
           border=Border(top=Side(style="thin", color=NAVY), bottom=Side(style="medium", color=NAVY)))
    ws["E14"].alignment = right

    # --- KPI boxes (rows 16-17 and 19-20)
    def kpi(label_rng, value_rng, text, formula, head_color, val_fill, val_color):
        for rng in (label_rng, value_rng):
            first, last = rng.split(":")
            if first != last:
                ws.merge_cells(rng)
        ws[label_rng.split(":")[0]] = text
        ws[value_rng.split(":")[0]] = formula
        _style(ws, label_rng, fill=head_color, font=Font(name=FONT, size=8, bold=True, color="FFFFFF"), align=center)
        _style(ws, value_rng, fill=val_fill, font=Font(name="Cambria", size=16, bold=True, color=val_color),
               align=center, fmt=KSH)

    kpi("A16:A16", "A17:A17", "NET OPERATING REVENUE", f"=D{R_NOR}", TEAL, "DAEEF3", NAVY)
    kpi("B16:C16", "B17:C17", "OPERATING EXPENSES", f"=D{R_OPEX}", NAVY, LIGHT, NAVY)
    kpi("D16:E16", "D17:E17", "NET SURPLUS/(DEFICIT)", f"=D{R_NS}", RED, "F2DCDB", "C0392B")
    kpi("A19:A19", "A20:A20", "SALES REVENUE", f"=D{R_SALES}", BLUE, LIGHT, NAVY)
    kpi("B19:C19", "B20:C20", "COST OF SALES", f"=D{R_COGS}", TEAL, "DAEEF3", NAVY)
    kpi("D19:E19", "D20:E20", "GROSS PROFIT", f"=D{R_GP}", OLIVE, "D8E4BC", NAVY)
    for r, h in ((16, 18), (17, 32), (19, 18), (20, 32)):
        ws.row_dimensions[r].height = h

    # --- performance table header (rows 22-23)
    ws.merge_cells("A22:A23")
    ws["A22"] = "Financial Performance"
    ws["B22"], ws["C22"], ws["D22"], ws["E22"] = "=Inputs!B4", "Change", "=Inputs!B5", "=Inputs!B6"
    for col in "BCDE":
        ws[f"{col}23"] = "(Ksh.)"
    white = Font(name=FONT, size=10, bold=True, color="FFFFFF")
    _style(ws, "A22:D23", fill=NAVY, font=white, align=center)
    _style(ws, "E22:E23", fill=ORANGE, font=white, align=center)
    ws["A22"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[22].height = 34
    ws.row_dimensions[23].height = 18

    # --- body
    def label(r, text, bold=False):
        ws[f"A{r}"] = text
        ws[f"A{r}"].font = Font(name=FONT, size=10, bold=bold)

    def line(r, text, revenue):
        label(r, text)
        ws[f"A{r}"].alignment = left1
        sign = "-" if revenue else ""          # TB shows revenue as negative; the report shows it positive
        for col, ds in DATASETS.items():
            ws[f"{col}{r}"] = f'={sign}SUMIFS(Data!$G:$G,Data!$A:$A,"{ds}",Data!$H:$H,$A{r})'
        ws[f"C{r}"] = f"=D{r}-B{r}"
        for col in "BCDE":
            ws[f"{col}{r}"].font = base

    def subtotal(r, text, formula):
        label(r, text, bold=True)
        for col in "BCDE":
            ws[f"{col}{r}"] = formula(col)
        _style(ws, f"A{r}:E{r}", fill=LIGHT, font=Font(name=FONT, size=10, bold=True, color=NAVY),
               border=Border(top=Side(style="thin", color=NAVY), bottom=Side(style="medium", color=NAVY)))
        ws[f"A{r}"].font = Font(name=FONT, size=10, bold=True, color=NAVY, underline="single")
        ws[f"A{r}"].alignment = left1

    label(24, "Revenue", bold=True)
    line(R_SALES, SALES, True)
    line(R_COGS, COGS, False)
    subtotal(R_GP, "Gross Profit", lambda c: f"={c}{R_SALES}-{c}{R_COGS}")
    label(28, "Other Incomes", bold=True)
    for i, name in enumerate(OTHER_INCOME_LINES):
        line(R_OI1 + i, name, True)
    subtotal(R_NOR, "Net Operating Revenue", lambda c: f"={c}{R_GP}+SUM({c}{R_OI1}:{c}{R_OI3})")
    subtotal(R_TOTREV, "Total Revenue", lambda c: f"={c}{R_SALES}+SUM({c}{R_OI1}:{c}{R_OI3})")
    label(34, "Expenses", bold=True)
    for i, name in enumerate(EXPENSE_LINES):
        line(R_EXP1 + i, name, False)
    subtotal(R_OPEX, "Total Operating Expenses", lambda c: f"=SUM({c}{R_EXP1}:{c}{R_EXP2})")
    subtotal(R_NS, "Net Surplus/(Deficit)", lambda c: f"={c}{R_NOR}-{c}{R_OPEX}")
    label(R_GPM, "Gross Profit Margin", bold=True)
    label(R_NSM, "Net Surplus/(Deficit) Margin", bold=True)
    for c in "BCDE":
        ws[f"{c}{R_GPM}"] = f"=IF({c}{R_TOTREV}=0,0,{c}{R_GP}/{c}{R_TOTREV})"
        ws[f"{c}{R_NSM}"] = f"=IF({c}{R_TOTREV}=0,0,{c}{R_NS}/{c}{R_TOTREV})"
    for r in (R_GPM, R_NSM):
        ws[f"A{r}"].font = Font(name=FONT, size=10, bold=True, color=NAVY)
        ws[f"A{r}"].alignment = left1
        _style(ws, f"B{r}:E{r}", font=Font(name=FONT, size=10, bold=True, color=NAVY), align=right, fmt=PCT)

    # number format and alignment for the figures (the margin rows keep their % format)
    for r in range(24, R_NS + 1):
        for c in "BCDE":
            ws[f"{c}{r}"].number_format = NUM
            ws[f"{c}{r}"].alignment = right

    ws.print_area = f"A1:E{R_NSM}"
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


# ------------------------------------------------------------------ public
def build_report(current, previous=None, comparative=None, *, title="", headings=None, targets=None,
                 months_elapsed=None):
    """Return the finished workbook as bytes.

    current / previous / comparative : DataFrames from cleaner.clean_tb (previous and comparative optional)
    headings : dict with optional keys previous, current, comparative (blank = default)
    targets  : four annual targets [grants, sales, rendering of service, other income]
    """
    headings = headings or {}
    cur_date, prev_date = _report_date(current), _report_date(previous)
    h = {
        "current": headings.get("current") or (f"Period Ending {pretty_date(cur_date)}" if cur_date else "Current Period"),
        "previous": headings.get("previous") or (f"Period Ending {pretty_date(prev_date)}" if prev_date else "Previous Period"),
        "comparative": headings.get("comparative") or "Comparative Period",
    }
    months = months_elapsed if months_elapsed else default_months_elapsed(cur_date)
    targets = list(targets or [0, 0, 0, 0]) + [0] * 4

    wb = Workbook()
    ws, inputs, data = wb.active, wb.create_sheet("Inputs"), wb.create_sheet("Data")
    ws.title = "Report"
    _write_data(data, {"Previous": previous, "Current": current, "Comparative": comparative})
    _write_inputs(inputs, title or "Financial Performance Report", h, targets[:4], months)
    _write_report(ws)
    wb.calculation = CalcProperties(fullCalcOnLoad=True)   # Excel calculates every formula on opening
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()