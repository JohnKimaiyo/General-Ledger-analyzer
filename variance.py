"""Compare GL accounts between a current and a prior period and flag large movements (Excel report).

Sheets
  Summary  - flagging rules (yellow inputs), counts, largest movements, variance by category
  Variance - one row per GL account with live formulas and flags
  Data     - the TB lines behind it (Dataset = Current or Prior)
"""
import io

import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet.properties import PageSetupProperties

from cleaner import TBError

DEFAULT_MIN_AMOUNT = 10_000_000   # Ksh: a GL must move by at least this to be flagged
DEFAULT_MIN_PCT = 0.20            # ...and by at least this share of its prior balance
DEFAULT_HIGH_MULTIPLE = 5         # HIGH priority when the move is this many times the minimum amount

NAVY, LIGHT = "1F3864", "DCE6F1"
FONT = "Calibri"
NUM = "#,##0;-#,##0;0"
PCT = "0.0%;-0.0%;0.0%"
TEXT_COLS = ["Ledger Code", "Description", "Statement", "Category Group", "Category", "Business Area"]


# ------------------------------------------------------------------ preparing the two periods
def _lines(df, amount_col="Amount"):
    out = df.copy()
    for col in TEXT_COLS:
        out[col] = out[col].fillna("").astype(str) if col in out else ""
    out["Amount"] = pd.to_numeric(out[amount_col], errors="coerce").fillna(0.0)
    return out[TEXT_COLS + ["Amount"]]


def prepare(current, prior):
    """Return (current lines, prior lines, description of where the prior figures came from)."""
    cur = _lines(current)
    if prior is not None:
        return cur, _lines(prior), "Prior-period TB file"
    if "Comparison Amount" not in current or current["Comparison Amount"].isna().all():
        raise TBError("There is no prior period to compare. Upload a prior-period TB in the second box, "
                      "or use the SAP extract that has a comparison period.")
    cmp_ = current.copy()
    cmp_["Comparison Amount"] = cmp_["Comparison Amount"].fillna(0)
    if (cmp_["Amount"] - cmp_["Comparison Amount"]).abs().max() < 0.5:
        raise TBError("The comparison column in this SAP extract is identical to the reporting column, so every "
                      "variance would be zero. Re-run the SAP report with a different comparison period, or "
                      "upload a prior-period TB in the second box.")
    return cur, _lines(cmp_, "Comparison Amount"), "SAP comparison column"


def _label(info, fallback):
    if not info or "fiscal_year" not in info:
        return fallback
    text = f"FY{info['fiscal_year']} periods {info['period']}"
    return text + (f", extracted {info['report_date']}" if info.get("report_date") else "")


def _ledger_table(cur, pri):
    """One row per ledger code, biggest absolute movement first (the order the Variance sheet uses)."""
    c, p = cur.groupby("Ledger Code").Amount.sum(), pri.groupby("Ledger Code").Amount.sum()
    meta = (pd.concat([pri.drop_duplicates("Ledger Code"), cur.drop_duplicates("Ledger Code")])
            .drop_duplicates("Ledger Code", keep="last").set_index("Ledger Code"))
    t = pd.DataFrame({"cur": c, "pri": p}).fillna(0).join(meta[["Description", "Statement", "Category Group", "Category"]])
    t["abs"] = (t.cur - t.pri).abs()
    return t.reset_index().rename(columns={"index": "Ledger Code"}).sort_values(
        ["abs", "Ledger Code"], ascending=[False, True]).reset_index(drop=True)


# ------------------------------------------------------------------ sheets
def _header(ws, ref):
    for row in ws[ref]:
        for c in row:
            c.fill = PatternFill("solid", start_color=NAVY, end_color=NAVY)
            c.font = Font(name=FONT, bold=True, color="FFFFFF")
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _write_data(ws, cur, pri):
    ws.append(["Dataset", "Ledger Code", "Description", "Statement", "Category Group", "Category",
               "Amount (SAP sign)", "Business Area"])
    for name, df in (("Current", cur), ("Prior", pri)):
        for r in df.to_dict("records"):
            ws.append([name, r["Ledger Code"], r["Description"], r["Statement"], r["Category Group"],
                       r["Category"], float(r["Amount"]), r["Business Area"]])
    _header(ws, "A1:H1")
    for col, w in zip("ABCDEFGH", (11, 13, 46, 32, 22, 44, 20, 14)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2, min_col=7, max_col=7):
        row[0].number_format = "#,##0.00;-#,##0.00"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def _write_variance(ws, table):
    heads = ["Ledger Code", "Description", "Statement", "Category Group", "Category", "Prior", "Current",
             "Variance", "Variance %", "Abs Variance", "Flag", "Reason"]
    ws.append(heads)
    _header(ws, "A1:L1")
    ws.row_dimensions[1].height = 30
    for i, rec in enumerate(table.to_dict("records"), start=2):
        ws.append([rec["Ledger Code"], rec["Description"], rec["Statement"], rec["Category Group"], rec["Category"]])
        ws[f"F{i}"] = f'=SUMIFS(Data!$G:$G,Data!$A:$A,"Prior",Data!$B:$B,$A{i})'
        ws[f"G{i}"] = f'=SUMIFS(Data!$G:$G,Data!$A:$A,"Current",Data!$B:$B,$A{i})'
        ws[f"H{i}"] = f"=G{i}-F{i}"
        ws[f"I{i}"] = f'=IF(F{i}=0,"",H{i}/ABS(F{i}))'
        ws[f"J{i}"] = f"=ABS(H{i})"
        ws[f"K{i}"] = (f'=IF(J{i}<Summary!$C$5,"",IF(OR(J{i}>=Summary!$C$6*ABS(F{i}),F{i}*G{i}<0),'
                       f'IF(J{i}>=Summary!$C$7*Summary!$C$5,"HIGH","REVIEW"),""))')
        ws[f"L{i}"] = (f'=IF(K{i}="","",IF(F{i}=0,"New balance (nil in prior period)",IF(G{i}=0,"Cleared to nil",'
                       f'IF(F{i}*G{i}<0,"Sign flipped (Dr/Cr)",IF(G{i}<0,"Credit ","Debit ")&IF(ABS(G{i})>ABS(F{i}),"balance up ","balance down ")'
                       f'&TEXT(ABS(H{i})/ABS(F{i}),"0%")))))')
        for col in "FGHJ":
            ws[f"{col}{i}"].number_format = NUM
        ws[f"I{i}"].number_format = PCT
        ws[f"K{i}"].alignment = Alignment(horizontal="center")
        for c in ws[f"A{i}:L{i}"][0]:
            c.font = Font(name=FONT, size=10)
    last = len(table) + 1
    for col, w in zip("ABCDEFGHIJKL", (13, 44, 30, 22, 44, 18, 18, 18, 12, 18, 10, 36)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:L{last}"
    ws.conditional_formatting.add(f"A2:L{last}", FormulaRule(
        formula=['$K2="HIGH"'], fill=PatternFill("solid", start_color="F8CBCB", end_color="F8CBCB")))
    ws.conditional_formatting.add(f"A2:L{last}", FormulaRule(
        formula=['$K2="REVIEW"'], fill=PatternFill("solid", start_color="FFF2CC", end_color="FFF2CC")))
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_title_rows = "1:1"


def _section(ws, row, text):
    ws[f"A{row}"] = text
    ws[f"A{row}"].font = Font(name=FONT, size=12, bold=True, color=NAVY)
    for col in "ABCDEFG":
        ws[f"{col}{row}"].border = Border(bottom=Side(style="medium", color=NAVY))


def _write_summary(ws, table, title, subtitle, c_label, p_label, source, min_amount, min_pct, high_multiple):
    for col, w in zip("ABCDEFG", (22, 46, 20, 20, 20, 12, 14)):
        ws.column_dimensions[col].width = w
    ws.sheet_view.showGridLines = False
    base = Font(name=FONT, size=10)
    ws["A1"] = title
    ws["A1"].font = Font(name=FONT, size=18, bold=True, color=NAVY)
    ws["A2"] = subtitle
    ws["A2"].font = Font(name=FONT, size=10, italic=True, color="595959")

    # flagging rules (inputs)
    _section(ws, 4, "Flagging rules")
    rules = [(5, "Minimum variance to flag (Ksh)", min_amount, "#,##0"),
             (6, "Minimum % change to flag", min_pct, "0%"),
             (7, "HIGH priority at this multiple of the minimum variance", high_multiple, "0.0")]
    for r, label, value, fmt in rules:
        ws[f"A{r}"] = label
        ws[f"A{r}"].font = base
        c = ws[f"C{r}"]
        c.value = value
        c.number_format = fmt
        c.font = Font(name=FONT, size=10, color="0000FF")
        c.fill = PatternFill("solid", start_color="FFFF99", end_color="FFFF99")
    ws.merge_cells("A8:G8")
    ws["A8"] = ("A GL account is flagged when it moves by at least the minimum amount AND by at least the minimum % of its "
                "prior balance. New balances and accounts that flip between debit and credit are flagged on the amount alone. "
                "Change the yellow cells and every flag recalculates.")
    ws["A8"].font = Font(name=FONT, size=9, italic=True, color="595959")
    ws["A8"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[8].height = 38

    _section(ws, 10, "Periods compared")
    for r, label, value in ((11, "Current", c_label), (12, "Prior", p_label), (13, "Prior figures from", source)):
        ws[f"A{r}"] = label
        ws[f"A{r}"].font = base
        ws[f"C{r}"] = value
        ws[f"C{r}"].font = base
    ws["A14"] = "Amounts are in KES with the SAP sign (debit +, credit -). Variance = Current - Prior, so a growing credit balance shows as a negative variance."
    ws["A14"].font = Font(name=FONT, size=9, italic=True, color="595959")

    _section(ws, 16, "Results")
    results = [(17, "GL accounts compared", "=COUNTA(Variance!$A:$A)-1", "#,##0"),
               (18, "Flagged HIGH", '=COUNTIF(Variance!$K:$K,"HIGH")', "#,##0"),
               (19, "Flagged REVIEW", '=COUNTIF(Variance!$K:$K,"REVIEW")', "#,##0"),
               (20, "Total absolute variance flagged (Ksh)",
                '=SUMIFS(Variance!$J:$J,Variance!$K:$K,"HIGH")+SUMIFS(Variance!$J:$J,Variance!$K:$K,"REVIEW")', NUM)]
    for r, label, formula, fmt in results:
        ws[f"A{r}"] = label
        ws[f"A{r}"].font = base
        ws[f"C{r}"] = formula
        ws[f"C{r}"].number_format = fmt
        ws[f"C{r}"].font = Font(name=FONT, size=10, bold=True)

    # largest movements (the Variance sheet is already sorted by absolute variance)
    _section(ws, 22, "Largest movements")
    for col, text in zip("ABCDEF", ["Ledger Code", "Description", "Prior", "Current", "Variance", "Flag"]):
        ws[f"{col}23"] = text
    _header(ws, "A23:F23")
    n_top = min(10, len(table))
    for k in range(n_top):
        r, v = 24 + k, 2 + k
        for col, src in zip("ABCDEF", "ABFGHK"):
            ws[f"{col}{r}"] = f"=Variance!{src}{v}"
            ws[f"{col}{r}"].font = base
        for col in "CDE":
            ws[f"{col}{r}"].number_format = NUM
        ws[f"F{r}"].alignment = Alignment(horizontal="center")
    top_end = 23 + n_top

    # by category
    cat = (table.groupby("Category", sort=False).agg(group=("Category Group", "first"), cur=("cur", "sum"), pri=("pri", "sum")))
    cat["abs"] = (cat.cur - cat.pri).abs()
    cat = cat.sort_values("abs", ascending=False)
    start = top_end + 3
    _section(ws, start - 1, "Variance by category")
    for col, text in zip("ABCDEFG", ["Category Group", "Category", "Prior", "Current", "Variance", "Variance %", "Flagged GLs"]):
        ws[f"{col}{start}"] = text
    _header(ws, f"A{start}:G{start}")
    for k, (name, rec) in enumerate(cat.iterrows(), start=start + 1):
        ws[f"A{k}"], ws[f"B{k}"] = rec["group"], name
        ws[f"C{k}"] = f"=SUMIFS(Variance!$F:$F,Variance!$E:$E,$B{k})"
        ws[f"D{k}"] = f"=SUMIFS(Variance!$G:$G,Variance!$E:$E,$B{k})"
        ws[f"E{k}"] = f"=D{k}-C{k}"
        ws[f"F{k}"] = f'=IF(C{k}=0,"",E{k}/ABS(C{k}))'
        ws[f"G{k}"] = (f'=COUNTIFS(Variance!$E:$E,$B{k},Variance!$K:$K,"HIGH")'
                       f'+COUNTIFS(Variance!$E:$E,$B{k},Variance!$K:$K,"REVIEW")')
        for col in "ABCDEFG":
            ws[f"{col}{k}"].font = base
        for col in "CDE":
            ws[f"{col}{k}"].number_format = NUM
        ws[f"F{k}"].number_format = PCT
        ws[f"G{k}"].alignment = Alignment(horizontal="center")
    ws.conditional_formatting.add(f"F24:F{top_end}", FormulaRule(
        formula=['$F24="HIGH"'], fill=PatternFill("solid", start_color="F8CBCB", end_color="F8CBCB")))
    ws.conditional_formatting.add(f"F24:F{top_end}", FormulaRule(
        formula=['$F24="REVIEW"'], fill=PatternFill("solid", start_color="FFF2CC", end_color="FFF2CC")))
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


# ------------------------------------------------------------------ public
def build_variance_report(current, prior=None, *, current_info=None, prior_info=None, title="",
                          current_label="", prior_label="", min_amount=DEFAULT_MIN_AMOUNT,
                          min_pct=DEFAULT_MIN_PCT, high_multiple=DEFAULT_HIGH_MULTIPLE):
    """Return the finished workbook as bytes.

    current / prior : DataFrames from cleaner.load_tb. If prior is None, the SAP comparison column in
                      `current` is used as the prior period.
    """
    cur, pri, source = prepare(current, prior)
    table = _ledger_table(cur, pri)

    c_label = current_label or _label(current_info, "Current period")
    if prior is None:
        cp = (current_info or {}).get("comparison_period")
        default_prior = f"SAP comparison period {cp}" if cp else "Prior period"
    else:
        default_prior = _label(prior_info, "Prior period")
    p_label = prior_label or default_prior
    title = title or "GL Variance Analysis"

    wb = Workbook()
    ws, var, data = wb.active, wb.create_sheet("Variance"), wb.create_sheet("Data")
    ws.title = "Summary"
    _write_data(data, cur, pri)
    _write_variance(var, table)
    _write_summary(ws, table, title, f"{c_label} compared with {p_label}", c_label, p_label, source,
                   min_amount, min_pct, high_multiple)
    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()