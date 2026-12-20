"""Ledger analysis of GL line items (journal level).

Input : an export of GL line items (one row per posting: account, document, dates, D/C, amount).
Output: an Excel workbook with four sheets
  Summary    - rules (yellow cells are live inputs), data profile, results, monthly activity, largest movements
  GL Monthly - net movement per GL account per period, with a current-vs-prior flag (live formulas)
  Exceptions - individual line items caught by the journal tests (values, set when the report is built)
  Data       - the line items behind everything
"""
import io
import re
from dataclasses import dataclass

import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet.properties import PageSetupProperties

from cleaner import TBError

NAVY = "1F3864"
FONT = "Calibri"
NUM = "#,##0;-#,##0;0"
PCT = "0.0%;-0.0%;0.0%"
MAX_EXCEPTIONS = 5000        # the Exceptions sheet lists at most this many lines
DUP_MIN = 10_000             # duplicates smaller than this are ignored
OUTLIER_MIN = 1_000_000      # outliers smaller than this are ignored
OUTLIER_MIN_LINES = 20       # an account needs this many lines before outliers are judged

TESTS = ["Large posting", "Round amount", "Duplicate", "Weekend", "Late posting",
         "Period mismatch", "Outlier", "Unbalanced document"]


@dataclass
class Settings:
    current_period: int = None        # blank = latest period in the file
    prior_period: int = None          # blank = the period before it
    min_amount: float = 10_000_000    # a GL must move by at least this (Ksh)...
    min_pct: float = 0.50             # ...and by at least this share of the prior period's movement
    high_multiple: float = 5          # HIGH when the move is this many times the minimum amount, whatever the %
    large_amount: float = 100_000_000   # single line at least this large
    round_base: float = 1_000_000       # single line that is an exact multiple of this (0 = off)
    late_days: int = 5                  # posted more than this many days after the document date
    outlier_z: float = 5.0              # line more than this many std devs above the account's mean line size


# ------------------------------------------------------------------ reading the file
ALIASES = {
    "Account": {"glaccount", "account", "glaccountnumber"},
    "Account Text": {"glaccounttext", "glaccountdescription", "accounttext", "glaccountname", "description"},
    "Business Area": {"businessarea"},
    "FS Item": {"fsitem", "fsitemtext", "fsitemdescription", "category"},
    "Doc Number": {"documentnumber", "docnumber", "documentno", "docno"},
    "Line Item": {"lineitem", "line"},
    "Doc Type": {"doctype", "documenttype"},
    "Doc Date": {"documentdate"},
    "Posting Date": {"postingdate", "postdate"},
    "Period": {"period", "postingperiod"},
    "DC": {"dc", "debitcredit", "debitcreditindicator"},
    "Amount": {"amountkes", "amount", "amountinlocalcurrency", "amountinlc"},
    "Reference": {"reference"},
    "Item Text": {"itemtext", "text", "linetext"},
}
TEXT_FIELDS = ["Account", "Account Text", "Business Area", "FS Item", "Doc Number", "Doc Type", "DC", "Reference", "Item Text"]


def _norm(name):
    return re.sub(r"[^a-z0-9]", "", str(name).lower())


def load_line_items(source, name=""):
    """Read a GL line-item export (.xlsx or .csv). Returns (DataFrame, info)."""
    csv = name.lower().endswith(".csv")
    if csv:
        header = pd.read_csv(source, nrows=0).columns
        source.seek(0)
        sheet = None
    else:
        xl = pd.ExcelFile(source)
        sheet = next((s for s in xl.sheet_names if "line" in s.lower()), xl.sheet_names[0])
        header = pd.read_excel(xl, sheet_name=sheet, nrows=0).columns

    mapping = {}
    for col in header:
        for std, names in ALIASES.items():
            if _norm(col) in names and std not in mapping.values():
                mapping[col] = std
    missing = [f for f in ("Account", "Posting Date", "Amount") if f not in mapping.values()]
    if missing:
        raise TBError("This does not look like a GL line-item export. Missing: " + ", ".join(missing)
                      + ". Expected columns such as G/L Account, Posting Date and Amount.")

    text_cols = {c: str for c, std in mapping.items() if std in TEXT_FIELDS}
    df = (pd.read_csv(source, dtype=text_cols) if csv else pd.read_excel(xl, sheet_name=sheet, dtype=text_cols))
    df = df[list(mapping)].rename(columns=mapping)
    for std in ALIASES:
        if std not in df:
            df[std] = pd.NA

    df["Posting Date"] = pd.to_datetime(df["Posting Date"], errors="coerce")
    df["Doc Date"] = pd.to_datetime(df["Doc Date"], errors="coerce")
    df["Amount"] = pd.to_numeric(df["Amount"].astype(str).str.replace(",", "", regex=False), errors="coerce")
    for col in TEXT_FIELDS:
        df[col] = df[col].fillna("").astype(str).str.strip()
    df["Account"] = df["Account"].str.replace(r"\.0$", "", regex=True)

    before = len(df)
    df = df[(df["Account"] != "") & df["Amount"].notna() & df["Posting Date"].notna()].reset_index(drop=True)
    if df.empty:
        raise TBError("No usable line items were found (account, posting date and amount are required).")

    # amounts exported without a sign: take it from the D/C indicator (S = debit, H = credit)
    if (df["Amount"] >= 0).all() and (df["DC"].str.upper() == "H").any():
        df.loc[df["DC"].str.upper() == "H", "Amount"] *= -1
    df["DC"] = df["DC"].where(df["DC"] != "", df["Amount"].map(lambda a: "S" if a >= 0 else "H"))
    df["Period"] = pd.to_numeric(df["Period"], errors="coerce")
    df["Period"] = df["Period"].fillna(df["Posting Date"].dt.month).astype(int)
    df["Line Item"] = pd.to_numeric(df["Line Item"], errors="coerce")

    info = {
        "file": name, "lines": len(df), "skipped": before - len(df),
        "accounts": df["Account"].nunique(), "documents": df.loc[df["Doc Number"] != "", "Doc Number"].nunique(),
        "periods": sorted(df["Period"].unique().tolist()),
        "first": df["Posting Date"].min(), "last": df["Posting Date"].max(),
    }
    return df, info


# ------------------------------------------------------------------ journal tests
def find_exceptions(df, s):
    """Flag individual line items. Returns (flagged lines, count per test, total flagged before the cap)."""
    abs_amt = df["Amount"].abs()
    flags = pd.DataFrame(False, index=df.index, columns=TESTS)

    flags["Large posting"] = abs_amt >= s.large_amount

    if s.round_base > 0:
        cents = (abs_amt * 100).round().astype("int64")
        flags["Round amount"] = (abs_amt >= s.round_base) & (cents % round(s.round_base * 100) == 0)

    key = [df["Account"], df["Amount"].round(2), df["Posting Date"].dt.normalize()]
    same = df.groupby(key)["Doc Number"]
    count = same.transform("nunique") if (df["Doc Number"] != "").any() else same.transform("size")
    flags["Duplicate"] = (count > 1) & (abs_amt >= DUP_MIN)

    flags["Weekend"] = df["Posting Date"].dt.weekday >= 5

    gap = (df["Posting Date"] - df["Doc Date"]).dt.days
    flags["Late posting"] = (gap > s.late_days) | (gap < 0)

    offset = (df["Posting Date"].dt.month - df["Period"]) % 12      # usual month-to-period offset
    flags["Period mismatch"] = offset != offset.mode().iloc[0]

    stats = abs_amt.groupby(df["Account"])
    limit = stats.transform("mean") + s.outlier_z * stats.transform("std").fillna(0)
    flags["Outlier"] = (stats.transform("size") >= OUTLIER_MIN_LINES) & (abs_amt > limit) & (abs_amt >= OUTLIER_MIN)

    has_doc = df["Doc Number"] != ""
    flags["Unbalanced document"] = has_doc & (df.groupby("Doc Number")["Amount"].transform("sum").abs() > 0.5)

    hit = flags.any(axis=1)
    exc = df[hit].copy()
    exc["Tests"] = flags[hit].apply(lambda r: "; ".join(t for t in TESTS if r[t]), axis=1)
    exc["n"] = flags[hit].sum(axis=1)
    exc["abs"] = abs_amt[hit]
    for t in TESTS:
        exc[t] = flags.loc[hit, t].map({True: "Yes", False: ""})
    exc = exc.sort_values(["n", "abs"], ascending=False)
    return exc.head(MAX_EXCEPTIONS), int(hit.sum())


# ------------------------------------------------------------------ sheets
def _header(ws, ref):
    for row in ws[ref]:
        for c in row:
            c.fill = PatternFill("solid", start_color=NAVY, end_color=NAVY)
            c.font = Font(name=FONT, bold=True, color="FFFFFF")
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _fill(color):
    return PatternFill("solid", start_color=color, end_color=color)


def _write_data(ws, df):
    ws.append(["Posting Date", "Period", "G/L Account", "Account Text", "FS Item", "Document Number", "Line Item",
               "Doc Type", "D/C", "Amount (SAP sign)", "Business Area", "Document Date", "Reference", "Item Text"])
    for r in df.to_dict("records"):
        ws.append([r["Posting Date"].to_pydatetime(), r["Period"], r["Account"], r["Account Text"], r["FS Item"],
                   r["Doc Number"], None if pd.isna(r["Line Item"]) else int(r["Line Item"]), r["Doc Type"], r["DC"],
                   float(r["Amount"]), r["Business Area"],
                   None if pd.isna(r["Doc Date"]) else r["Doc Date"].to_pydatetime(), r["Reference"], r["Item Text"]])
    _header(ws, "A1:N1")
    for col, w in zip("ABCDEFGHIJKLMN", (12, 8, 12, 40, 36, 16, 9, 9, 6, 20, 10, 12, 16, 40)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2, max_col=12):
        row[0].number_format = "yyyy-mm-dd"
        row[9].number_format = "#,##0.00;-#,##0.00"
        row[11].number_format = "yyyy-mm-dd"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def _write_exceptions(ws, exc):
    heads = ["Tests", "Posting Date", "Period", "Document Number", "Line Item", "Doc Type", "G/L Account",
             "Account Text", "FS Item", "D/C", "Amount", "Item Text", "Reference"] + TESTS
    ws.append(heads)
    _header(ws, f"A1:{L(len(heads))}1")
    ws.row_dimensions[1].height = 30
    for r in exc.to_dict("records"):
        ws.append([r["Tests"], r["Posting Date"].to_pydatetime(), r["Period"], r["Doc Number"],
                   None if pd.isna(r["Line Item"]) else int(r["Line Item"]), r["Doc Type"], r["Account"],
                   r["Account Text"], r["FS Item"], r["DC"], float(r["Amount"]), r["Item Text"], r["Reference"]]
                  + [r[t] for t in TESTS])
    for row in ws.iter_rows(min_row=2, max_col=11):
        row[1].number_format = "yyyy-mm-dd"
        row[10].number_format = "#,##0.00;-#,##0.00"
    for col, w in zip("ABCDEFGHIJKLM", (34, 12, 8, 16, 9, 9, 12, 40, 36, 6, 20, 40, 16)):
        ws.column_dimensions[col].width = w
    for i in range(len(TESTS)):
        ws.column_dimensions[L(14 + i)].width = 12
        for row in ws.iter_rows(min_row=2, min_col=14 + i, max_col=14 + i):
            row[0].alignment = Alignment(horizontal="center")
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions


def _write_gl_monthly(ws, df, periods, cur, pri):
    """One row per GL account: net movement in each period, then the current-vs-prior comparison."""
    n = len(periods)
    first, last = 4, 3 + n
    c_total, c_avg, c_prior, c_cur, c_var, c_pct, c_abs, c_flag, c_reason, c_rank = range(last + 1, last + 11)
    fl, ll = L(first), L(last)

    by = df.groupby(["Account", "Period"]).Amount.sum().unstack(fill_value=0).reindex(columns=periods, fill_value=0)
    meta = pd.DataFrame({
        "text": df[df["Account Text"] != ""].groupby("Account")["Account Text"].first(),
        "fs": df[df["FS Item"] != ""].groupby("Account")["FS Item"].agg(lambda s: s.mode().iloc[0]),
    }).reindex(by.index).fillna("")
    order = (by[cur] - by[pri]).abs().sort_values(ascending=False, kind="stable").index    # biggest movement first
    accounts = list(order)
    last_row = len(accounts) + 1

    ws.append(["G/L Account", "Account Text", "FS Item"] + periods
              + ["Total", "Avg of other periods", "Prior", "Current", "Variance", "Variance %", "Abs Variance",
                 "Flag", "Reason", "Rank"])
    _header(ws, f"A1:{L(c_rank)}1")
    ws.row_dimensions[1].height = 30
    for c in range(first, last + 1):
        ws.cell(1, c).number_format = '"P"0'

    for i, acct in enumerate(accounts, start=2):
        ws.cell(i, 1, acct)
        ws.cell(i, 2, meta.at[acct, "text"])
        ws.cell(i, 3, meta.at[acct, "fs"])
        for c in range(first, last + 1):
            ws.cell(i, c, f"=SUMIFS(Data!$J:$J,Data!$C:$C,$A{i},Data!$B:$B,{L(c)}$1)")
        rng, hdr = f"${fl}{i}:${ll}{i}", f"${fl}$1:${ll}$1"
        P, C = f"{L(c_prior)}{i}", f"{L(c_cur)}{i}"
        V, A = f"{L(c_var)}{i}", f"{L(c_abs)}{i}"
        K = f"{L(c_flag)}{i}"
        ws.cell(i, c_total, f"=SUM({fl}{i}:{ll}{i})")
        ws.cell(i, c_avg, f"=IF(COLUMNS({rng})<2,0,({L(c_total)}{i}-{C})/(COLUMNS({rng})-1))")
        ws.cell(i, c_prior, f"=IFERROR(INDEX({rng},MATCH(Summary!$C$6,{hdr},0)),0)")
        ws.cell(i, c_cur, f"=IFERROR(INDEX({rng},MATCH(Summary!$C$5,{hdr},0)),0)")
        ws.cell(i, c_var, f"={C}-{P}")
        ws.cell(i, c_pct, f'=IF({P}=0,"",{V}/ABS({P}))')
        ws.cell(i, c_abs, f"=ABS({V})")
        ws.cell(i, c_flag, f'=IF({A}<Summary!$C$7,"",IF({A}>=Summary!$C$9*Summary!$C$7,"HIGH",'
                           f'IF(OR({A}>=Summary!$C$8*ABS({P}),{P}*{C}<0),"REVIEW","")))')
        ws.cell(i, c_reason, f'=IF({K}="","",IF({P}=0,"No movement in prior period",IF({C}=0,"No movement in current period",'
                             f'IF({P}*{C}<0,"Movement flipped Dr/Cr",IF({C}<0,"Net credit ","Net debit ")'
                             f'&IF(ABS({C})>ABS({P}),"up ","down ")&TEXT(ABS({V})/ABS({P}),"0%")))))')
        ws.cell(i, c_rank, f"=RANK({A},${L(c_abs)}$2:${L(c_abs)}${last_row})+COUNTIF(${L(c_abs)}$2:{A},{A})-1")
        for c in list(range(first, last + 1)) + [c_total, c_avg, c_prior, c_cur, c_var, c_abs]:
            ws.cell(i, c).number_format = NUM
        ws.cell(i, c_pct).number_format = PCT
        ws.cell(i, c_flag).alignment = Alignment(horizontal="center")
        for c in range(1, c_rank + 1):
            ws.cell(i, c).font = Font(name=FONT, size=10)

    for c, w in [(1, 12), (2, 40), (3, 34)] + [(c, 15) for c in range(first, last + 1)] + [
            (c_total, 16), (c_avg, 16), (c_prior, 16), (c_cur, 16), (c_var, 16), (c_pct, 11), (c_abs, 16),
            (c_flag, 10), (c_reason, 34), (c_rank, 7)]:
        ws.column_dimensions[L(c)].width = w
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{L(c_rank)}{last_row}"
    rows = f"A2:{L(c_rank)}{last_row}"
    ws.conditional_formatting.add(rows, FormulaRule(formula=[f'${L(c_flag)}2="HIGH"'], fill=_fill("F8CBCB")))
    ws.conditional_formatting.add(rows, FormulaRule(formula=[f'${L(c_flag)}2="REVIEW"'], fill=_fill("FFF2CC")))
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    return {"flag": L(c_flag), "rank": L(c_rank), "prior": L(c_prior), "cur": L(c_cur), "var": L(c_var),
            "abs": L(c_abs), "last_row": last_row}


def _section(ws, row, text):
    ws[f"A{row}"] = text
    ws[f"A{row}"].font = Font(name=FONT, size=12, bold=True, color=NAVY)
    for col in "ABCDEFG":
        ws[f"{col}{row}"].border = Border(bottom=Side(style="medium", color=NAVY))


def _write_summary(ws, info, s, cur, pri, periods, months, gl, doc_types, total_flagged, shown, title):
    base = Font(name=FONT, size=10)
    bold = Font(name=FONT, size=10, bold=True)
    note = Font(name=FONT, size=9, italic=True, color="595959")
    for col, w in zip("ABCDEFG", (22, 46, 20, 20, 20, 18, 14)):
        ws.column_dimensions[col].width = w
    ws.sheet_view.showGridLines = False

    def put(ref, value, font=base, fmt=None):
        ws[ref] = value
        ws[ref].font = font
        if fmt:
            ws[ref].number_format = fmt

    n = len(periods)
    m0, m1 = 44, 43 + n                      # monthly table rows
    put("A1", title, Font(name=FONT, size=18, bold=True, color=NAVY))
    put("A2", f"{info['file']}  |  posting dates {info['first']:%d %b %Y} to {info['last']:%d %b %Y}  |  "
              f"amounts in KES, SAP sign (debit +, credit -)", note)

    _section(ws, 4, "Month-on-month comparison and flagging rules")
    inputs = [(5, "Current period (number)", cur, "0"), (6, "Prior period (number)", pri, "0"),
              (7, "Minimum movement to flag (Ksh)", s.min_amount, "#,##0"),
              (8, "Minimum % change to flag", s.min_pct, "0%"),
              (9, "HIGH at this multiple of the minimum movement", s.high_multiple, "0.0")]
    for r, label, value, fmt in inputs:
        put(f"A{r}", label)
        put(f"C{r}", value, Font(name=FONT, size=10, color="0000FF"), fmt)
        ws[f"C{r}"].fill = _fill("FFFF99")
    for r in (5, 6):
        put(f"D{r}", f'=IFERROR(INDEX($B${m0}:$B${m1},MATCH(C{r},$A${m0}:$A${m1},0)),"period not in data")', note)
    ws.merge_cells("A10:G10")
    put("A10", "Each GL account's net movement in the current period is compared with the prior period. REVIEW: the difference is at "
               "least the minimum amount AND at least the minimum % of the prior movement (no prior movement, or a switch between "
               "debit and credit, counts on the amount alone). HIGH: the difference is at least the multiple of the minimum amount, "
               "whatever the %. Change the yellow cells and the flags, ranking and largest-movements table recalculate.", note)
    ws["A10"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[10].height = 40

    _section(ws, 12, "Line-item tests (applied when this report was built)")
    tests = [(13, "Large posting", f"a single line of {s.large_amount:,.0f} or more"),
             (14, "Round amount", f"an exact multiple of {s.round_base:,.0f}" if s.round_base > 0 else "switched off"),
             (15, "Late posting", f"posted more than {s.late_days} days after the document date, or before it"),
             (16, "Outlier", f"more than {s.outlier_z:g} standard deviations above the account's mean line size "
                             f"(accounts with {OUTLIER_MIN_LINES}+ lines, lines of {OUTLIER_MIN:,.0f}+)"),
             (17, "Duplicate", f"same account, amount and posting date in different documents (lines of {DUP_MIN:,.0f}+)"),
             (18, "Also tested", "weekend postings, posting date outside the usual month-to-period pattern, unbalanced documents")]
    for r, label, text in tests:
        put(f"A{r}", label)
        put(f"C{r}", text)

    _section(ws, 20, "Data profile")
    put("A21", "Line items")
    put("C21", "=COUNTA(Data!$A:$A)-1", bold, "#,##0")
    put("A22", "Documents")
    put("C22", info["documents"], bold, "#,##0")
    put("A23", "GL accounts")
    put("C23", "=COUNTA('GL Monthly'!$A:$A)-1", bold, "#,##0")
    put("A24", "Total debits (Ksh)")
    put("C24", '=SUMIFS(Data!$J:$J,Data!$J:$J,">0")', bold, NUM)
    put("A25", "Total credits (Ksh)")
    put("C25", '=SUMIFS(Data!$J:$J,Data!$J:$J,"<0")', bold, NUM)
    put("A26", "Net (should be 0)")
    put("C26", "=C24+C25", bold, "#,##0.00;-#,##0.00;0.00")
    if info["skipped"]:
        put("D21", f"{info['skipped']} rows skipped (missing account, date or amount)", note)

    _section(ws, 28, "Results")
    flag = f"'GL Monthly'!${gl['flag']}:${gl['flag']}"
    absv = f"'GL Monthly'!${gl['abs']}:${gl['abs']}"
    results = [(29, "GL accounts flagged HIGH", f'=COUNTIF({flag},"HIGH")'),
               (30, "GL accounts flagged REVIEW", f'=COUNTIF({flag},"REVIEW")'),
               (31, "Absolute movement flagged (Ksh)", f'=SUMIFS({absv},{flag},"HIGH")+SUMIFS({absv},{flag},"REVIEW")'),
               (32, "Line items caught by the tests", "=COUNTA(Exceptions!$A:$A)-1")]
    for r, label, formula in results:
        put(f"A{r}", label)
        put(f"C{r}", formula, bold, NUM if r == 31 else "#,##0")
    if total_flagged > shown:
        put("D32", f"{total_flagged:,} lines were caught; the Exceptions sheet lists the top {shown:,}", note)
    for k, t in enumerate(TESTS):
        r = 33 + k
        col = L(14 + k)
        put(f"A{r}", t)
        put(f"C{r}", f'=COUNTIF(Exceptions!${col}:${col},"Yes")', base, "#,##0")
        ws[f"A{r}"].alignment = Alignment(indent=1)

    _section(ws, 42, "Monthly activity")
    for col, text in zip("ABCDEF", ["Period", "Month", "Lines", "Debits", "Credits", "Net"]):
        ws[f"{col}43"] = text
    _header(ws, "A43:F43")
    for k, p in enumerate(periods):
        r = m0 + k
        put(f"A{r}", p, base, "0")
        put(f"B{r}", months[p])
        put(f"C{r}", f"=COUNTIFS(Data!$B:$B,$A{r})", base, "#,##0")
        put(f"D{r}", f'=SUMIFS(Data!$J:$J,Data!$B:$B,$A{r},Data!$J:$J,">0")', base, NUM)
        put(f"E{r}", f'=SUMIFS(Data!$J:$J,Data!$B:$B,$A{r},Data!$J:$J,"<0")', base, NUM)
        put(f"F{r}", f"=D{r}+E{r}", base, NUM)
    r = m1 + 1
    put(f"B{r}", "Total", bold)
    for col in "CDEF":
        put(f"{col}{r}", f"=SUM({col}{m0}:{col}{m1})", bold, "#,##0" if col == "C" else NUM)
        ws[f"{col}{r}"].border = Border(top=Side(style="thin", color=NAVY))

    t0 = r + 3
    _section(ws, t0 - 1, "Document types")
    for col, text in zip("ABCD", ["Doc Type", "", "Lines", "Debits"]):
        ws[f"{col}{t0}"] = text
    _header(ws, f"A{t0}:D{t0}")
    for k, dt in enumerate(doc_types, start=t0 + 1):
        put(f"A{k}", dt)
        put(f"C{k}", f"=COUNTIF(Data!$H:$H,$A{k})", base, "#,##0")
        put(f"D{k}", f'=SUMIFS(Data!$J:$J,Data!$H:$H,$A{k},Data!$J:$J,">0")', base, NUM)
    g0 = t0 + len(doc_types) + 3
    _section(ws, g0 - 1, "Largest movements (current vs prior period)")
    for col, text in zip("ABCDEF", ["G/L Account", "Account Text", "Prior", "Current", "Variance", "Flag"]):
        ws[f"{col}{g0}"] = text
    _header(ws, f"A{g0}:F{g0}")
    rank = f"'GL Monthly'!${gl['rank']}:${gl['rank']}"
    n_top = min(10, gl["last_row"] - 1)
    for k in range(n_top):
        r = g0 + 1 + k
        for col, src in zip("ABCDEF", ["A", "B", gl["prior"], gl["cur"], gl["var"], gl["flag"]]):
            put(f"{col}{r}", f"=INDEX('GL Monthly'!${src}:${src},MATCH({k + 1},{rank},0))",
                base, NUM if col in "CDE" else None)
        ws[f"F{r}"].alignment = Alignment(horizontal="center")
    top_end = g0 + n_top
    for tag, color in (("HIGH", "F8CBCB"), ("REVIEW", "FFF2CC")):
        ws.conditional_formatting.add(f"F{g0 + 1}:F{top_end}", FormulaRule(
            formula=[f'$F{g0 + 1}="{tag}"'], fill=_fill(color)))
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


# ------------------------------------------------------------------ public
def build_ledger_report(df, info, settings=None, title=""):
    """Return the finished workbook as bytes. `df` and `info` come from load_line_items."""
    s = settings or Settings()
    periods = info["periods"]
    if len(periods) < 2:
        raise TBError("The file has only one posting period, so there is nothing to compare month on month.")
    cur = s.current_period or periods[-1]
    pri = s.prior_period or (periods[periods.index(cur) - 1] if cur in periods and periods.index(cur) > 0 else None)
    for name, p in (("current", cur), ("prior", pri)):
        if p not in periods:
            raise TBError(f"The {name} period {p} is not in the file (periods found: {', '.join(map(str, periods))}).")
    if cur == pri:
        raise TBError("The current and prior periods must be different.")

    exc, total_flagged = find_exceptions(df, s)
    months = df.groupby("Period")["Posting Date"].agg(lambda d: d.dt.strftime("%b %Y").mode().iloc[0]).to_dict()
    doc_types = sorted(t for t in df["Doc Type"].unique() if t) or ["(none)"]

    wb = Workbook()
    ws, gl_ws, ex_ws, data_ws = wb.active, wb.create_sheet("GL Monthly"), wb.create_sheet("Exceptions"), wb.create_sheet("Data")
    ws.title = "Summary"
    _write_data(data_ws, df)
    _write_exceptions(ex_ws, exc)
    gl = _write_gl_monthly(gl_ws, df, periods, cur, pri)
    _write_summary(ws, info, s, cur, pri, periods, months, gl, doc_types, total_flagged, len(exc),
                   title or "Ledger Analysis")
    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()