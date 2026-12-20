"""Clean an SAP RFBILA00 trial-balance print-out (exported to Excel) into a flat table.

Layout of the SAP report (0-based column indexes on the 'Data' sheet):
  C (2)  company code   -> 'KMSA' on every ledger row
  D (3)  business area
  E (4)  ledger code on ledger rows / heading text on heading rows
  H (7)  ledger description
  K (10) amount for the reporting period
  M (12) amount for the SAP 'comparison period' (used by the GL variance page)
Change the constants below if your SAP variant puts columns elsewhere.
"""
import re
import pandas as pd

COL_COMPANY, COL_BUSA, COL_TEXT, COL_DESC, COL_AMOUNT = 2, 3, 4, 7, 10
COL_COMPARE, COL_COMPARE_LABEL = 12, 11

PERIOD_RE = re.compile(r"\((\d{4})\.(\d{2})-(\d{4})\.(\d{2})\)")
REPORT_DATE_RE = re.compile(r"Date\s+(\d{2})\.(\d{2})\.(\d{4})")
SKIP_TEXT = {"texts", "company code"}

OUTPUT_COLUMNS = [
    "Fiscal Year", "Period From", "Period To", "Report Date",
    "Ledger Code", "Description", "Statement", "Category Group", "Category", "Amount",
]


class TBError(ValueError):
    pass


def parse_amount(value):
    """SAP prints '7796,966,432.19' (first thousands separator lost) and sometimes '123.00-'."""
    s = str(value).strip().replace(",", "")
    if not s:
        return None
    neg = s.endswith("-")
    s = s.rstrip("-")
    if s.startswith("-"):
        neg, s = True, s[1:]
    try:
        n = float(s)
    except ValueError:
        return None
    return -n if neg else n


def _clean_heading(text):
    return re.sub(r"\s+", " ", str(text).strip().strip("*").strip())


def clean_tb(source, source_name=""):
    raw = pd.read_excel(source, sheet_name=0, header=None, dtype=str).fillna("")
    if raw.shape[1] <= COL_AMOUNT:
        raise TBError("This doesn't look like the SAP trial balance extract (too few columns).")

    # ---- report-level info from the page header
    head_text = " ".join(raw.iloc[:40].astype(str).agg(" ".join, axis=1))
    pm = PERIOD_RE.search(head_text)
    dm = REPORT_DATE_RE.search(head_text)
    if not pm:
        raise TBError("Could not find the reporting period, e.g. (2026.01-2026.16), in the header.")
    fiscal_year = int(pm.group(1))
    period_from, period_to = int(pm.group(2)), int(pm.group(4))
    report_date = pd.Timestamp(int(dm.group(3)), int(dm.group(2)), int(dm.group(1))) if dm else pd.NaT

    comparison_period = None
    if raw.shape[1] > COL_COMPARE_LABEL:
        for i in range(min(40, len(raw))):
            m = PERIOD_RE.search(raw.iat[i, COL_COMPARE_LABEL])
            if m:
                comparison_period = f"{m.group(1)}.{m.group(2)}-{m.group(3)}.{m.group(4)}"
                break

    # ---- walk the report keeping a stack of open headings
    stack, records = [], []
    for _, r in raw.iterrows():
        company, text, desc, amt = r[COL_COMPANY].strip(), r[COL_TEXT].strip(), r[COL_DESC].strip(), r[COL_AMOUNT].strip()
        a_col = r[0].strip()

        if company and text.isdigit():                        # a ledger line
            amount = parse_amount(amt)
            if amount is None:
                continue
            path = [_clean_heading(h) for h in stack]
            records.append({
                "Fiscal Year": fiscal_year, "Period From": period_from, "Period To": period_to,
                "Report Date": report_date,
                "Ledger Code": text, "Description": desc,
                "Statement": path[0] if path else "Unclassified",
                "Category Group": path[1] if len(path) > 2 else "",
                "Category": path[-1] if path else "Unclassified",
                "Amount": amount,
                "Comparison Amount": parse_amount(r[COL_COMPARE]) if raw.shape[1] > COL_COMPARE else None,
                "Business Area": r[COL_BUSA].strip(),
            })
        elif text and not amt and not a_col and not company:  # a heading row
            if text.lower() not in SKIP_TEXT:
                stack.append(text)
        elif amt and not text.isdigit() and not company:      # subtotal / total line closes a group
            if stack:
                stack.pop()

    if not records:
        raise TBError("No ledger lines were found. Is this the RFBILA00 trial balance extract?")

    df = pd.DataFrame(records)
    total = round(df["Amount"].sum(), 2)
    info = {
        "file": source_name, "rows": len(df), "ledgers": df["Ledger Code"].nunique(),
        "fiscal_year": fiscal_year, "period": f"{period_from:02d}-{period_to:02d}",
        "report_date": None if pd.isna(report_date) else report_date.strftime("%d %b %Y"),
        "total": float(total), "balanced": bool(abs(total) < 1.0), "open_headings": len(stack),
        "comparison_period": comparison_period,
    }
    return df, info


# ---------------------------------------------------------------- cleaned-file loader
CLEANED_REQUIRED = {"Ledger Code", "Description", "Statement", "Category", "Amount"}


def _from_cleaned(df, name):
    """Turn a table saved by this app (Clean for Power BI) back into the clean_tb layout."""
    df = df.copy()
    df["Amount"] = pd.to_numeric(df["Amount"].astype(str).str.replace(",", "", regex=False), errors="coerce")
    if df["Amount"].isna().any():
        raise TBError("Some Amount values are not numbers.")
    for col in ("Ledger Code", "Description", "Statement", "Category Group", "Category"):
        if col not in df:
            df[col] = ""
        df[col] = df[col].fillna("").astype(str).str.strip()
    df["Ledger Code"] = df["Ledger Code"].str.replace(r"\.0$", "", regex=True)
    df["Report Date"] = pd.to_datetime(df["Report Date"], errors="coerce") if "Report Date" in df else pd.NaT
    for col in ("Fiscal Year", "Period From", "Period To"):
        if col not in df:
            df[col] = ""
    if df["Report Date"].nunique(dropna=True) > 1:
        raise TBError("This file holds more than one report date. Upload one period per box.")
    df = df[df["Ledger Code"] != ""]
    if df.empty:
        raise TBError("No ledger lines were found.")
    return df


def load_tb(source, source_name=""):
    """Read a TB for the management report.

    Accepts the cleaned file this app produces (.xlsx or .csv), or the raw SAP extract.
    Returns the same (DataFrame, info) pair as clean_tb.
    """
    if source_name.lower().endswith(".csv"):
        df = pd.read_csv(source, dtype={"Ledger Code": str})
        if not CLEANED_REQUIRED <= set(df.columns):
            raise TBError("This CSV is not a cleaned TB (expected Ledger Code, Description, Statement, Category, Amount).")
    else:
        df = pd.read_excel(source, sheet_name=0, dtype={"Ledger Code": str})
        if not CLEANED_REQUIRED <= set(df.columns):      # not a cleaned file: try the raw SAP layout
            source.seek(0)
            return clean_tb(source, source_name)
    df = _from_cleaned(df, source_name)
    total = round(float(df["Amount"].sum()), 2)
    return df, {"file": source_name, "rows": len(df), "total": total, "balanced": abs(total) < 1.0}