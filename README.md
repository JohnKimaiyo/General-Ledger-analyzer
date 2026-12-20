# Trial Balance Tools

A small local Flask app for working with SAP trial balance (TB) data. It has four pages:

| Page | URL | Takes | Gives you |
|---|---|---|---|
| Clean for Power BI | `/` | The raw SAP TB extract (.xlsx) | A flat CSV and Excel table for Power BI |
| Management report | `/report` | Cleaned TB (.xlsx or .csv), or the raw extract | A financial performance report in Excel |
| GL variance | `/variance` | A TB, plus a prior-period TB (or SAP's comparison column) | An Excel report flagging large GL movements |
| Ledger analysis | `/ledger` | GL line items (.xlsx or .csv) | An Excel report of monthly movements and unusual postings |

Everything runs on your own computer. Nothing is sent anywhere.

## Setup

You need Python 3.9 or newer.

```bash
python -m venv .venv
source .venv/Scripts/activate      # Git Bash on Windows
                                   # macOS/Linux: source .venv/bin/activate
                                   # PowerShell:  .venv\Scripts\Activate.ps1
pip install -r requirements.txt
python app.py
```

Open http://127.0.0.1:5000 in your browser. Stop the app with Ctrl+C.

## Project layout

```
app.py              routes for the four pages
cleaner.py          reads the SAP TB print-out and the cleaned files
report.py           builds the management report workbook
variance.py         builds the GL variance workbook
ledger.py           builds the ledger analysis workbook
requirements.txt    flask, pandas, openpyxl
static/style.css    the look of the pages
templates/          base.html, index.html, report.html, variance.html, ledger.html
cleaned/            created automatically; holds the cleaned files
```

## 1. Clean for Power BI

Upload the SAP trial balance extract. The app removes the page headers, subtotals and
comparison columns, fixes the amounts (SAP prints them as text with a lost thousands
separator), and works out each ledger's category from the report's heading structure.

Columns produced: Fiscal Year, Period From, Period To, Report Date, Ledger Code,
Description, Statement, Category Group, Category, Amount. Tick the box to keep Business Area.

- Amounts keep the SAP sign: debits positive, credits negative.
- The page checks that debits and credits net to zero for each file.
- Several files can be uploaded together and are stacked into one table.
- Each run saves a timestamped CSV and Excel copy in the `cleaned` folder.

**Loading it into Power BI:** Get data > Folder (or Text/CSV), choose the `cleaned` folder,
then use Refresh after each new upload. To save the files somewhere else, such as a
synced OneDrive folder, set the `TB_OUTPUT_DIR` environment variable before starting the app.

## 2. Management report

Builds the financial performance report in Excel from the cleaned TB.

- **Current period TB** is required. The **previous** and **comparative** period TBs are
  optional and fill the Previous, Change and Comparative columns. Anything missing shows 0.
- The report settings (title, column headings, months elapsed, annual targets) are optional.

The workbook has three sheets: **Report** (every number is a formula), **Inputs** (yellow
cells you can edit) and **Data** (the ledger lines and the report line each one was mapped to).

How ledgers map to report lines is set at the top of `report.py` (`REVENUE_BY_CATEGORY` and
`EXPENSE_RULES`). Anything unmatched goes to "Other Incomes" or "Other Operating Expenses", so
the report always adds up to the TB. You can also change a ledger's Report Line on the Data
sheet and the Report follows.

Assumptions to check: the financial year starts on 1 July (`FY_START_MONTH` in `report.py`),
used to work out months elapsed; the Current State Full Year column is the amount x 12 divided
by months elapsed; annual targets come from you, not the TB.

## 3. GL variance

Compares every GL account between a current and a prior period and flags large movements.

The prior period comes from one of two places:

1. The **prior-period TB** you upload in the second box, or
2. The **comparison column inside the SAP extract**, if you re-run the SAP report with a
   different comparison period. If that column is identical to the reporting column, the
   page tells you there is nothing to compare.

Rules (defaults: Ksh 10,000,000 and 20%, HIGH at 5 times the minimum): an account is flagged when
it moves by at least the minimum amount and by at least the minimum percentage of its prior
balance. A new balance, or an account that flips between debit and credit, is flagged on the
amount alone. It is HIGH when the move is also at least the multiple of the minimum amount.

Workbook sheets: **Summary** (rules, counts, largest movements, variance by category),
**Variance** (one row per GL account) and **Data**. The rules are yellow cells on the Summary
sheet, so every flag recalculates when you change them.

## 4. Ledger analysis

Takes GL line items, one row per posting. The columns are found by name: G/L Account,
Posting Date and Amount are required; Document Number, Doc Type, Document Date, Period,
D/C, G/L Account Text, FS Item and others are used when present.

Workbook sheets:

- **Summary**: rules, data profile, results, monthly activity, document types and the 10
  largest movements.
- **GL Monthly**: net movement per GL account per period, with a current vs prior flag.
  Leave the periods blank to compare the latest period with the one before it. Defaults:
  REVIEW at Ksh 10,000,000 and 50%; HIGH at 5 times the minimum whatever the percentage.
  These are live formulas you can change in the workbook.
- **Exceptions**: individual postings that fail the journal tests, listed with a Yes under each
  test failed (at most 5,000 lines).
- **Data**: the line items.

Journal tests, set when the report is built: large posting (default Ksh 100,000,000), round
amount (exact multiples of Ksh 1,000,000), late posting (more than 5 days after the document
date), outlier (more than 5 standard deviations above the account's mean line size),
duplicate (same account, amount and date in different documents), weekend posting, posting
date outside the usual month-to-period pattern, and unbalanced documents.

## Things to know

- **Sign convention:** debits are positive and credits negative throughout. A growing credit
  balance therefore shows as a negative variance. The Reason columns say this in words.
- **Formulas:** the Excel reports are built with live formulas. Excel calculates them when you
  open the file, so preview panes (such as an email preview) may show blanks until you open it.
- **Size limit:** uploads are limited to 50 MB (`MAX_CONTENT_LENGTH` in `app.py`).
- **Privacy:** the `cleaned` folder contains your financial data. Keep it somewhere safe.
- **Local use only:** the app runs in Flask's debug mode. Do not host it for other people
  without turning `debug=True` off in `app.py` and putting a proper web server in front of it.

## Settings you may want to change

| What | Where |
|---|---|
| SAP column positions | the `COL_*` constants at the top of `cleaner.py` |
| Financial year start month | `FY_START_MONTH` in `report.py` |
| Ledger to report line mapping | `REVENUE_BY_CATEGORY` and `EXPENSE_RULES` in `report.py` |
| GL variance defaults | `DEFAULT_*` constants in `variance.py` |
| Ledger analysis defaults | the `Settings` class in `ledger.py` |
| Where cleaned files are saved | `TB_OUTPUT_DIR` environment variable |

## Troubleshooting

- **"405 Method Not Allowed" on a page:** `app.py` is missing that page's `@app.get(...)` route.
  Use the latest `app.py`.
- **Page looks unstyled or outdated:** hard refresh with Ctrl+Shift+R.
- **"Could not find the reporting period":** the file is not the SAP RFBILA00 trial balance
  layout. Check the column positions in `cleaner.py`.
- **"The comparison column ... is identical":** the SAP extract has no real prior period. Re-run
  the SAP report with a comparison period, or upload a prior-period TB.
- **"This file holds more than one report date":** a cleaned file holds several periods stacked
  together. Clean each period on its own and upload one per box.
- **"This does not look like a GL line-item export":** the file is missing the account, posting
  date or amount columns.
