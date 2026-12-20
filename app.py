import io
import os
import uuid
from datetime import datetime

import pandas as pd
from flask import Flask, abort, render_template, request, send_file

from cleaner import OUTPUT_COLUMNS, TBError, clean_tb, load_tb
from ledger import Settings, build_ledger_report, load_line_items
from report import build_report
from variance import DEFAULT_HIGH_MULTIPLE, DEFAULT_MIN_AMOUNT, DEFAULT_MIN_PCT, build_variance_report

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB

# Cleaned files are kept here. Point Power BI's "Folder" or "Text/CSV" connector at this
# folder (or set TB_OUTPUT_DIR to a OneDrive/SharePoint-synced folder) so a refresh picks them up.
OUTPUT_DIR = os.environ.get("TB_OUTPUT_DIR", os.path.join(os.path.dirname(__file__), "cleaned"))
os.makedirs(OUTPUT_DIR, exist_ok=True)

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


@app.get("/")
def index():
    return render_template("index.html")


# ---------------------------------------------------------------- clean for Power BI
@app.post("/clean")
def clean():
    files = [f for f in request.files.getlist("files") if f and f.filename]
    if not files:
        return render_template("index.html", error="Choose at least one TB extract (.xlsx)."), 400

    frames, infos, errors = [], [], []
    for f in files:
        if not f.filename.lower().endswith((".xlsx", ".xlsm")):
            errors.append(f"{f.filename}: only .xlsx files are supported.")
            continue
        try:
            df, info = clean_tb(f.stream, f.filename)
        except TBError as e:
            errors.append(f"{f.filename}: {e}")
            continue
        except Exception:
            errors.append(f"{f.filename}: the file could not be read as an Excel workbook.")
            continue
        frames.append(df)
        infos.append(info)

    if not frames:
        return render_template("index.html", error=" ".join(errors)), 400

    out = pd.concat(frames, ignore_index=True)
    cols = OUTPUT_COLUMNS + (["Business Area"] if request.form.get("business_area") else [])
    out = out[cols]

    token = f"{datetime.now():%Y%m%d_%H%M%S}_{uuid.uuid4().hex[:6]}"
    out.to_csv(os.path.join(OUTPUT_DIR, f"TB_cleaned_{token}.csv"), index=False, date_format="%Y-%m-%d")
    out.to_excel(os.path.join(OUTPUT_DIR, f"TB_cleaned_{token}.xlsx"), index=False, sheet_name="TB")

    preview = out.head(25).copy()
    preview["Report Date"] = preview["Report Date"].dt.strftime("%Y-%m-%d")
    preview["Amount"] = preview["Amount"].map("{:,.2f}".format)
    return render_template(
        "index.html", token=token, infos=infos, errors=errors, total_rows=len(out),
        columns=list(preview.columns), rows=preview.values.tolist(),
    )


@app.get("/download/<token>.<ext>")
def download(token, ext):
    if ext not in ("csv", "xlsx") or not token.replace("_", "").isalnum():
        abort(404)
    path = os.path.join(OUTPUT_DIR, f"TB_cleaned_{token}.{ext}")
    if not os.path.exists(path):
        abort(404)
    return send_file(path, as_attachment=True, download_name=f"TB_cleaned.{ext}")


# ---------------------------------------------------------------- management report
def _number(text, default=0.0):
    try:
        return float(str(text).replace(",", "").strip())
    except ValueError:
        return default


def _load(field, with_info=False):
    """Read one uploaded TB. Returns the DataFrame (or a (DataFrame, info) pair), or None if nothing was uploaded."""
    f = request.files.get(field)
    if not f or not f.filename:
        return None
    if not f.filename.lower().endswith((".xlsx", ".xlsm", ".csv")):
        raise TBError(f"{f.filename}: upload the cleaned TB as .xlsx or .csv.")
    try:
        df, info = load_tb(f.stream, f.filename)
    except TBError as e:
        raise TBError(f"{f.filename}: {e}")
    except Exception:
        raise TBError(f"{f.filename}: the file could not be read as an Excel workbook.")
    return (df, info) if with_info else df


@app.get("/report")
def report_page():
    return render_template("report.html")


@app.post("/report")
def report():
    try:
        current = _load("current")
        if current is None:
            raise TBError("Choose the current-period TB extract to build the report.")
        previous = _load("previous")
        comparative = _load("comparative")
    except TBError as e:
        return render_template("report.html", error=str(e)), 400

    form = request.form
    xlsx = build_report(
        current, previous, comparative,
        title=form.get("title", "").strip(),
        headings={k: form.get(f"heading_{k}", "").strip() for k in ("previous", "current", "comparative")},
        targets=[_number(form.get(k)) for k in ("target_grants", "target_sales", "target_services", "target_other")],
        months_elapsed=_number(form.get("months_elapsed")) or None,
    )
    return send_file(io.BytesIO(xlsx), as_attachment=True, mimetype=XLSX_MIME,
                     download_name="Financial_Performance_Report.xlsx")


# ---------------------------------------------------------------- GL variance analysis
def _setting(name, default):
    """A numeric form field, or the default when it is blank or not a number."""
    raw = request.form.get(name, "").strip()
    return max(_number(raw, default), 0.0) if raw else default


@app.get("/variance")
def variance_page():
    return render_template("variance.html")


@app.post("/variance")
def variance():
    form = request.form
    try:
        current = _load("current", with_info=True)
        if current is None:
            raise TBError("Choose the TB extract to analyse.")
        prior = _load("prior", with_info=True)
        xlsx = build_variance_report(
            current[0], prior[0] if prior else None,
            current_info=current[1], prior_info=prior[1] if prior else None,
            title=form.get("title", "").strip(),
            current_label=form.get("current_label", "").strip(),
            prior_label=form.get("prior_label", "").strip(),
            min_amount=_setting("min_amount", DEFAULT_MIN_AMOUNT),
            min_pct=_setting("min_pct", DEFAULT_MIN_PCT * 100) / 100,
            high_multiple=_setting("high_multiple", DEFAULT_HIGH_MULTIPLE),
        )
    except TBError as e:
        return render_template("variance.html", error=str(e)), 400
    return send_file(io.BytesIO(xlsx), as_attachment=True, mimetype=XLSX_MIME,
                     download_name="GL_Variance_Analysis.xlsx")


# ---------------------------------------------------------------- ledger analysis (GL line items)
def _period(name):
    """A whole-number period from the form, or None when blank."""
    raw = request.form.get(name, "").strip()
    return int(_number(raw, 0)) or None if raw else None


@app.get("/ledger")
def ledger_page():
    return render_template("ledger.html")


@app.post("/ledger")
def ledger():
    f = request.files.get("file")
    d = Settings()                                   # the default thresholds
    try:
        if not f or not f.filename:
            raise TBError("Choose the GL line-item file to analyse.")
        if not f.filename.lower().endswith((".xlsx", ".xlsm", ".csv")):
            raise TBError(f"{f.filename}: upload the GL line items as .xlsx or .csv.")
        try:
            df, info = load_line_items(f.stream, f.filename)
        except TBError:
            raise
        except Exception:
            raise TBError(f"{f.filename}: the file could not be read.")
        settings = Settings(
            current_period=_period("current_period"),
            prior_period=_period("prior_period"),
            min_amount=_setting("min_amount", d.min_amount),
            min_pct=_setting("min_pct", d.min_pct * 100) / 100,
            high_multiple=_setting("high_multiple", d.high_multiple),
            large_amount=_setting("large_amount", d.large_amount),
            round_base=_setting("round_base", d.round_base),
            late_days=int(_setting("late_days", d.late_days)),
            outlier_z=_setting("outlier_z", d.outlier_z),
        )
        xlsx = build_ledger_report(df, info, settings, title=request.form.get("title", "").strip())
    except TBError as e:
        return render_template("ledger.html", error=str(e)), 400
    return send_file(io.BytesIO(xlsx), as_attachment=True, mimetype=XLSX_MIME,
                     download_name="Ledger_Analysis.xlsx")


if __name__ == "__main__":
    app.run(debug=True)