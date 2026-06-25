"""
ExecuSheet Web UI
A lightweight Flask app: upload a raw .xlsx file, run the Skills pipeline,
preview the generated executive dashboard in the browser, then decide whether
to download it.

Flow:
    upload  ->  /generate  ->  /preview/<token>  ->  /download/<token>
                                                 \\->  /discard/<token>

Run:
    python app.py
Then open http://127.0.0.1:5000 in your browser.
"""

import json
import os
import tempfile
import time
import uuid

from flask import (
    Flask, render_template, request, send_file, flash, redirect, url_for, abort
)
from werkzeug.utils import secure_filename

import io

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import column_index_from_string, get_column_letter

from pipeline import ExecutiveSheetPipeline
from preview import render_workbook_html, render_chart_png, render_chart_png_bytes
from skills.skill_1_skeleton import DataType
from themes import get_theme

app = Flask(__name__)
app.secret_key = "execusheet-local-dev"  # local-only; not used for sensitive sessions
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024  # 16 MB upload cap

ALLOWED_EXTENSIONS = {".xlsx"}
THEMES = {
    "blue_executive": "Executive Blue",
    "gray_investment": "Investment Gray",
}

# Working directory for uploads and generated dashboards.
WORK_DIR = os.path.join(tempfile.gettempdir(), "execusheet")
os.makedirs(WORK_DIR, exist_ok=True)

# Previews are kept on disk until the user downloads or discards them. Sweep
# anything older than this so abandoned previews don't pile up.
PREVIEW_TTL_SECONDS = 60 * 60  # 1 hour


def _allowed(filename: str) -> bool:
    return os.path.splitext(filename)[1].lower() in ALLOWED_EXTENSIONS


def _paths(token: str):
    """Return the (xlsx, metadata) paths for a preview token."""
    return (
        os.path.join(WORK_DIR, f"{token}.xlsx"),
        os.path.join(WORK_DIR, f"{token}.json"),
    )


def _sweep_old_previews():
    """Delete preview artifacts older than PREVIEW_TTL_SECONDS."""
    now = time.time()
    for name in os.listdir(WORK_DIR):
        full = os.path.join(WORK_DIR, name)
        try:
            if now - os.path.getmtime(full) > PREVIEW_TTL_SECONDS:
                os.remove(full)
        except OSError:
            pass


def _chart_spec(skeleton, input_path: str) -> dict:
    """
    Capture the data the chart will plot (categories + magnitude/rate series),
    read from the *original* file BEFORE KPI rows shift the layout. Used by the
    preview to draw a matplotlib image of the chart.
    """
    # Category labels (date or text column).
    if skeleton.date_columns:
        cat_col = skeleton.date_columns[0]
    elif skeleton.text_columns:
        cat_col = skeleton.text_columns[0]
    else:
        cat_col = None

    categories = []
    if cat_col:
        wb = openpyxl.load_workbook(input_path, data_only=True)
        ws = wb.active
        ci = column_index_from_string(cat_col)
        for r in range(skeleton.data_start_row, skeleton.data_end_row + 1):
            v = ws.cell(row=r, column=ci).value
            categories.append(v.strftime("%Y-%m-%d") if hasattr(v, "strftime") else str(v))

    value_series, rate_series = [], []
    for col in skeleton.numeric_columns[:3]:
        info = skeleton.columns[col]
        series = {"name": info.header_name, "values": list(info.numeric_values)}
        if info.data_type == DataType.PERCENTAGE:
            rate_series.append(series)
        else:
            value_series.append(series)

    return {
        "categories": categories,
        "value_series": value_series,
        "rate_series": rate_series,
        "is_date": bool(skeleton.date_columns),
    }


def _build_dashboard(input_path: str, output_path: str, theme: str):
    """Run the full Skills pipeline. Returns (summary, chart_spec)."""
    pipeline = ExecutiveSheetPipeline(input_path)

    skeleton = pipeline.skill_1_detect_skeleton()
    # Capture chart data before skill_3 inserts KPI rows and shifts the layout.
    chart_spec = _chart_spec(skeleton, input_path)

    pipeline.skill_2_inject_theme(theme=theme)

    # KPI cards need at least one numeric column; skip gracefully if none.
    metrics = skeleton.numeric_columns[:3]
    if metrics:
        pipeline.skill_3_add_kpi_header(metrics=metrics, theme=theme)

    # Embed the SAME matplotlib chart as the preview (as a static image) below the
    # table, instead of a native Excel chart. This guarantees the download looks
    # identical to the preview; the trade-off is the chart isn't editable in Excel.
    chart_title = "Performance Trend" if chart_spec.get("is_date") else "Performance Comparison"
    png = render_chart_png_bytes(
        chart_spec, get_theme(theme).series_colors, chart_title
    )
    if png:
        ws = pipeline.workbook.active
        img = XLImage(io.BytesIO(png))
        # Place two rows below the (row-shifted) data table, at column A.
        anchor_row = skeleton.data_end_row + 2
        img.anchor = f"A{anchor_row}"
        ws.add_image(img)

    pipeline.export(output_path)

    summary = {
        "rows": skeleton.row_count,
        "cols": skeleton.col_count,
        "numeric": skeleton.numeric_columns,
        "kpis": [skeleton.columns[c].header_name for c in metrics if c in skeleton.columns],
    }
    return summary, chart_spec


@app.route("/", methods=["GET"])
def index():
    return render_template("index.html", themes=THEMES)


@app.route("/generate", methods=["POST"])
def generate():
    _sweep_old_previews()

    file = request.files.get("file")
    theme = request.form.get("theme", "blue_executive")

    if file is None or file.filename == "":
        flash("Please choose an Excel (.xlsx) file to upload.")
        return redirect(url_for("index"))

    if not _allowed(file.filename):
        flash("Unsupported file type. Please upload a .xlsx file.")
        return redirect(url_for("index"))

    if theme not in THEMES:
        theme = "blue_executive"

    token = uuid.uuid4().hex
    safe_name = secure_filename(file.filename) or "upload.xlsx"
    base = os.path.splitext(safe_name)[0]
    input_path = os.path.join(WORK_DIR, f"{token}_{safe_name}")
    output_path, meta_path = _paths(token)

    file.save(input_path)

    try:
        summary, chart_spec = _build_dashboard(input_path, output_path, theme)
    except Exception as exc:  # surface pipeline errors back to the user
        flash(f"Could not generate the dashboard: {exc}")
        return redirect(url_for("index"))
    finally:
        if os.path.exists(input_path):
            os.remove(input_path)

    # Persist metadata so the preview/download routes are refresh-safe.
    with open(meta_path, "w") as fh:
        json.dump(
            {"base": base, "theme": theme, "summary": summary, "chart_spec": chart_spec},
            fh,
        )

    return redirect(url_for("preview", token=token))


@app.route("/preview/<token>", methods=["GET"])
def preview(token: str):
    if not token.isalnum():
        abort(404)
    output_path, meta_path = _paths(token)
    if not (os.path.exists(output_path) and os.path.exists(meta_path)):
        flash("That preview has expired. Please generate it again.")
        return redirect(url_for("index"))

    with open(meta_path) as fh:
        meta = json.load(fh)

    table_html, chart_count = render_workbook_html(output_path)

    # Render the chart as an embedded image so the preview shows it too.
    chart_title = "Performance Trend" if meta.get("chart_spec", {}).get("is_date") else "Performance Comparison"
    chart_img = render_chart_png(
        meta.get("chart_spec"),
        get_theme(meta.get("theme", "blue_executive")).series_colors,
        chart_title,
    )

    return render_template(
        "preview.html",
        token=token,
        table_html=table_html,
        chart_count=chart_count,
        chart_img=chart_img,
        theme_label=THEMES.get(meta.get("theme"), meta.get("theme")),
        summary=meta.get("summary", {}),
        download_name=f"{meta.get('base', 'dashboard')}_dashboard.xlsx",
    )


@app.route("/download/<token>", methods=["GET"])
def download(token: str):
    if not token.isalnum():
        abort(404)
    output_path, meta_path = _paths(token)
    if not os.path.exists(output_path):
        flash("That file is no longer available. Please generate it again.")
        return redirect(url_for("index"))

    base = "dashboard"
    if os.path.exists(meta_path):
        with open(meta_path) as fh:
            base = json.load(fh).get("base", "dashboard")

    # Keep the file after download so the user can re-download; the TTL sweep
    # cleans it up later.
    return send_file(
        output_path,
        as_attachment=True,
        download_name=f"{base}_dashboard.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/discard/<token>", methods=["POST"])
def discard(token: str):
    if not token.isalnum():
        abort(404)
    for path in _paths(token):
        if os.path.exists(path):
            os.remove(path)
    flash("Preview discarded.")
    return redirect(url_for("index"))


if __name__ == "__main__":
    app.run(debug=True, port=5000)
