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

from pipeline import ExecutiveSheetPipeline
from preview import render_workbook_html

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


def _build_dashboard(input_path: str, output_path: str, theme: str) -> dict:
    """Run the full Skills pipeline. Returns a small summary dict."""
    pipeline = ExecutiveSheetPipeline(input_path)

    skeleton = pipeline.skill_1_detect_skeleton()
    pipeline.skill_2_inject_theme(theme=theme)

    # KPI cards need at least one numeric column; skip gracefully if none.
    metrics = skeleton.numeric_columns[:3]
    if metrics:
        pipeline.skill_3_add_kpi_header(metrics=metrics, theme=theme)

    pipeline.skill_4_add_charts(chart_type="auto", position="auto", theme=theme)
    pipeline.export(output_path)

    return {
        "rows": skeleton.row_count,
        "cols": skeleton.col_count,
        "numeric": skeleton.numeric_columns,
        "kpis": [skeleton.columns[c].header_name for c in metrics if c in skeleton.columns],
    }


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
        summary = _build_dashboard(input_path, output_path, theme)
    except Exception as exc:  # surface pipeline errors back to the user
        flash(f"Could not generate the dashboard: {exc}")
        return redirect(url_for("index"))
    finally:
        if os.path.exists(input_path):
            os.remove(input_path)

    # Persist metadata so the preview/download routes are refresh-safe.
    with open(meta_path, "w") as fh:
        json.dump({"base": base, "theme": theme, "summary": summary}, fh)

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

    return render_template(
        "preview.html",
        token=token,
        table_html=table_html,
        chart_count=chart_count,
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
