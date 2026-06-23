"""
ExecuSheet Web UI
A lightweight Flask app: upload a raw .xlsx file, run the Skills pipeline,
and download the generated executive dashboard.

Run:
    python app.py
Then open http://127.0.0.1:5000 in your browser.
"""

import os
import tempfile
import uuid

from flask import Flask, render_template, request, send_file, flash, redirect, url_for
from werkzeug.utils import secure_filename

from pipeline import ExecutiveSheetPipeline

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


def _allowed(filename: str) -> bool:
    return os.path.splitext(filename)[1].lower() in ALLOWED_EXTENSIONS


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
        "kpis": metrics,
    }


@app.route("/", methods=["GET"])
def index():
    return render_template("index.html", themes=THEMES)


@app.route("/generate", methods=["POST"])
def generate():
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
    output_path = os.path.join(WORK_DIR, f"{token}_{base}_dashboard.xlsx")

    file.save(input_path)

    try:
        _build_dashboard(input_path, output_path, theme)
    except Exception as exc:  # surface pipeline errors back to the user
        flash(f"Could not generate the dashboard: {exc}")
        return redirect(url_for("index"))
    finally:
        if os.path.exists(input_path):
            os.remove(input_path)

    download_name = f"{base}_dashboard.xlsx"
    response = send_file(
        output_path,
        as_attachment=True,
        download_name=download_name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    # Clean up the generated file after the response is sent.
    @response.call_on_close
    def _cleanup():
        if os.path.exists(output_path):
            os.remove(output_path)

    return response


if __name__ == "__main__":
    app.run(debug=True, port=5000)
