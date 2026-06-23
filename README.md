# ExecuSheet — Automated Executive Dashboard Generator

## What is ExecuSheet?

ExecuSheet is an open-source AI agent built to solve a universal corporate headache: spending hours manually fixing, coloring, and aligning ugly Excel sheets before sending them to management.

Instead of turning your data into a static web page or a picture, ExecuSheet takes a raw `.xlsx` file and rewires it into a beautifully formatted, **native Excel dashboard**. When your manager opens the output file in Microsoft Excel, the spreadsheet looks like it was designed by a top-tier consulting firm — crisp typography, corporate color palettes, summary cards, and interactive charts — all as native Excel objects they can review, edit, and audit.

In one pipeline run, ExecuSheet inspects your data, applies a business theme, builds KPI cards, and lays out native Excel charts — no manual formatting required.

## What's Inside

A lightweight, privacy-conscious tool driven by a multi-step pipeline that splits the heavy lifting into two parts:

- **The Blueprint Reader (Planning).** ExecuSheet scans your spreadsheet *structure* — column headers and data types — to figure out what the data is about, flag the numeric columns that make good KPIs, and pick a color theme. This is **Skill 1 (Skeleton Detection)**: it infers the data range, headers, and column types by reading layout metadata.
- **The Code-Driven Restyler (Local Execution).** ExecuSheet runs local Python (openpyxl) operations to rebuild the Excel file. It hides default gridlines, injects summary KPI cards at the very top, right-aligns numerical data, applies proper number formats, and embeds native Excel bar/line charts. This is **Skills 2–4 (Theme Injection, KPI Header, Chart Layout)**.

All processing runs **locally** — the pipeline uses openpyxl with no external service calls, so your data never leaves your machine.

## Why It Matters

Traditional enterprises run on Excel because managers need to see the active logic, play with numbers, and audit formulas. Static BI dashboards or PDF reports don't give them that level of control.

ExecuSheet delivers the best of both worlds. It saves professionals hours of tedious manual formatting every week while ensuring that leadership gets polished, elite-looking data they can immediately review and trust. Because the layout logic is handled through **metadata mapping** — structure, not values — and runs entirely locally, no sensitive business numbers leave your machine, making it safe for real corporate use cases.

## 🗺️ Roadmap

ExecuSheet today is a local pipeline (with a web UI) that styles `.xlsx` files using two built-in themes. Planned next steps:

- [x] **Web UI** — browser-based upload → generate → download (see [app.py](app.py)).
- [ ] **CSV support** — ingest `.csv` files directly (in addition to `.xlsx`).
- [ ] **Industry-specific palettes** — additional tailored color schemes beyond Executive Blue and Investment Gray (e.g. Logistics Charcoal, Finance Green), auto-selected from the detected data domain.

---

## 🎯 How It Works — The Skills Pipeline

```
[Raw Data Excel]
    │
    ▼
Skill 1: Skeleton Detection ──────► Detect data range, headers, and column data types
    │
    ▼
Skill 2: Theme Injection ─────────► Hide gridlines, apply colors/zebra rows, format numbers
    │                                 (Executive Blue / Investment Gray)
    ▼
Skill 3: KPI Header ──────────────► Auto-generate 3 large-font KPI cards at the top
    │
    ▼
Skill 4: Chart Layout ────────────► Auto-pick chart type + position, render native charts
    │
    ▼
[Executive Dashboard.xlsx]
```

---

## 📦 Project Structure

```
ExecuSheet/
├── app.py                          # Web UI — Flask app (upload → generate → download)
├── templates/
│   └── index.html                  # Upload page for the web UI
├── pipeline.py                     # Main entry point — ExecutiveSheetPipeline orchestrator
├── standard.py                     # Legacy single-function beautifier (auto_beautify_excel)
│
├── skills/                         # Modular Skills package
│   ├── __init__.py
│   ├── skill_1_skeleton.py         # ✅ Skeleton Detection (data structure + type inference)
│   ├── skill_2_theme.py            # ✅ Theme Injection (colors, formats, column widths)
│   ├── skill_3_kpi_header.py       # ✅ KPI Header (auto-aggregated KPI cards)
│   └── skill_4_charts.py           # ✅ Chart Layout (auto chart type + positioning)
│
├── themes/
│   └── __init__.py                 # Theme definitions + style factories
│                                   #   (blue_executive, gray_investment)
│
├── test_skill_1.py                 # Skill 1 test + sample-data generator
├── test_skills.py                  # Full pipeline / theme / error-handling tests
│
├── DESIGN.md                       # Architecture & design notes
├── IMPLEMENTATION_SUMMARY.md       # Implementation details
├── FINAL_SUMMARY.md                # Project summary
├── SKILL1_CHEATSHEET.md            # Skill 1 quick reference
├── DELIVERY_CHECKLIST.py           # Deliverables checklist
│
├── sample_data.xlsx                # Generated sample input
└── executive_dashboard.xlsx        # Generated dashboard output
```

> **Status:** All four Skills (1–4) are fully implemented and covered by tests.

---

## 🚀 Quick Start

### Option A — Web UI (easiest)

Launch the browser-based app, upload a file, and download the finished dashboard — no code required:

```bash
pip install flask openpyxl
python app.py
```

Then open **http://127.0.0.1:5000** in your browser:

1. **Upload** your `.xlsx` file.
2. **Pick a theme** (Executive Blue or Investment Gray).
3. Click **Generate Dashboard** — the styled dashboard downloads automatically.

Everything runs locally; uploaded files are processed in a temp directory and removed once the dashboard is sent.

### Option B — Python API

```python
from pipeline import ExecutiveSheetPipeline

pipeline = ExecutiveSheetPipeline("sample_data.xlsx")

skeleton = pipeline.skill_1_detect_skeleton()              # Detect structure
pipeline.skill_2_inject_theme(theme="blue_executive")      # Apply theme
pipeline.skill_3_add_kpi_header(metrics=skeleton.numeric_columns[:3])  # KPI cards
pipeline.skill_4_add_charts(chart_type="auto", position="auto")        # Charts

pipeline.export("executive_dashboard.xlsx")
```

Or just run the bundled example:

```bash
python pipeline.py
```

### Run the tests

```bash
# Full suite (skeleton detection, full pipeline, theme comparison, error handling)
python -m pytest -v

# Or run individual test files directly
python test_skill_1.py
python test_skills.py
```

Running the tests will auto-generate `sample_data.xlsx` (6 columns × 10 rows of mixed
types: date, text, integer, float, percentage) if it does not already exist.

---

## 🧩 The Four Skills

### Skill 1 — Skeleton Detection · [skills/skill_1_skeleton.py](skills/skill_1_skeleton.py)

Automatically detects data structure from an Excel file.

```python
from skills.skill_1_skeleton import detect_skeleton

skeleton = detect_skeleton("raw_data.xlsx")
print(skeleton.summary())

print(skeleton.data_range)       # ('A1', 'F11')
print(skeleton.numeric_columns)  # ['C', 'D', 'E']
print(skeleton.text_columns)     # ['B', 'F']
print(skeleton.date_columns)     # ['A']
```

**`detect_skeleton(file_path, sheet_name=None) -> SkeletonInfo`**

`SkeletonInfo` attributes: `data_range`, `header_row`, `data_start_row`, `data_end_row`,
`row_count`, `col_count`, `columns` (dict of `ColumnInfo`), `numeric_columns`,
`text_columns`, `date_columns`. Method: `summary()` returns a formatted report.

`ColumnInfo` attributes: `column_letter`, `column_index`, `header_name`, `data_type`,
`non_empty_count`, `sample_values`.

`DataType` enum: `TEXT`, `INTEGER`, `FLOAT`, `PERCENTAGE`, `DATE`, `CURRENCY`, `UNKNOWN`.

### Skill 2 — Theme Injection · [skills/skill_2_theme.py](skills/skill_2_theme.py)

Applies a color theme, hides gridlines, adds zebra striping, formats numbers, and
auto-adjusts column widths.

```python
from skills.skill_2_theme import inject_theme
workbook = inject_theme(workbook, skeleton, theme="blue_executive")
```

### Skill 3 — KPI Header · [skills/skill_3_kpi_header.py](skills/skill_3_kpi_header.py)

Aggregates the chosen numeric columns and renders large-font KPI cards across the top of
the sheet.

```python
from skills.skill_3_kpi_header import add_kpi_header
workbook = add_kpi_header(workbook, skeleton, metrics=["C", "D", "E"], theme="blue_executive")
```

### Skill 4 — Chart Layout · [skills/skill_4_charts.py](skills/skill_4_charts.py)

Detects a suitable chart type and position, then inserts native Excel charts
(`LineChart` / `BarChart` / `PieChart`).

```python
from skills.skill_4_charts import add_chart
workbook = add_chart(workbook, skeleton, chart_type="auto", position="auto", theme="blue_executive")
```

---

## 🎨 Themes · [themes/__init__.py](themes/__init__.py)

Two built-in themes, selectable by name:

| Name               | Style                       | Header     | Accent     |
|--------------------|-----------------------------|------------|------------|
| `blue_executive`   | Executive business blue     | `#1F4E78`  | `#4472C4`  |
| `gray_investment`  | Classic investment gray     | `#404040`  | `#595959`  |

```python
from themes import get_theme
theme = get_theme("blue_executive")
```

The module also exposes style factories used by the Skills:
`create_header_style`, `create_data_style`, `create_numeric_style`,
`create_kpi_style`, `create_kpi_label_style`.

---

## 🛠️ Tech Stack

- **Python 3.8+** (developed and tested on 3.13)
- **openpyxl** — Excel reading/writing, styling, and native charts
- **Flask** — web UI ([app.py](app.py)); optional if you only use the Python API
- **dataclasses / enum** — data structure definitions
- **datetime** — date detection

Install the runtime dependencies:

```bash
pip install openpyxl flask
```

---

## 🤝 Contributing

When adding a new Skill:

1. Review [DESIGN.md](DESIGN.md) for the overall architecture.
2. Follow the coding style in [skills/skill_1_skeleton.py](skills/skill_1_skeleton.py).
3. Add a corresponding test (`test_skill_N.py`) and keep tests assertion-based.
4. Wire the Skill into [pipeline.py](pipeline.py) as a `skill_N_*` method.

---

## 📄 License

MIT License
