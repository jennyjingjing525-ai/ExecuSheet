"""
ExecuSheet preview rendering.

Turns a generated dashboard workbook into a self-contained HTML fragment so the
user can review the result in the browser BEFORE deciding to download it. The
renderer mirrors the cell fills, fonts, number formats and merged KPI cards that
the Skills pipeline produced, so the preview is faithful to the .xlsx file.
"""

import base64
import io
from html import escape
from datetime import datetime, date

import openpyxl
from openpyxl.utils import range_boundaries, get_column_letter


def _hex_color(color, default: str) -> str:
    """Best-effort convert an openpyxl Color to a CSS hex string."""
    if color is None:
        return default
    rgb = getattr(color, "rgb", None)
    if isinstance(rgb, str) and len(rgb) == 8:  # AARRGGBB
        return "#" + rgb[2:]
    return default


def _format_value(value, number_format: str) -> str:
    """Render a cell value roughly the way Excel would, given its number format."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (datetime, date)):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, (int, float)):
        nf = number_format or "General"
        if "%" in nf:
            return f"{value * 100:.1f}%"
        if "0.00" in nf:
            return f"{value:,.2f}"
        if "#,##0" in nf:
            return f"{value:,.0f}"
        if isinstance(value, int):
            return f"{value:,}"
        return f"{value:g}"
    return str(value)


def render_chart_png_bytes(spec: dict, series_colors, title: str):
    """
    Render the dashboard chart to raw PNG bytes. Shared by the web preview and by
    the Excel embed so the downloaded file matches the preview exactly. Returns
    None if matplotlib is unavailable or there is nothing to plot.

    ``spec`` is the chart spec produced at generation time:
        {categories: [str], value_series: [{name, values}],
         rate_series: [{name, values}]}
    """
    if not spec:
        return None
    value_series = spec.get("value_series", [])
    rate_series = spec.get("rate_series", [])
    cats = spec.get("categories", [])
    if not (value_series or rate_series) or not cats:
        return None

    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        import matplotlib.ticker as mticker
    except Exception:
        return None

    palette = ["#" + c for c in series_colors]
    n = len(cats)
    x = list(range(n))

    fig, ax = plt.subplots(figsize=(6.4, 3.7))

    # Magnitude columns as grouped bars on the primary axis.
    if value_series:
        m = len(value_series)
        bw = 0.8 / max(m, 1)
        for i, s in enumerate(value_series):
            vals = s["values"][:n]
            offs = [xi - 0.4 + bw * (i + 0.5) for xi in x]
            bars = ax.bar(offs, vals, bw, label=s["name"], color=palette[i % len(palette)])
            if n <= 12:
                ax.bar_label(bars, fmt="{:,.0f}", fontsize=6, padding=2)
        ax.set_ylabel("Value")
        ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: f"{v:,.0f}"))
    ax.set_xticks(x)
    ax.set_xticklabels(cats, rotation=45, ha="right", fontsize=7)
    ax.margins(x=0.02)

    handles, labels = ax.get_legend_handles_labels()

    # Rate columns as a line on a secondary percentage axis.
    if rate_series:
        ax2 = ax.twinx()
        top = 0
        for j, s in enumerate(rate_series):
            vals = s["values"][:n]
            top = max(top, max(vals) if vals else 0)
            color = palette[(len(value_series) + j) % len(palette)]
            ax2.plot(x, vals, "-D", color=color, markersize=5, label=s["name"])
            for xi, yv in zip(x, vals):
                ax2.annotate(f"{yv * 100:.0f}%", (xi, yv), textcoords="offset points",
                             xytext=(0, 7), fontsize=6, ha="center", color=color)
        ax2.set_ylabel("Rate")
        ax2.set_ylim(0, top * 1.4 if top else 1)
        ax2.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: f"{v * 100:.0f}%"))
        h2, l2 = ax2.get_legend_handles_labels()
        handles += h2
        labels += l2

    ax.set_title(title, fontsize=11, fontweight="bold")
    if handles:
        ax.legend(handles, labels, fontsize=7, loc="upper left")
    fig.tight_layout()

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=120)
    plt.close(fig)
    return buf.getvalue()


def render_chart_png(spec: dict, series_colors, title: str):
    """Same chart as a base64 data URI, for inline display in the preview page."""
    png = render_chart_png_bytes(spec, series_colors, title)
    if png is None:
        return None
    return "data:image/png;base64," + base64.b64encode(png).decode()


def render_workbook_html(path: str) -> str:
    """
    Render the active worksheet of ``path`` as an HTML <table> string with inline
    styles. Handles merged cells (KPI cards), fills, fonts and number formats.
    """
    wb = openpyxl.load_workbook(path)
    ws = wb.active

    max_row = ws.max_row
    max_col = ws.max_column

    # Map every cell covered by a merge to its anchor, plus the anchor's span.
    anchor_span = {}   # (row, col) -> (rowspan, colspan)
    covered = set()    # cells that should be skipped (non-anchor members)
    for mr in ws.merged_cells.ranges:
        min_c, min_r, max_c, max_r = range_boundaries(str(mr))
        anchor_span[(min_r, min_c)] = (max_r - min_r + 1, max_c - min_c + 1)
        for r in range(min_r, max_r + 1):
            for c in range(min_c, max_c + 1):
                if (r, c) != (min_r, min_c):
                    covered.add((r, c))

    # <colgroup> so the preview roughly respects the sheet's column widths.
    cols_html = []
    for c in range(1, max_col + 1):
        dim = ws.column_dimensions.get(get_column_letter(c))
        width = dim.width if dim and dim.width else 12
        cols_html.append(f'<col style="width:{int(width * 8)}px">')

    rows_html = []
    for r in range(1, max_row + 1):
        cells_html = []
        for c in range(1, max_col + 1):
            if (r, c) in covered:
                continue
            cell = ws.cell(row=r, column=c)
            rowspan, colspan = anchor_span.get((r, c), (1, 1))

            fill = cell.fill
            bg = "#ffffff"
            if fill is not None and fill.patternType == "solid":
                bg = _hex_color(fill.fgColor, "#ffffff")

            font = cell.font
            color = _hex_color(font.color, "#000000") if font and font.color else "#000000"
            weight = "700" if (font and font.bold) else "400"
            size = float(font.size) if (font and font.size) else 11

            align = (cell.alignment.horizontal if cell.alignment else None) or "left"

            text = escape(_format_value(cell.value, cell.number_format))
            span_attr = ""
            if rowspan > 1:
                span_attr += f' rowspan="{rowspan}"'
            if colspan > 1:
                span_attr += f' colspan="{colspan}"'

            style = (
                f"background:{bg};color:{color};font-weight:{weight};"
                f"font-size:{size}px;text-align:{align};"
                "padding:6px 10px;border:1px solid #e3e8f0;white-space:nowrap;"
            )
            cells_html.append(f'<td{span_attr} style="{style}">{text}</td>')
        rows_html.append("<tr>" + "".join(cells_html) + "</tr>")

    chart_count = len(getattr(ws, "_charts", []))

    table = (
        '<table style="border-collapse:collapse;font-family:\'Segoe UI\',sans-serif;">'
        + "<colgroup>" + "".join(cols_html) + "</colgroup>"
        + "".join(rows_html)
        + "</table>"
    )
    return table, chart_count
