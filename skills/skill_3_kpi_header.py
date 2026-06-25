"""
Skill 3: KPI Header (顶栏groupclassifier)
Auto-generate executive summary KPI cards
"""

from typing import List, Optional, Dict, Tuple
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string

from skills.skill_1_skeleton import SkeletonInfo, DataType
from themes import get_theme, ThemeColors, create_kpi_style, create_kpi_label_style


# Short suffix shown on the KPI label so the reader knows how the number was aggregated.
_METRIC_SUFFIX = {
    "SUM": "Total",
    "AVG": "Avg",
    "MAX": "Max",
    "MIN": "Min",
    "COUNT": "Count",
}


def _format_kpi_display(value: float, number_format: str) -> str:
    """Approximate how Excel will render the KPI value, for width estimation."""
    if not isinstance(value, (int, float)):
        return str(value)
    if "%" in number_format:
        return f"{value * 100:.1f}%"
    if "0.00" in number_format:
        return f"{value:,.2f}"
    return f"{value:,.0f}"


def _default_metric(data_type: DataType) -> str:
    """
    Pick a sensible aggregation for a column based on its type.

    Summing a rate/percentage is meaningless (e.g. summing growth rates), so
    those default to AVG; magnitude columns (currency, counts, amounts) default
    to SUM.
    """
    if data_type == DataType.PERCENTAGE:
        return "AVG"
    return "SUM"


def _calculate_kpi_value(skeleton: SkeletonInfo, col_letter: str, metric: str) -> float:
    """
    Calculate a KPI value from the cached numeric values captured during skeleton
    detection (data_only), so formula-based source files still produce real numbers.

    Args:
        skeleton: SkeletonInfo
        col_letter: column letter
        metric: aggregation ('SUM', 'AVG', 'MAX', 'MIN', 'COUNT')

    Returns:
        Aggregated value (0 when the column has no numeric data)
    """
    col_info = skeleton.columns.get(col_letter)
    values = list(col_info.numeric_values) if col_info else []

    if not values:
        return 0

    if metric == "SUM":
        return sum(values)
    elif metric == "AVG":
        return sum(values) / len(values)
    elif metric == "MAX":
        return max(values)
    elif metric == "MIN":
        return min(values)
    elif metric == "COUNT":
        return len(values)
    else:
        return 0


def add_kpi_header(
    workbook: openpyxl.Workbook,
    skeleton: SkeletonInfo,
    metrics: Optional[List[str]] = None,
    kpi_columns: Optional[List[str]] = None,
    kpi_labels: Optional[List[str]] = None,
    theme: str = "blue_executive",
    kpi_metric: str = "auto"
) -> openpyxl.Workbook:
    """
    【Skill 3】顶栏groupclassifier：添add KPI 卡period
    
    Args:
        workbook: openpyxl Workbook to象
        skeleton: SkeletonInfo 骨frameworkinformation
        metrics: 指markcolumnexpress（column letter，if ['C', 'D', 'E']）。ifresultaction None，before use 3  numeric columns
        kpi_columns: from定righteousness KPI column映射。ifresultbring供，格modelaction {'KPImarksignature': 'column letter'}
        kpi_labels: KPI marksignaturecolumnexpress（and metrics to应）
        theme: themename
        kpi_metric: aggregation. 'auto' (default) picks per column by type — AVG for
            rate/percentage columns, SUM for everything else. Pass an explicit
            'SUM'/'AVG'/'MAX'/'MIN'/'COUNT' to force one for every card.
    
    Returns:
        Modified workbook
    
    Example:
        >>> wb = openpyxl.load_workbook("formatted.xlsx")
        >>> skeleton = detect_skeleton("formatted.xlsx")
        >>> wb = add_kpi_header(wb, skeleton, metrics=['C', 'D', 'E'])
        >>> wb.save("with_kpi.xlsx")
    """
    
    ws = workbook.active
    theme_colors = get_theme(theme)
    
    # certain KPI column
    if kpi_columns:
        kpi_list = list(kpi_columns.items())
    else:
        # before use 3  numeric columns
        if metrics is None:
            metrics = skeleton.numeric_columns[:3]
        
        # generatemarksignature
        if kpi_labels is None:
            kpi_labels = []
            for col_letter in metrics:
                if col_letter in skeleton.columns:
                    kpi_labels.append(skeleton.columns[col_letter].header_name)
                else:
                    kpi_labels.append(f"KPI {col_letter}")
        
        kpi_list = list(zip(kpi_labels, metrics))
    
    # atdataaboveinsert入 5 row
    ws.insert_rows(1, 5)
    
    # more新 skeleton information（tobelowmoveactiondata）
    original_header_row = skeleton.header_row
    skeleton.header_row += 5
    skeleton.data_start_row += 5
    skeleton.data_end_row += 5
    
    # KPI announcebureau
    # row 1-2：emptywhite
    # row 3：KPI marksignature
    # row 4：KPI 数value
    # row 5：emptywhite
    
    kpi_label_row = 3
    kpi_value_row = 4
    label_style = create_kpi_label_style(theme_colors)
    value_style = create_kpi_style(theme_colors)
    
    # Anchor each KPI card to the actual column it summarizes so the label/value
    # sit directly above their own data column. A card spans from its column up to
    # (but not including) the next metric's column; the last card runs to the end.
    indexed = []
    for label, col_letter in kpi_list:
        try:
            ci = column_index_from_string(col_letter)
        except (ValueError, AttributeError):
            ci = len(indexed) + 1
        indexed.append((ci, label, col_letter))
    indexed.sort(key=lambda t: t[0])

    spans = []
    for i, (ci, label, col_letter) in enumerate(indexed):
        start_col = ci
        end_col = (indexed[i + 1][0] - 1) if i + 1 < len(indexed) else skeleton.col_count
        if end_col < start_col:
            end_col = start_col
        spans.append((start_col, end_col, label, col_letter))

    for card_start_col, card_end_col, label, col_letter in spans:

        # Pick the aggregation for this column ('auto' => decide by data type).
        col_info = skeleton.columns.get(col_letter)
        col_type = col_info.data_type if col_info else DataType.UNKNOWN
        metric = _default_metric(col_type) if kpi_metric == "auto" else kpi_metric
        suffix = _METRIC_SUFFIX.get(metric, "")
        kpi_value = _calculate_kpi_value(skeleton, col_letter, metric)

        # Style EVERY cell in the card span first — must happen BEFORE merging,
        # because merged non-anchor cells become read-only and silently ignore
        # later style assignments (which left the right half of a card white).
        for c in range(card_start_col, card_end_col + 1):
            lc = ws.cell(row=kpi_label_row, column=c)
            lc.fill = label_style['fill']
            lc.border = label_style['border']
            vc = ws.cell(row=kpi_value_row, column=c)
            vc.fill = value_style['fill']
            vc.border = value_style['border']

        # Anchor cells carry the text/value, font and alignment.
        label_cell = ws.cell(row=kpi_label_row, column=card_start_col)
        label_cell.value = f"{label} ({suffix})" if suffix else label
        label_cell.font = label_style['font']
        label_cell.alignment = label_style['alignment']

        value_cell = ws.cell(row=kpi_value_row, column=card_start_col)
        value_cell.value = kpi_value
        value_cell.font = value_style['font']
        value_cell.alignment = value_style['alignment']

        # Format数value — a COUNT is always a plain integer regardless of column type.
        if metric == "COUNT":
            value_cell.number_format = "#,##0"
        elif col_letter in skeleton.numeric_columns:
            col_info = skeleton.columns[col_letter]
            if col_info.data_type == DataType.PERCENTAGE:
                value_cell.number_format = "0.0%"
            elif col_info.data_type == DataType.FLOAT:
                value_cell.number_format = "#,##0.00"
            else:
                value_cell.number_format = "#,##0"

        # Ensure the card is wide enough for the large-font value and the label,
        # so Excel doesn't clip them (the value font is bigger than the data font,
        # so the auto-width computed for the data table is not enough).
        value_str = _format_kpi_display(kpi_value, value_cell.number_format)
        label_str = label_cell.value
        # Width must hold: the large-font value (~1.45 units/char at size 14), and
        # the bold label wrapped onto ~2 lines (so half its length, ~1.25 units/char)
        # while still fitting the longest single word.
        label_need = max(len(max(label_str.split(), key=len, default="")) * 1.25,
                         (len(label_str) / 2) * 1.25)
        needed = max(len(value_str) * 1.45, label_need) + 2
        span_letters = [get_column_letter(c) for c in range(card_start_col, card_end_col + 1)]
        available = sum(ws.column_dimensions[cl].width or 8.43 for cl in span_letters)
        if available < needed:
            first = get_column_letter(card_start_col)
            current = ws.column_dimensions[first].width or 8.43
            ws.column_dimensions[first].width = current + (needed - available)

        # Merge LAST, after every span cell is styled.
        if card_end_col > card_start_col:
            ws.merge_cells(start_row=kpi_label_row, start_column=card_start_col,
                           end_row=kpi_label_row, end_column=card_end_col)
            ws.merge_cells(start_row=kpi_value_row, start_column=card_start_col,
                           end_row=kpi_value_row, end_column=card_end_col)

    # adjustintegraterowof the highest quality
    ws.row_dimensions[kpi_label_row].height = 30  # room for wrapped two-line labels
    ws.row_dimensions[kpi_value_row].height = 30
    
    return workbook


def add_kpi_header_from_file(
    input_file: str,
    output_file: str,
    skeleton: SkeletonInfo,
    metrics: Optional[List[str]] = None,
    theme: str = "blue_executive"
):
    """
    convenience function：from fileload、添add KPI、save
    
    Args:
        input_file: 输入 Excel 文classifier
        output_file: 输出 Excel 文classifier
        skeleton: SkeletonInfo object
        metrics: KPI 指markcolumn
        theme: themename
    """
    wb = openpyxl.load_workbook(input_file)
    wb = add_kpi_header(wb, skeleton, metrics=metrics, theme=theme)
    wb.save(output_file)
    print(f"✨ KPI 卡period 添add: {output_file}")


if __name__ == "__main__":
    from skills.skill_1_skeleton import detect_skeleton
    
    # measure试Example
    skeleton = detect_skeleton("sample_data_themed.xlsx")
    wb = openpyxl.load_workbook("sample_data_themed.xlsx")
    wb = add_kpi_header(wb, skeleton, metrics=['C', 'D', 'E'])
    wb.save("sample_data_with_kpi.xlsx")
    print("✅ Skill 3 measure试完complete!")
