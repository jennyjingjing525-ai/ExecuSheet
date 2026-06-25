"""
Skill 4: Chart Layout (Chart Layout)
fromactiongenerateand智能putplacemapexpress
"""

from typing import List, Optional
import openpyxl
from openpyxl.chart import LineChart, BarChart, PieChart, Reference
from openpyxl.chart.marker import DataPoint, Marker
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.utils import column_index_from_string

from skills.skill_1_skeleton import SkeletonInfo, DataType
from themes import get_theme, ThemeColors


def detect_chart_type(skeleton: SkeletonInfo) -> str:
    """
    Detect suitable chart type
    
    Args:
        skeleton: SkeletonInfo object
    
    Returns:
        mapexpresstype ('line', 'bar', 'pie')
    """
    # If date column exists, recommend line chart (time series)
    if skeleton.date_columns:
        return "line"
    
    # If multiple numeric columns, recommend bar chart (comparative analysis)
    if len(skeleton.numeric_columns) > 1:
        return "bar"
    
    # If text and numeric columns exist, recommend pie chart (compositional analysis)
    if skeleton.text_columns and skeleton.numeric_columns:
        return "pie"
    
    # Default bar chart
    return "bar"


def calculate_chart_position(
    skeleton: SkeletonInfo,
    chart_height: int = 15,
    chart_width: int = 12,
    position: str = "auto"
) -> tuple:
    """
    Calculate chart position
    
    Args:
        skeleton: SkeletonInfo object
        chart_height: Chart height (rows)
        chart_width: Chart width (columns)
        position: Position strategy ('auto', 'right', 'below')
    
    Returns:
        (top_row, left_col) - Chart top-left coordinates
    """
    data_height = skeleton.data_end_row - skeleton.data_start_row + 1
    data_width = skeleton.col_count
    
    if position == "auto":
        # Auto-decide: data height < 30 -> right; otherwise below
        if data_height < 30:
            position = "right"
        else:
            position = "below"
    
    if position == "right":
        # Place on right: start from right of data end column
        top_row = skeleton.header_row + 1
        left_col = skeleton.col_count + 2
    else:  # below
        # Place below: start from below data end row
        top_row = skeleton.data_end_row + 2
        left_col = 1
    
    return top_row, left_col


def add_chart(
    workbook: openpyxl.Workbook,
    skeleton: SkeletonInfo,
    chart_type: str = "auto",
    position: str = "auto",
    series_columns: Optional[List[str]] = None,
    category_column: Optional[str] = None,
    theme: str = "blue_executive",
    title: Optional[str] = None
) -> openpyxl.Workbook:
    """
    【Skill 4】Chart Layout：添addmapexpress
    
    Args:
        workbook: openpyxl Workbook to象
        skeleton: SkeletonInfo 骨frameworkinformation
        chart_type: Chart type ('auto', 'line', 'bar', 'pie')
        position: Position ('auto', 'right', 'below')
        series_columns: datacolumn（numeric columns）。ifresultaction None，use allnumeric columns
        category_column: Categorycolumn（throughalwaysistextcolumnordatecolumn）
        theme: themename
        title: mapexpressmark题
    
    Returns:
        Modified workbook
    
    Example:
        >>> wb = openpyxl.load_workbook("with_kpi.xlsx")
        >>> skeleton = detect_skeleton("with_kpi.xlsx")
        >>> wb = add_chart(wb, skeleton, chart_type='auto', position='auto')
        >>> wb.save("with_chart.xlsx")
    """
    
    ws = workbook.active
    theme_colors = get_theme(theme)
    
    # certaindatacolumn
    if series_columns is None:
        series_columns = skeleton.numeric_columns[:3]  # mostmany 3  datacolumn

    # certainCategorycolumn
    if category_column is None:
        # good先use第one textordatecolumn
        if skeleton.date_columns:
            category_column = skeleton.date_columns[0]
        elif skeleton.text_columns:
            category_column = skeleton.text_columns[0]

    is_date_axis = category_column in skeleton.date_columns

    # Split the series into magnitude columns and rate/percentage columns. Plotting
    # a 0–1 rate on the same axis as a 0–100k amount makes the rate a flat line at
    # zero, so rate columns go on a SECONDARY axis instead (combo chart).
    def _is_rate(c: str) -> bool:
        info = skeleton.columns.get(c)
        return bool(info) and info.data_type == DataType.PERCENTAGE

    value_cols = [c for c in series_columns if not _is_rate(c)]
    rate_cols = [c for c in series_columns if _is_rate(c)]

    # If every selected series is a rate, just plot them on the primary axis.
    if not value_cols:
        value_cols, rate_cols = rate_cols, []

    # Decide the primary chart kind. When amounts AND a rate coexist we build a
    # combo (columns for the amounts, line for the rate on a 2nd axis) — the
    # classic, readable executive view.
    if chart_type == "auto":
        if is_date_axis and not (rate_cols and value_cols):
            primary_kind = "line"
        else:
            primary_kind = detect_chart_type(skeleton) if not (rate_cols and value_cols) else "bar"
            if primary_kind == "pie" and len(value_cols) > 1:
                primary_kind = "bar"
    else:
        primary_kind = chart_type

    # createmapexpressto象
    if primary_kind == "line":
        chart = LineChart()
        chart.title = title or "Performance Trend"
        chart.style = 12
        chart.y_axis.title = "Value"
        chart.x_axis.title = "Time" if is_date_axis else "Category"
    elif primary_kind == "pie":
        chart = PieChart()
        chart.title = title or "Composition"
        chart.style = 10
    else:  # bar (default)
        chart = BarChart()
        chart.type = "col"
        chart.title = title or ("Performance Trend" if is_date_axis else "Performance Comparison")
        chart.style = 10
        chart.y_axis.title = "Value"
        chart.x_axis.title = "Time" if is_date_axis else "Category"

    def _add_series(target_chart, cols):
        for col_letter in cols:
            col_index = column_index_from_string(col_letter)
            series_range = Reference(
                ws,
                min_col=col_index,
                min_row=skeleton.header_row,
                max_row=skeleton.data_end_row
            )
            target_chart.add_data(series_range, titles_from_data=True)

    # Theme palette for series colors, shared with the matplotlib preview.
    palette = theme_colors.series_colors

    def _color_series(target_chart, start_idx, kind):
        for i, s in enumerate(target_chart.series):
            color = palette[(start_idx + i) % len(palette)]
            gp = GraphicalProperties()
            if kind == "line":
                gp.line = LineProperties(solidFill=color, w=28000)  # ~2.2pt
            else:  # bar / column fill
                gp.solidFill = color
            s.graphicalProperties = gp

    def _enable_labels(target_chart, num_fmt):
        labels = DataLabelList()
        labels.showVal = True
        labels.showSerName = labels.showCatName = labels.showLegendKey = False
        labels.numFmt = num_fmt
        target_chart.dataLabels = labels

    # Only label dense magnitude charts when there aren't too many points, else
    # the labels overlap into noise. The rate line is always labelled (few, key).
    point_count = skeleton.data_end_row - skeleton.data_start_row + 1
    label_values = point_count <= 12

    # Primary axis: magnitude columns.
    _add_series(chart, value_cols)
    _color_series(chart, 0, "line" if primary_kind == "line" else "bar")

    # 添addCategory（X 轴marksignature）
    categories = None
    if category_column:
        cat_col_index = column_index_from_string(category_column)
        categories = Reference(
            ws,
            min_col=cat_col_index,
            min_row=skeleton.data_start_row,
            max_row=skeleton.data_end_row
        )
        chart.set_categories(categories)

    # Primary axis polish: thousands on values, clean date labels, line markers.
    if primary_kind != "pie":
        chart.y_axis.number_format = "#,##0"
        chart.y_axis.majorGridlines = None  # lighter, less cluttered look
        if is_date_axis:
            chart.x_axis.number_format = "yyyy-mm-dd"
        if primary_kind == "line":
            for s in chart.series:
                s.smooth = False
                s.marker = Marker(symbol="circle", size=6)
        if label_values:
            _enable_labels(chart, "#,##0")

    # Secondary axis: rate columns as an overlaid line chart (not for pie charts).
    if rate_cols and primary_kind != "pie":
        rate_chart = LineChart()
        _add_series(rate_chart, rate_cols)
        _color_series(rate_chart, len(value_cols), "line")
        if categories is not None:
            rate_chart.set_categories(categories)
        for s in rate_chart.series:
            s.smooth = False
            s.marker = Marker(symbol="diamond", size=6)
        _enable_labels(rate_chart, "0%")
        # Give the rate series a TRUE secondary axis. A second value axis alone is
        # not enough — Excel only scales the series independently if the secondary
        # plot also has its own (hidden) category axis with distinct ids and the
        # two secondary axes cross each other. Sharing the primary category axis is
        # what made the rate line collapse onto the primary scale (flat at zero).
        rate_chart.x_axis.axId = 500    # secondary category axis (hidden)
        rate_chart.y_axis.axId = 200    # secondary value axis (right side)
        rate_chart.y_axis.title = "Rate"
        rate_chart.y_axis.number_format = "0%"
        rate_chart.y_axis.majorGridlines = None
        rate_chart.y_axis.crosses = "max"      # draw value axis on the right
        rate_chart.x_axis.crosses = "max"
        rate_chart.x_axis.delete = True        # don't show a duplicate date axis
        rate_chart.y_axis.crossAx = 500        # wire the secondary pair together
        rate_chart.x_axis.crossAx = 200
        chart += rate_chart

    # Calculate chart position
    top_row, left_col = calculate_chart_position(skeleton, position=position)
    chart_anchor = ws.cell(row=top_row, column=left_col).coordinate
    
    # Setmapexpress大小
    chart.width = 15  # 宽degree（unit：cm）
    chart.height = 10  # of the highest qualitydegree（unit：cm）
    
    # 添addmapexpresstoworksheet
    ws.add_chart(chart, chart_anchor)
    
    return workbook


def add_multiple_charts(
    workbook: openpyxl.Workbook,
    skeleton: SkeletonInfo,
    charts_config: Optional[List[dict]] = None,
    theme: str = "blue_executive"
) -> openpyxl.Workbook:
    """
    添addmany mapexpress
    
    Args:
        workbook: openpyxl Workbook
        skeleton: SkeletonInfo
        charts_config: mapexpressconfigurationcolumnexpress
            For example：[
                {'type': 'line', 'series_columns': ['C', 'D'], 'title': 'Sales Trend'},
                {'type': 'pie', 'series_columns': ['E'], 'title': 'Growth Rateseparateannounce'}
            ]
        theme: themename
    
    Returns:
        Modified workbook
    """
    if charts_config is None:
        charts_config = [
            {'type': 'auto', 'position': 'auto'}
        ]
    
    for chart_cfg in charts_config:
        workbook = add_chart(
            workbook,
            skeleton,
            chart_type=chart_cfg.get('type', 'auto'),
            position=chart_cfg.get('position', 'auto'),
            series_columns=chart_cfg.get('series_columns'),
            theme=theme,
            title=chart_cfg.get('title')
        )
    
    return workbook


def add_chart_from_file(
    input_file: str,
    output_file: str,
    skeleton: SkeletonInfo,
    chart_type: str = "auto",
    theme: str = "blue_executive"
):
    """
    convenience function：from fileload、添addmapexpress、save
    
    Args:
        input_file: 输入 Excel 文classifier
        output_file: 输出 Excel 文classifier
        skeleton: SkeletonInfo object
        chart_type: mapexpresstype
        theme: themename
    """
    wb = openpyxl.load_workbook(input_file)
    wb = add_chart(wb, skeleton, chart_type=chart_type, theme=theme)
    wb.save(output_file)
    print(f"✨ mapexpress 添add: {output_file}")


if __name__ == "__main__":
    from skills.skill_1_skeleton import detect_skeleton
    
    # measure试Example
    skeleton = detect_skeleton("sample_data_with_kpi.xlsx")
    wb = openpyxl.load_workbook("sample_data_with_kpi.xlsx")
    wb = add_chart(wb, skeleton, chart_type='auto')
    wb.save("sample_data_final.xlsx")
    print("✅ Skill 4 measure试完complete!")
