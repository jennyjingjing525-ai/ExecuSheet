"""
Skill 4: Chart Layout (Chart Layout)
fromactiongenerateand智能putplacemapexpress
"""

from typing import List, Optional
import openpyxl
from openpyxl.chart import LineChart, BarChart, PieChart, Reference
from openpyxl.chart.marker import DataPoint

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
    
    # certainmapexpresstype
    if chart_type == "auto":
        chart_type = detect_chart_type(skeleton)
    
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
    
    # createmapexpressto象
    if chart_type == "line":
        chart = LineChart()
        chart.title = title or "Trend"
        chart.style = 12  # mapexpressstyle
        chart.y_axis.title = "Value"
        chart.x_axis.title = "Time" if category_column in skeleton.date_columns else "Category"
    elif chart_type == "pie":
        chart = PieChart()
        chart.title = title or "compositional analysis"
        chart.style = 10
    else:  # bar (default)
        chart = BarChart()
        chart.type = "col"  # bar chart（竖to）
        chart.title = title or "Comparison"
        chart.style = 11
        chart.y_axis.title = "Value"
        chart.x_axis.title = "Category"
    
    # 添adddata
    for col_letter in series_columns:
        col_index = ord(col_letter) - ord('A') + 1
        series_range = Reference(
            ws,
            min_col=col_index,
            min_row=skeleton.header_row,
            max_row=skeleton.data_end_row
        )
        chart.add_data(series_range, titles_from_data=True)
    
    # 添addCategory（X 轴marksignature）
    if category_column:
        cat_col_index = ord(category_column) - ord('A') + 1
        categories = Reference(
            ws,
            min_col=cat_col_index,
            min_row=skeleton.data_start_row,
            max_row=skeleton.data_end_row
        )
        chart.set_categories(categories)
    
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
