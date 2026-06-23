"""
Skill 3: KPI Header (顶栏groupclassifier)
Auto-generate executive summary KPI cards
"""

from typing import List, Optional, Dict, Tuple
import openpyxl
from openpyxl.utils import get_column_letter

from skills.skill_1_skeleton import SkeletonInfo, DataType
from themes import get_theme, ThemeColors, create_kpi_style, create_kpi_label_style


def _calculate_kpi_value(workbook: openpyxl.Workbook, skeleton: SkeletonInfo, col_letter: str, metric: str) -> float:
    """
    Calculate KPI values
    
    Args:
        workbook: openpyxl Workbook
        skeleton: SkeletonInfo
        col_letter: column letter
        metric: statisticswaymodel ('SUM', 'AVG', 'MAX', 'MIN', 'COUNT')
    
    Returns:
        Calculateresultresult
    """
    ws = workbook.active
    col_index = ord(col_letter) - ord('A') + 1
    
    values = []
    for row_idx in range(skeleton.data_start_row, skeleton.data_end_row + 1):
        cell = ws.cell(row=row_idx, column=col_index)
        value = cell.value
        if value is not None and isinstance(value, (int, float)):
            values.append(value)
    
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
    kpi_metric: str = "SUM"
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
        kpi_metric: statisticswaymodel ('SUM', 'AVG', 'MAX', 'MIN', 'COUNT')
    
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
    
    # 简aloneannouncebureau：each  KPI 占use 2 column
    for idx, (label, col_letter) in enumerate(kpi_list):
        card_start_col = idx * 2 + 1
        card_end_col = (idx + 1) * 2
        
        # limitsystemat总column countrangeinside
        if card_end_col > skeleton.col_count:
            card_end_col = skeleton.col_count
        
        # merge label firstcell
        if card_end_col > card_start_col:
            label_cell_start = ws.cell(row=kpi_label_row, column=card_start_col)
            label_cell_end = ws.cell(row=kpi_label_row, column=card_end_col)
            ws.merge_cells(f"{label_cell_start.coordinate}:{label_cell_end.coordinate}")
        
        # againSetmarksignaturevalue和格model
        label_cell = ws.cell(row=kpi_label_row, column=card_start_col)
        label_cell.value = label
        label_cell.font = label_style['font']
        label_cell.fill = label_style['fill']
        label_cell.alignment = label_style['alignment']
        label_cell.border = label_style['border']
        
        # Calculate KPI value
        kpi_value = _calculate_kpi_value(workbook, skeleton, col_letter, kpi_metric)
        
        # merge firstvaluecell
        if card_end_col > card_start_col:
            value_cell_start = ws.cell(row=kpi_value_row, column=card_start_col)
            value_cell_end = ws.cell(row=kpi_value_row, column=card_end_col)
            ws.merge_cells(f"{value_cell_start.coordinate}:{value_cell_end.coordinate}")
        
        # againSet数value和格model
        value_cell = ws.cell(row=kpi_value_row, column=card_start_col)
        value_cell.value = kpi_value
        value_cell.font = value_style['font']
        value_cell.fill = value_style['fill']
        value_cell.alignment = value_style['alignment']
        value_cell.border = value_style['border']
        
        # Format数value
        if col_letter in skeleton.numeric_columns:
            col_info = skeleton.columns[col_letter]
            if col_info.data_type == DataType.PERCENTAGE:
                value_cell.number_format = "0.0%"
            elif col_info.data_type == DataType.FLOAT:
                value_cell.number_format = "#,##0.00"
            else:
                value_cell.number_format = "#,##0"
    
    # adjustintegraterowof the highest quality
    ws.row_dimensions[kpi_label_row].height = 20
    ws.row_dimensions[kpi_value_row].height = 28
    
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
