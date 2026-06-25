"""
Skill 2: Theme Injection (Theme Injection)
Applyconfigurationcolortheme、Format、数字process
"""

import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.styles import Font, Alignment
from typing import Optional

from skills.skill_1_skeleton import SkeletonInfo, DataType
from themes import get_theme, ThemeColors, create_header_style, create_data_style, create_numeric_style


def inject_theme(
    workbook: openpyxl.Workbook,
    skeleton: SkeletonInfo,
    theme: str = "blue_executive",
    enable_gridlines: bool = False
) -> openpyxl.Workbook:
    """
    【Skill 2】Theme Injection：Applytheme、Formatdata
    
    Args:
        workbook: openpyxl Workbook to象
        skeleton: SkeletonInfo 骨frameworkinformation
        theme: Theme name ('blue_executive' or 'gray_investment')
        enable_gridlines: is否Showweb格line（默认Hide）
    
    Returns:
        Formatlastof workbook
    
    Example:
        >>> wb = openpyxl.load_workbook("raw_data.xlsx")
        >>> skeleton = detect_skeleton("raw_data.xlsx")
        >>> wb = inject_theme(wb, skeleton, theme="blue_executive")
        >>> wb.save("formatted.xlsx")
    """
    
    # Get theme configuration
    theme_colors = get_theme(theme)
    
    # Get worksheet
    ws = workbook.active
    
    # Hide gridlines
    ws.sheet_view.showGridLines = enable_gridlines
    
    # Getheaderstyle和datastyle
    header_style = create_header_style(theme_colors)
    
    # Applyheader格model
    for col_idx in range(skeleton.header_row, skeleton.header_row + 1):
        for col_letter in skeleton.columns.keys():
            col_index = column_index_from_string(col_letter)
            cell = ws.cell(row=col_idx, column=col_index)

            # Applystyle
            cell.font = header_style['font']
            cell.fill = header_style['fill']
            cell.alignment = header_style['alignment']
            cell.border = header_style['border']
    
    # Applydatarow格model
    for row_idx in range(skeleton.data_start_row, skeleton.data_end_row + 1):
        # determine if斑马linerow（evenrow）
        is_zebra = (row_idx % 2 == 0)
        
        for col_letter in skeleton.columns.keys():
            col_index = column_index_from_string(col_letter)
            cell = ws.cell(row=row_idx, column=col_index)
            value = cell.value
            
            # determine column kind
            is_numeric = col_letter in skeleton.numeric_columns
            is_date = col_letter in skeleton.date_columns

            # 选择style
            if is_numeric:
                style = create_numeric_style(theme_colors, is_zebra)
                # 数字Format
                if value is not None and isinstance(value, (int, float)):
                    cell.number_format = _get_number_format(value, skeleton.columns[col_letter].data_type)
            else:
                style = create_data_style(theme_colors, is_zebra)
                # Date columns are read back as datetimes with a 'h:mm:ss' format;
                # show a clean date so neither the table nor the chart axis shows
                # a spurious "0:00:00".
                if is_date:
                    cell.number_format = "yyyy-mm-dd"
            
            # Applystyle
            cell.font = style['font']
            cell.fill = style['fill']
            cell.alignment = style['alignment']
            cell.border = style['border']
    
    # Auto-adjust column width
    _auto_adjust_column_width(ws, skeleton)
    
    return workbook


def _get_number_format(value: float, data_type: DataType) -> str:
    """
    Get数字Formatstring
    
    Args:
        value: cell数value
        data_type: data type
    
    Returns:
        Formatstring
    """
    if data_type == DataType.PERCENTAGE:
        return "0.0%"
    elif data_type == DataType.FLOAT:
        return "#,##0.00"
    elif data_type == DataType.INTEGER:
        return "#,##0"
    elif data_type == DataType.CURRENCY:
        return "$#,##0.00"
    else:
        # accordingvalueInfer
        if isinstance(value, float) and not value.is_integer():
            return "#,##0.00"
        elif isinstance(value, int) or (isinstance(value, float) and value.is_integer()):
            return "#,##0"
        else:
            return "0"


def _auto_adjust_column_width(ws, skeleton: SkeletonInfo, min_width: int = 12, max_width: int = 50):
    """
    fromactionadjustintegratecolumn宽
    
    Args:
        ws: Worksheet to象
        skeleton: SkeletonInfo
        min_width: minimumcolumn宽
        max_width: maximumcolumn宽
    """
    for col_letter in skeleton.columns.keys():
        col_index = column_index_from_string(col_letter)
        col = ws.column_dimensions[col_letter]
        
        # Calculatemaximuminsidecontain宽degree
        max_length = 0
        
        # scan该columnofallcell
        for row_idx in range(skeleton.header_row, skeleton.data_end_row + 1):
            cell = ws.cell(row=row_idx, column=col_index)
            if cell.value:
                # estimate character width（Chinese和English）
                text = str(cell.value)
                # rough略估算：Chinese字symbol宽degree = 1.5，English = 0.5
                width = sum(1.5 if ord(c) > 128 else 0.5 for c in text)
                max_length = max(max_length, width)
        
        # Setcolumn宽
        adjusted_width = max(min_width, min(max_length + 2, max_width))
        col.width = adjusted_width


def inject_theme_from_file(
    input_file: str,
    output_file: str,
    skeleton: SkeletonInfo,
    theme: str = "blue_executive"
):
    """
    convenience function：from fileload、Applytheme、save
    
    Args:
        input_file: 输入 Excel 文classifier
        output_file: 输出 Excel 文classifier
        skeleton: SkeletonInfo object
        theme: themename
    """
    wb = openpyxl.load_workbook(input_file)
    wb = inject_theme(wb, skeleton, theme)
    wb.save(output_file)
    print(f"✨ theme Apply: {output_file}")


if __name__ == "__main__":
    from skills.skill_1_skeleton import detect_skeleton
    
    # measure试Example
    skeleton = detect_skeleton("sample_data.xlsx")
    wb = openpyxl.load_workbook("sample_data.xlsx")
    wb = inject_theme(wb, skeleton, theme="blue_executive")
    wb.save("sample_data_themed.xlsx")
    print("✅ Skill 2 measure试完complete!")
