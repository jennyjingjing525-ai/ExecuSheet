import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def auto_beautify_excel(file_path, output_path, title_text="Executive Report"):
    wb = openpyxl.load_workbook(file_path)
    ws = wb.active
    
    # 【Skill 2】彻底减噪：隐藏默认网格线，创造纸张呼吸感
    ws.views.sheetView[0].showGridLines = False
    
    # 固化高管层最爱的商务配色（深海蓝系）
    COLOR_HEADER = "1F4E78"     # 表头：深海蓝
    COLOR_ZEBRA = "F9FBFD"      # 斑马线：极淡蓝灰（防看错行）
    COLOR_TEXT_LIGHT = "FFFFFF" # 表头文字：白
    COLOR_BORDER = "E0E0E0"     # 边框：极浅灰
    
    thin_side = Side(border_style="thin", color=COLOR_BORDER)
    double_side = Side(border_style="double", color="000000")
    data_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    
    # 自动探测有效数据范围
    max_row = ws.max_row
    max_col = ws.max_column
    
    # 【Skill 1 & 2】智能重构明细表
    for row in range(1, max_row + 1):
        is_header = (row == 1) # 假设第一行是表头
        
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            val = cell.value
            
            # 统一字体
            cell.font = Font(name="Segoe UI", size=10)
            
            if is_header:
                # 表头高级感改造
                cell.font = Font(name="Segoe UI", size=11, bold=True, color=COLOR_TEXT_LIGHT)
                cell.fill = PatternFill(start_color=COLOR_HEADER, end_color=COLOR_HEADER, fill_type="solid")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                # 数据行精细化排版
                cell.border = data_border
                
                # 柔和斑马线
                if row % 2 == 0:
                    cell.fill = PatternFill(start_color=COLOR_ZEBRA, end_color=COLOR_ZEBRA, fill_type="solid")
                
                # 【Skill 1】智能对齐与数字格式化
                if isinstance(val, (int, float)):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    # 如果是大于1000的整数，自动加千分位；如果是小数，自动变百分比或保留两位
                    if isinstance(val, int) or val.is_integer():
                        cell.number_format = "#,##0"
                    elif 0 < val < 1:
                        cell.number_format = "0.0%"
                    else:
                        cell.number_format = "#,##0.00"
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

    # 【Skill 1】智能列宽自适应：彻底告别 ### 报错和文字截断
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max(max_len + 4, 13)
        
    wb.save(output_path)
    print(f"✨ 完美的 Dashboard 基础表已生成: {output_path}")

# 使用示例：
# auto_beautify_excel("your_raw_data.xlsx", "Manager_Review_Ready.xlsx", "月度固定收益分析")