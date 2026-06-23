"""
Skill 1 Test scripts
generateExampledataand testSkeleton Detectionfeature
"""

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from datetime import datetime, timedelta
from skills.skill_1_skeleton import detect_skeleton


def create_sample_data(output_file: str = "sample_data.xlsx"):
    """
    createExample Excel 文classifieruse于measure试
    
    Exampledata structure：
    - 第1row：header（date、Product、Sales Amount、Cost、Growth Rate）
    - 第2-11row：datarow（10 rule销售mark录）
    """
    
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales Report"
    
    # header
    headers = ["date", "Product", "Sales Amount", "Cost", "Growth Rate", "Notes"]
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.value = header
        cell.font = Font(bold=True)
    
    # datarow
    products = ["ProductA", "ProductB", "ProductC", "ProductD", "ProductE"]
    start_date = datetime(2024, 1, 1)
    
    for row_idx in range(2, 12):  # 10 rowdata
        col = 1
        
        # date
        date = start_date + timedelta(days=(row_idx - 2))
        ws.cell(row=row_idx, column=col).value = date
        col += 1
        
        # Product
        product = products[(row_idx - 2) % len(products)]
        ws.cell(row=row_idx, column=col).value = product
        col += 1
        
        # Sales Amount (integer)
        sales = 50000 + (row_idx - 2) * 5000
        ws.cell(row=row_idx, column=col).value = sales
        col += 1
        
        # Cost (float)
        cost = 30000.5 + (row_idx - 2) * 2000.3
        ws.cell(row=row_idx, column=col).value = cost
        col += 1
        
        # Growth Rate (percentage 0-1)
        growth = 0.05 + (row_idx - 2) * 0.02
        ws.cell(row=row_idx, column=col).value = growth
        col += 1
        
        # Notes (text)
        note = f"Record {row_idx - 1}"
        ws.cell(row=row_idx, column=col).value = note
    
    wb.save(output_file)
    print(f"✅ Exampledata generate: {output_file}")
    return output_file


def test_skill_1():
    """measure试 Skill 1: Skeleton Detection"""
    
    print("\n" + "="*70)
    print("🧪 Skill 1 measure试：Skeleton Detection")
    print("="*70)
    
    # 1. createExampledata
    print("\n[Step 1] generateExampledata...")
    sample_file = create_sample_data("sample_data.xlsx")
    
    # 2. 运row Skill 1
    print("\n[Step 2] executerowSkeleton Detection...")
    skeleton = detect_skeleton(sample_file)
    
    # 3. Showcomplete summary
    print(skeleton.summary())
    
    # 4. 详meticulousinformation
    print("\n[Step 3] 详meticulousColumn information:")
    for col_letter in sorted(skeleton.columns.keys()):
        col_info = skeleton.columns[col_letter]
        print(f"\n  {col_letter}. {col_info.header_name}")
        print(f"     - data type: {col_info.data_type.value}")
        print(f"     - non-emptycount: {col_info.non_empty_count}")
        print(f"     - sample values: {col_info.sample_values}")
    
    # 5. Categorystatistics
    print("\n[Step 4] columntypeCategory:")
    print(f"  📊 numeric columns ({len(skeleton.numeric_columns)}): {skeleton.numeric_columns}")
    print(f"  📝 textcolumn ({len(skeleton.text_columns)}): {skeleton.text_columns}")
    print(f"  📅 datecolumn ({len(skeleton.date_columns)}): {skeleton.date_columns}")

    # 6. Assertions: verify skeleton was detected correctly
    assert skeleton.row_count == 10, f"Expected 10 data rows, got {skeleton.row_count}"
    assert skeleton.col_count == 6, f"Expected 6 columns, got {skeleton.col_count}"
    assert skeleton.numeric_columns, "Expected at least one numeric column"
    assert skeleton.date_columns, "Expected at least one date column"

    print("\n" + "="*70)
    print("✅ Skill 1 measure试完complete!")
    print("="*70 + "\n")


if __name__ == "__main__":
    test_skill_1()
