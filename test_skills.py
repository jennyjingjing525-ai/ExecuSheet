"""
Complete Skills test script
Test complete Skills 1-4 pipeline
"""

import os
from pipeline import ExecutiveSheetPipeline
from test_skill_1 import create_sample_data


def test_complete_pipeline():
    """Test complete Skills pipeline"""
    
    print("\n" + "=" * 80)
    print("🧪 ExecuSheet Skills complete test（Skill 1-4）")
    print("=" * 80)
    
    # Step 1: Generate or use sample data
    print("\n[Step 1] Preparing sample data...")
    sample_file = "sample_data.xlsx"
    
    if not os.path.exists(sample_file):
        print(f"   Generate new sample data: {sample_file}")
        create_sample_data(sample_file)
    else:
        print(f"   Use existing sample data: {sample_file}")
    
    # Step 2: executerowcomplete pipeline
    print("\n[Step 2] Execute Skills pipeline...")
    
    pipeline = ExecutiveSheetPipeline(sample_file)
    
    # 2.1 Skill 1
    print("\n" + "-" * 80)
    print("【Skill 1】Skeleton Detection")
    print("-" * 80)
    skeleton = pipeline.skill_1_detect_skeleton()
    
    # 2.2 Skill 2
    print("\n" + "-" * 80)
    print("【Skill 2】Theme Injection")
    print("-" * 80)
    pipeline.skill_2_inject_theme(theme="blue_executive")
    
    # 2.3 Skill 3
    print("\n" + "-" * 80)
    print("【Skill 3】KPI Header groupclassifier")
    print("-" * 80)
    metrics = skeleton.numeric_columns[:3]
    pipeline.skill_3_add_kpi_header(metrics=metrics, theme="blue_executive")
    
    # 2.4 Skill 4
    print("\n" + "-" * 80)
    print("【Skill 4】Chart Layout")
    print("-" * 80)
    pipeline.skill_4_add_charts(chart_type="auto", position="auto", theme="blue_executive")
    
    # Step 3: Exportmost终dashboard
    print("\n[Step 3] Exportmost终dashboard...")
    output_file = "executive_dashboard.xlsx"
    pipeline.export(output_file)
    
    # Step 4: verifyverify输出
    print("\n[Step 4] Verify output file...")
    assert os.path.exists(output_file), f"File generation failed: {output_file}"
    file_size = os.path.getsize(output_file) / 1024
    print(f"   ✅ File generated: {output_file}")
    print(f"   📊 File size: {file_size:.2f} KB")

    print("\n" + "=" * 80)
    print("✅ Complete pipeline test passed!")
    print("=" * 80)

    print("\n📈 Generated files include:")
    print("   1️⃣  Skill 1: Data skeleton analysis")
    print("   2️⃣  Skill 2: business bluetheme（Hide gridlines、statisticsone格model、数字化）")
    print("   3️⃣  Skill 3: Top KPI cards (3 large-font aggregated metrics)")
    print("   4️⃣  Skill 4: Auto chart (smart type and position)")
    print()


def test_blue_vs_gray_themes():
    """Contrast test blue and gray themes"""
    
    print("\n" + "=" * 80)
    print("🎨 Theme contrast test (business blue vs. investment gray)")
    print("=" * 80)
    
    sample_file = "sample_data.xlsx"
    if not os.path.exists(sample_file):
        create_sample_data(sample_file)
    
    # generatebluecolortheme版本
    print("\n[1] Generate business blue theme version...")
    pipeline_blue = ExecutiveSheetPipeline(sample_file)
    skeleton = pipeline_blue.skill_1_detect_skeleton()
    pipeline_blue.skill_2_inject_theme(theme="blue_executive")
    pipeline_blue.skill_3_add_kpi_header(metrics=skeleton.numeric_columns[:3], theme="blue_executive")
    pipeline_blue.skill_4_add_charts(theme="blue_executive")
    pipeline_blue.export("dashboard_blue.xlsx")
    print("   ✅ dashboard_blue.xlsx")
    
    # generategraycolortheme版本
    print("\n[2] generate投rowgraytheme版本...")
    pipeline_gray = ExecutiveSheetPipeline(sample_file)
    skeleton = pipeline_gray.skill_1_detect_skeleton()
    pipeline_gray.skill_2_inject_theme(theme="gray_investment")
    pipeline_gray.skill_3_add_kpi_header(metrics=skeleton.numeric_columns[:3], theme="gray_investment")
    pipeline_gray.skill_4_add_charts(theme="gray_investment")
    pipeline_gray.export("dashboard_gray.xlsx")
    print("   ✅ dashboard_gray.xlsx")
    
    print("\n" + "=" * 80)
    print("✅ themetothanmeasure试完complete！")
    print("   📁 两 版本all generate，cancompare visual effects")
    print("=" * 80)


def test_error_handling():
    """measure试错误process"""
    
    print("\n" + "=" * 80)
    print("⚠️  错误processmeasure试")
    print("=" * 80)
    
    # measure试 1: Nostoreatof文classifier
    print("\n[Test 1] Nostoreatof文classifier...")
    try:
        pipeline = ExecutiveSheetPipeline("nonexistent_file.xlsx")
        pipeline.skill_1_detect_skeleton()
        print("   ❌ shouldRaisesException")
    except FileNotFoundError:
        print("   ✅ 正certain捕obtain FileNotFoundError")
    
    # measure试 2: executerow Skill 2 firstnotexecuterow Skill 1
    print("\n[Test 2] 跳experience Skill 1 persistentconnectexecuterow Skill 2...")
    try:
        pipeline = ExecutiveSheetPipeline("sample_data.xlsx")
        pipeline.skill_2_inject_theme()
        print("   ❌ shouldRaisesException")
    except RuntimeError as e:
        print(f"   ✅ 正certain捕obtain RuntimeError: {e}")
    
    # measure试 3: Exportfirstnotexecuterowany Skill
    print("\n[Test 3] Exportfirstnotexecuterowany Skill...")
    try:
        pipeline = ExecutiveSheetPipeline("sample_data.xlsx")
        pipeline.export("dummy.xlsx")
        print("   ❌ shouldRaisesException")
    except RuntimeError as e:
        print(f"   ✅ 正certain捕obtain RuntimeError: {e}")
    
    print("\n" + "=" * 80)
    print("✅ 错误processmeasure试完complete！")
    print("=" * 80)


if __name__ == "__main__":
    # 运rowmeasure试 (raises AssertionError on failure)
    test_complete_pipeline()

    # optional：运rowother tests
    print("\n")
    response = input("is否运rowthemetothanmeasure试？(y/n) ").strip().lower()
    if response == 'y':
        test_blue_vs_gray_themes()

    print("\n")
    response = input("is否运row错误processmeasure试？(y/n) ").strip().lower()
    if response == 'y':
        test_error_handling()

    print("\n🎉 allmeasure试完complete！")
