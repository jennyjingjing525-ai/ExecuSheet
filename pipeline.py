"""
ExecuSheet Pipeline
Execute complete Skills pipeline to transform raw data into executive dashboard
"""

from typing import Optional, List
import openpyxl

from skills.skill_1_skeleton import detect_skeleton, SkeletonInfo
from skills.skill_2_theme import inject_theme
from skills.skill_3_kpi_header import add_kpi_header
from skills.skill_4_charts import add_chart


class ExecutiveSheetPipeline:
    """Executive dashboard generation pipeline"""
    
    def __init__(self, input_file: str, sheet_name: Optional[str] = None):
        """
        Initialize pipeline
        
        Args:
            input_file: Input Excel file path
            sheet_name: Worksheet name (optional, defaults to active sheet)
        """
        self.input_file = input_file
        self.sheet_name = sheet_name
        self.skeleton: Optional[SkeletonInfo] = None
        self.workbook = None
        self.output_file = None
    
    def skill_1_detect_skeleton(self) -> SkeletonInfo:
        """
        [Skill 1] Skeleton Detection: Automatically identify data structure, headers, data types
        
        Returns:
            SkeletonInfo object
        """
        print("\n🔍 [Skill 1] Starting skeleton detection...")
        self.skeleton = detect_skeleton(self.input_file, self.sheet_name)
        print(self.skeleton.summary())
        
        # loadworkbook
        self.workbook = openpyxl.load_workbook(self.input_file)
        
        return self.skeleton
    
    def skill_2_inject_theme(self, theme: str = "blue_executive"):
        """
        [Skill 2] Theme Injection: Apply color theme and formatting
        
        Args:
            theme: Theme name ('blue_executive' or 'gray_investment')
        
        Returns:
            Modified workbook
        """
        if self.skeleton is None or self.workbook is None:
            raise RuntimeError("Please run Skill 1 first!")
        
        print("\n🎨 [Skill 2] Starting theme injection...")
        print(f"   Theme: {theme}")
        
        self.workbook = inject_theme(self.workbook, self.skeleton, theme=theme)
        
        print("   ✅ Theme applied (gridlines hidden, colors applied, numbers formatted)")
        return self.workbook
    
    def skill_3_add_kpi_header(self, metrics: Optional[List[str]] = None, theme: str = "blue_executive"):
        """
        [Skill 3] Top Bar Component: Generate KPI cards
        
        Args:
            metrics: Metrics list (column letters, e.g., ['C', 'D', 'E']). If None, auto-selects first 3 numeric columns
            theme: Theme name
        
        Returns:
            Modified workbook
        """
        if self.skeleton is None or self.workbook is None:
            raise RuntimeError("Please run Skill 1 first!")
        
        print("\n📈 [Skill 3] Starting KPI card generation...")
        
        # Auto-select metrics
        if metrics is None:
            metrics = self.skeleton.numeric_columns[:3]
            print(f"   Auto-selected metrics: {', '.join(metrics)}")
        else:
            print(f"   Custom metrics: {', '.join(metrics)}")
        
        self.workbook = add_kpi_header(self.workbook, self.skeleton, metrics=metrics, theme=theme)
        
        print("   ✅ KPI cards added (3 large-font cards inserted at top)")
        return self.workbook
    
    def skill_4_add_charts(self, chart_type: str = "auto", position: str = "auto", theme: str = "blue_executive"):
        """
        [Skill 4] Chart Layout: Auto-generate charts
        
        Args:
            chart_type: Chart type ('auto', 'line', 'bar', 'pie')
            position: Position ('auto', 'right', 'below')
            theme: Theme name
        
        Returns:
            Modified workbook
        """
        if self.skeleton is None or self.workbook is None:
            raise RuntimeError("Please run Skill 1 first!")
        
        print("\n📊 [Skill 4] Starting chart layout...")
        print(f"   Chart type: {chart_type}")
        print(f"   Position: {position}")
        
        self.workbook = add_chart(self.workbook, self.skeleton, chart_type=chart_type, position=position, theme=theme)
        
        print("   ✅ Charts added (auto-generated and intelligently positioned)")
        return self.workbook
    
    def export(self, output_file: str):
        """
        Export final dashboard
        
        Args:
            output_file: Output file path
        """
        if self.workbook is None:
            raise RuntimeError("No workbook to export! Please run at least one Skill first.")
        
        print(f"\n💾 Exporting to: {output_file}")
        self.workbook.save(output_file)
        self.output_file = output_file
        print(f"   ✅ Executive dashboard successfully generated!")


def main():
    """Example: Complete pipeline"""
    
    print("=" * 70)
    print("🚀 ExecuSheet Executive Dashboard Generation Pipeline")
    print("=" * 70)
    
    # 1. Initialize pipeline
    pipeline = ExecutiveSheetPipeline(
        input_file="sample_data.xlsx",
        sheet_name=None  # Use default active sheet
    )
    
    # 2. Execute Skill 1: Skeleton Detection
    skeleton = pipeline.skill_1_detect_skeleton()
    
    # 3. Execute Skill 2: Theme Injection
    pipeline.skill_2_inject_theme(theme="blue_executive")
    
    # 4. Execute Skill 3: Top Bar Component
    # Auto-select first 3 numeric columns
    top_metrics = skeleton.numeric_columns[:3] if len(skeleton.numeric_columns) >= 3 else skeleton.numeric_columns
    pipeline.skill_3_add_kpi_header(metrics=top_metrics)
    
    # 5. Execute Skill 4: Chart Layout
    pipeline.skill_4_add_charts(chart_type="auto", position="auto")
    
    # 6. Export
    pipeline.export("executive_dashboard.xlsx")
    
    print("\n" + "=" * 70)
    print("✅ Pipeline execution complete!")
    print("=" * 70)


if __name__ == "__main__":
    main()
